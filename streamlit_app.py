import io
import os
import re
import json
import time
import html
import hashlib
from pathlib import Path
from collections import defaultdict
from email.header import Header
from email.utils import formataddr, parseaddr

import streamlit as st
import psycopg
from psycopg.rows import dict_row
import pandas as pd
from cryptography.fernet import Fernet, InvalidToken
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

st.set_page_config(page_title="Team Niwrutti", layout="wide")

# Persistent PostgreSQL database hosted by Supabase.
DATABASE_URL = st.secrets.get("DATABASE_URL") or os.getenv("DATABASE_URL")
if not DATABASE_URL:
    st.error("DATABASE_URL is missing. Add it under Streamlit app Settings → Secrets.")
    st.stop()
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587
USE_TLS = True
BATCH_SIZE = 5
WAIT_BETWEEN_EMAILS = 22
COOLDOWN_AFTER = 5
COOLDOWN_SECONDS = 120


# ---------------- Encryption for saved app password ----------------
def get_fernet():
    key = None
    try:
        key = st.secrets.get("APP_ENCRYPTION_KEY")
    except Exception:
        key = None
    key = key or os.getenv("APP_ENCRYPTION_KEY")

    # On Streamlit Community Cloud, the stable key must be configured in Secrets.
    if not key:
        raise RuntimeError("APP_ENCRYPTION_KEY is missing. Add it under Streamlit app Settings → Secrets.")
    return Fernet(key.encode("ascii") if isinstance(key, str) else key)


# ---------------- Database ----------------
def db():
    """Open a PostgreSQL connection. The context manager commits on success."""
    return psycopg.connect(DATABASE_URL, row_factory=dict_row, connect_timeout=15)


def init_db():
    # Tables are created once in Supabase SQL Editor. This only ensures singleton rows exist.
    with db() as conn:
        conn.execute("INSERT INTO app_settings (id) VALUES (1) ON CONFLICT (id) DO NOTHING")
        conn.execute("INSERT INTO send_state (id) VALUES (1) ON CONFLICT (id) DO NOTHING")


def load_settings():
    with db() as conn:
        row = conn.execute("SELECT * FROM app_settings WHERE id=1").fetchone()
    result = dict(row)
    encrypted = result.pop("app_password_enc", "") or ""
    try:
        result["app_password"] = get_fernet().decrypt(encrypted.encode()).decode() if encrypted else ""
    except (InvalidToken, Exception):
        result["app_password"] = ""
        if encrypted:
            st.warning("The saved app password could not be decrypted. Re-enter it and save settings.")
    return result


def save_settings(values):
    encrypted = get_fernet().encrypt(values["app_password"].encode()).decode() if values["app_password"] else ""
    with db() as conn:
        conn.execute("""
            UPDATE app_settings SET from_email=%s, app_password_enc=%s, from_name=%s,
            cc_email=%s, subject_1=%s, subject_2=%s, body_1=%s, body_2=%s WHERE id=1
        """, (
            values["from_email"], encrypted, values["from_name"], values["cc_email"],
            values["subject_1"], values["subject_2"], values["body_1"], values["body_2"]
        ))


def load_recipients():
    with db() as conn:
        rows = conn.execute("SELECT * FROM recipients ORDER BY position, id").fetchall()
    items = []
    for row in rows:
        stored_json = row["data_json"]
        item = stored_json if isinstance(stored_json, dict) else json.loads(stored_json)
        item["__recipient_id"] = row["id"]
        item["__status"] = row["status"]
        item["__error"] = row["error"]
        items.append(item)
    return pd.DataFrame(items)


def save_recipient_editor(edited):
    # Keep delivery state attached to each database row, including edited rows.
    if edited.empty:
        with db() as conn:
            conn.execute("DELETE FROM recipients")
        return
    with db() as conn:
        existing = {r["id"]: r for r in conn.execute("SELECT id, status, error, sent_at FROM recipients")}
        keep_ids = []
        for pos, row in edited.reset_index(drop=True).iterrows():
            raw = row.to_dict()
            rid = raw.pop("__recipient_id", None)
            status = raw.pop("__status", "pending")
            error = raw.pop("__error", "")
            raw = {str(k): clean_value(v) for k, v in raw.items() if not str(k).startswith("__")}
            if rid is not None and pd.notna(rid) and int(rid) in existing:
                rid = int(rid)
                keep_ids.append(rid)
                conn.execute(
                    "UPDATE recipients SET position=%s, data_json=%s::jsonb WHERE id=%s",
                    (pos, json.dumps(raw, ensure_ascii=False, default=str), rid)
                )
            else:
                cur = conn.execute(
                    "INSERT INTO recipients(position, data_json, status, error) VALUES (%s, %s::jsonb, 'pending', '') RETURNING id",
                    (pos, json.dumps(raw, ensure_ascii=False, default=str))
                )
                keep_ids.append(cur.fetchone()["id"])
        if keep_ids:
            placeholders = ",".join("%s" for _ in keep_ids)
            conn.execute(f"DELETE FROM recipients WHERE id NOT IN ({placeholders})", keep_ids)
        else:
            conn.execute("DELETE FROM recipients")


def set_recipient_status(rid, status, error=""):
    with db() as conn:
        conn.execute(
            "UPDATE recipients SET status=%s, error=%s, sent_at=CASE WHEN %s='sent' THEN NOW() ELSE sent_at END WHERE id=%s",
            (status, error, status, int(rid))
        )


def get_send_state():
    with db() as conn:
        row = conn.execute("SELECT total_sent FROM send_state WHERE id=1").fetchone()
    return int(row["total_sent"])


def increment_sent():
    with db() as conn:
        conn.execute("UPDATE send_state SET total_sent=total_sent+1, last_run=NOW() WHERE id=1")


def reset_failed():
    with db() as conn:
        conn.execute("UPDATE recipients SET status='pending', error='' WHERE status='failed'")


# ---------------- Helpers ----------------
def clean_value(val):
    if isinstance(val, str):
        return val.replace("\xa0", " ").replace("\u200b", "").strip()
    return val


def clean_email_address(raw_email):
    if not raw_email:
        return None
    raw_email = clean_value(str(raw_email))
    _, addr = parseaddr(raw_email)
    if not addr:
        addr = re.sub(r"[<>\s\"']", "", raw_email)
    addr = addr.strip()
    if "@" not in addr:
        return None
    try:
        local, domain = addr.rsplit("@", 1)
        domain_ascii = domain.encode("idna").decode("ascii")
        return f"{local}@{domain_ascii}"
    except Exception:
        return None


def safe_format(template, mapping):
    return template.format_map(defaultdict(str, mapping))


def clean_display_name(name):
    return str(name or "").replace("\xa0", " ").replace("\u200b", "").strip()


def extract_display_name(full_name):
    if not full_name:
        return ""
    words = str(full_name).replace(".", ". ").split()
    titles = {"dr", "mr", "prof"}
    title = None
    if words and words[0].replace(".", "").lower() in titles:
        title = words.pop(0).replace(".", "").capitalize() + "."
    first_name = next((w for w in words if len(w) > 1), "")
    return f"{title} {first_name}".strip() if title else first_name


def send_one(rowd, settings, template_number):
    recip_addr = clean_email_address(rowd.get("email", ""))
    if not recip_addr:
        raise ValueError("Missing or invalid email address")

    rowd.setdefault("sender", settings["from_name"])
    rowd.setdefault("company", "")
    rowd.setdefault("name", "")
    subject_mapping = dict(rowd)
    body_mapping = dict(rowd)
    body_mapping["name"] = extract_display_name(rowd.get("name", ""))

    subject_tpl = settings["subject_1"] if template_number == 1 else settings["subject_2"]
    body_tpl = settings["body_1"] if template_number == 1 else settings["body_2"]
    subject = safe_format(subject_tpl, subject_mapping)
    body = safe_format(body_tpl, body_mapping)

    # Escape user/template text before embedding it in HTML.
    html_body = (
        "<html><body style=\"font-family: 'Times New Roman', serif;\">"
        "<pre style=\"font-family: 'Times New Roman', serif; white-space: pre-wrap;\">"
        + html.escape(body) + "</pre></body></html>"
    )
    msg = MIMEMultipart()
    from_header = formataddr((str(Header(clean_display_name(settings["from_name"]), "utf-8")), settings["from_email"]))
    to_header = formataddr((str(Header(clean_display_name(rowd.get("name", "")), "utf-8")), recip_addr))
    msg["From"] = from_header
    msg["To"] = to_header
    if settings["cc_email"]:
        msg["Cc"] = settings["cc_email"]
    msg["Subject"] = str(Header(subject, "utf-8"))
    msg["Disposition-Notification-To"] = settings["from_email"]
    msg["Return-Receipt-To"] = settings["from_email"]
    msg["X-Confirm-Reading-To"] = settings["from_email"]
    msg.attach(MIMEText(html_body, "html", "utf-8"))

    with smtplib.SMTP(SMTP_SERVER, SMTP_PORT, timeout=30) as server:
        if USE_TLS:
            server.starttls()
        server.login(settings["from_email"], settings["app_password"])
        server.send_message(msg)
    return recip_addr


# ---------------- App ----------------
init_db()
st.title("Team Niwrutti — Persistent Email Sender")
st.caption("Your recipient list, templates and settings are saved in the app database between sessions.")

saved = load_settings()

st.subheader("Recipient list")
uploaded_file = st.file_uploader("Upload CSV file", type=["csv"], key="csv_uploader")
if uploaded_file is not None:
    raw_bytes = uploaded_file.getvalue()
    digest = hashlib.sha256(raw_bytes).hexdigest()
    if st.session_state.get("last_uploaded_digest") != digest:
        try:
            try:
                imported = pd.read_csv(io.BytesIO(raw_bytes))
            except Exception:
                imported = pd.read_csv(io.BytesIO(raw_bytes), encoding="latin1")
            imported = imported.applymap(clean_value)
            imported.columns = [clean_value(c) for c in imported.columns]
            # A new upload replaces the existing list only after explicit confirmation.
            st.session_state["pending_import_df"] = imported
            st.session_state["pending_import_digest"] = digest
        except Exception as exc:
            st.error(f"Could not read CSV: {exc}")

if "pending_import_df" in st.session_state:
    st.warning("A new CSV is ready. Importing it will replace the saved recipient list and delivery statuses.")
    if st.button("Replace saved recipient list with this CSV"):
        imported = st.session_state.pop("pending_import_df")
        st.session_state.pop("last_uploaded_digest", None)
        with db() as conn:
            conn.execute("DELETE FROM recipients")
            for pos, row in imported.reset_index(drop=True).iterrows():
                conn.execute(
                    "INSERT INTO recipients(position, data_json, status) VALUES (%s, %s::jsonb, 'pending')",
                    (pos, json.dumps(row.to_dict(), ensure_ascii=False, default=str))
                )
        st.session_state["last_uploaded_digest"] = st.session_state.pop("pending_import_digest")
        st.rerun()

recipients = load_recipients()
if not recipients.empty:
    st.caption("Edit cells, delete rows, or add recipients. Changes are saved to the database on each Streamlit rerun.")
    editor_state_key = f"persistent_recipient_editor_{recipients['__status'].eq('sent').sum()}_{recipients['__status'].eq('pending').sum()}_{recipients['__status'].eq('failed').sum()}_{len(recipients)}"
    edited = st.data_editor(
        recipients,
        num_rows="dynamic",
        use_container_width=True,
        disabled=["__recipient_id", "__status", "__error"],
        key=editor_state_key,
        column_config={
            "__recipient_id": None,
            "__status": st.column_config.TextColumn("Delivery status"),
            "__error": st.column_config.TextColumn("Last error"),
        },
    )
    if st.button("Save recipient list changes", type="secondary"):
        save_recipient_editor(edited)
        st.success("Recipient list saved.")
        st.rerun()
    csv_export = edited.drop(columns=["__recipient_id", "__status", "__error"], errors="ignore").to_csv(index=False)
    st.download_button("Download current recipient list", csv_export, "recipients_current.csv", "text/csv")
else:
    st.info("Upload a CSV to begin, or the saved recipient list will appear here after it has been imported.")

st.divider()
st.subheader("Email configuration")
with st.form("settings_form"):
    from_email = st.text_input("Your email address", value=saved.get("from_email", ""))
    app_password = st.text_input("App password", value=saved.get("app_password", ""), type="password",
                                 help="Stored encrypted in the app database. Protect the encryption key and database.")
    from_name = st.text_input("Your name (optional)", value=saved.get("from_name", ""))
    cc_email = st.text_input("CC email address (optional)", value=saved.get("cc_email", ""), placeholder="cc@example.com")
    st.subheader("Compose message")
    subject_1 = st.text_input("Enter Subject Line Template 1", value=saved.get("subject_1", ""))
    subject_2 = st.text_input("Enter Subject Line Template 2", value=saved.get("subject_2", ""))
    body_1 = st.text_area("Enter Email Body Template 1", value=saved.get("body_1", ""), height=300)
    body_2 = st.text_area("Enter Email Body Template 2", value=saved.get("body_2", ""), height=300)
    save_clicked = st.form_submit_button("Save email settings and templates")

if save_clicked:
    clean_from = clean_email_address(from_email)
    clean_cc = clean_email_address(cc_email) if cc_email.strip() else ""
    if not clean_from:
        st.error("Please enter a valid sender email address.")
    elif cc_email.strip() and not clean_cc:
        st.error("Please enter a valid CC email address.")
    elif not app_password:
        st.error("Please enter your Gmail app password.")
    else:
        save_settings({
            "from_email": clean_from, "app_password": app_password, "from_name": from_name,
            "cc_email": clean_cc, "subject_1": subject_1, "subject_2": subject_2,
            "body_1": body_1, "body_2": body_2
        })
        st.success("Settings and templates saved securely (app password encrypted).")
        st.rerun()

st.divider()
st.subheader("Sending progress")
with db() as conn:
    counts = {
        row["status"]: row["n"]
        for row in conn.execute("SELECT status, COUNT(*) AS n FROM recipients GROUP BY status")
    }
total_rows = sum(counts.values())
sent_total = get_send_state()
pending_count = counts.get("pending", 0)
sent_in_list = counts.get("sent", 0)
failed_count = counts.get("failed", 0)
c1, c2, c3, c4 = st.columns(4)
c1.metric("Recipients", total_rows)
c2.metric("Sent in current list", sent_in_list)
c3.metric("Pending", pending_count)
c4.metric("Failed", failed_count)
st.caption(f"Successful sends recorded across runs: {sent_total}")

b1, b2, b3 = st.columns(3)
with b1:
    resume_clicked = st.button("Send / Resume", type="primary", disabled=(pending_count == 0))
with b2:
    retry_clicked = st.button("Move failed emails back to pending", disabled=(failed_count == 0))
with b3:
    reset_clicked = st.button("Reset sent statuses", help="Use only if you intentionally want to send to already-sent recipients again.")

if retry_clicked:
    reset_failed()
    st.success("Failed recipients moved to pending.")
    st.rerun()

if reset_clicked:
    with db() as conn:
        conn.execute("UPDATE recipients SET status='pending', error='', sent_at=NULL")
        conn.execute("UPDATE send_state SET total_sent=0 WHERE id=1")
    st.warning("All recipients are now pending. Be careful: this can send duplicates.")
    st.rerun()

if resume_clicked:
    settings = load_settings()
    if not settings["from_email"] or not settings["app_password"]:
        st.error("Save your sender email and app password in Email configuration first.")
    elif not settings["subject_1"] or not settings["subject_2"] or not settings["body_1"] or not settings["body_2"]:
        st.error("Please save both subject lines and both email body templates before sending.")
    else:
        with db() as conn:
            todo = conn.execute(
                "SELECT id, data_json FROM recipients WHERE status='pending' ORDER BY position, id LIMIT %s",
                (BATCH_SIZE,)
            ).fetchall()
        if not todo:
            st.success("No pending recipients. Sending is complete.")
        else:
            progress = st.progress(0)
            status_box = st.empty()
            successful_this_batch = 0
            for number, item in enumerate(todo, start=1):
                # Alternate templates using the durable all-time send counter.
                template_number = 1 if get_send_state() % 2 == 0 else 2
                stored_json = item["data_json"]
                row_data = stored_json if isinstance(stored_json, dict) else json.loads(stored_json)
                recipient = clean_email_address(row_data.get("email", ""))
                try:
                    if not recipient:
                        raise ValueError("Missing or invalid email address")
                    sent_to = send_one(row_data, settings, template_number)
                    # Checkpoint immediately after SMTP confirms the send.
                    set_recipient_status(item["id"], "sent")
                    increment_sent()
                    successful_this_batch += 1
                    status_box.success(f"Sent {number}/{len(todo)} in this batch: {sent_to}")
                except Exception as exc:
                    set_recipient_status(item["id"], "failed", str(exc))
                    status_box.error(f"Failed: {recipient or row_data.get('email', '(no email)')} — {exc}")
                progress.progress(number / len(todo))
                if number < len(todo):
                    for remaining in range(WAIT_BETWEEN_EMAILS, 0, -1):
                        status_box.info(f"Waiting {remaining} seconds before next email…")
                        time.sleep(1)
                if successful_this_batch and successful_this_batch % COOLDOWN_AFTER == 0 and number < len(todo):
                    for remaining in range(COOLDOWN_SECONDS, 0, -1):
                        status_box.info(f"Cooling period: {remaining} seconds remaining…")
                        time.sleep(1)
            st.success(
                f"Batch finished. {successful_this_batch} sent in this batch. "
                "Progress has been saved after every recipient. Click Send / Resume for the next batch."
            )
            st.rerun()

st.info(
    "Resume behaviour: each recipient is checkpointed in Supabase PostgreSQL after a successful SMTP send. "
    "If the browser session expires or the app restarts, reopen the app and click Send / Resume; "
    "it continues with recipients still marked pending. Each click processes up to five recipients."
)

with st.expander("Important deployment and security notes"):
    st.markdown("""
- **Database:** recipient data, settings and delivery status are stored in Supabase PostgreSQL. Keep `DATABASE_URL` private in Streamlit Secrets.
- **Encryption key:** keep the stable `APP_ENCRYPTION_KEY` in Streamlit Secrets. If it is lost or changed, the saved app password cannot be decrypted.
- Never commit credentials, database connection strings, or encryption keys to GitHub.
- SMTP cannot guarantee exactly-once delivery if the process crashes in the tiny interval after Gmail accepts a message but before the database checkpoint is written. In that rare case, a recipient may be attempted again after resume.
- The app password is stored encrypted at rest, but anyone with access to both the database and encryption key can decrypt it. Restrict access to both.
""")
