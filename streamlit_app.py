import io
import os
import re
import json
import time
import html
import threading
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
from urllib.parse import urlsplit

parsed = urlsplit(DATABASE_URL)

st.subheader("Temporary Database Connection Check")
st.write({
    "Host": parsed.hostname,
    "Port": parsed.port,
    "Username": parsed.username,
    "Database": parsed.path.lstrip("/"),
    "Password present": bool(parsed.password),
    "Password is placeholder": parsed.password in (
        None, "", "[YOUR-PASSWORD]", "YOUR-PASSWORD"
    )
})

st.stop()
if not DATABASE_URL:
    st.error("DATABASE_URL is missing. Add it under Streamlit app Settings → Secrets.")
    st.stop()
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587
USE_TLS = True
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


# ---------------- Continuous background email worker ----------------
class EmailWorker:
    """
    One background worker per Streamlit app process.
    Recipient status is checkpointed in Supabase after every successful send.
    If the app process restarts, unfinished recipients remain pending and can be resumed.
    """
    def __init__(self):
        self._thread = None
        self._stop_event = threading.Event()
        self._lock = threading.Lock()
        self._status_lock = threading.Lock()
        self._status = "Idle"
        self._last_error = ""

    def is_running(self):
        return self._thread is not None and self._thread.is_alive()

    def status(self):
        with self._status_lock:
            return self._status, self._last_error

    def _set_status(self, status, error=""):
        with self._status_lock:
            self._status = status
            self._last_error = error

    def start(self, settings):
        with self._lock:
            if self.is_running():
                return False
            self._stop_event.clear()
            self._set_status("Starting")
            self._thread = threading.Thread(
                target=self._run,
                args=(dict(settings),),
                daemon=True,
                name="team-niwrutti-email-worker",
            )
            self._thread.start()
            return True

    def stop(self):
        # The current SMTP operation is allowed to finish. The worker then stops
        # before starting another recipient (or during the inter-email wait).
        self._stop_event.set()
        if self.is_running():
            self._set_status("Stopping after current email")

    def _wait_or_stop(self, seconds):
        return self._stop_event.wait(seconds)

    def _run(self, settings):
        successful_since_cooldown = 0
        attempted = 0
        try:
            self._set_status("Running")
            while not self._stop_event.is_set():
                with db() as conn:
                    item = conn.execute(
                        """
                        SELECT id, data_json
                        FROM recipients
                        WHERE status='pending'
                        ORDER BY position, id
                        LIMIT 1
                        """
                    ).fetchone()

                if item is None:
                    self._set_status("Completed")
                    return

                attempted += 1
                stored_json = item["data_json"]
                row_data = stored_json if isinstance(stored_json, dict) else json.loads(stored_json)
                recipient = clean_email_address(row_data.get("email", ""))

                try:
                    if not recipient:
                        raise ValueError("Missing or invalid email address")

                    # Preserve the existing alternating-template behaviour.
                    template_number = 1 if get_send_state() % 2 == 0 else 2
                    sent_to = send_one(row_data, settings, template_number)

                    # Checkpoint immediately after SMTP confirms the send.
                    set_recipient_status(item["id"], "sent")
                    increment_sent()
                    successful_since_cooldown += 1
                    self._set_status(f"Running — last sent: {sent_to}")
                except Exception as exc:
                    set_recipient_status(item["id"], "failed", str(exc))
                    self._set_status(
                        f"Running — last attempt failed: {recipient or row_data.get('email', '(no email)')}",
                        str(exc),
                    )

                if self._stop_event.is_set():
                    break

                # Retain the existing cadence: 22 seconds between ordinary
                # attempts, and a 120-second cooldown after every 5 successes.
                if successful_since_cooldown >= COOLDOWN_AFTER:
                    if self._wait_or_stop(COOLDOWN_SECONDS):
                        break
                    successful_since_cooldown = 0
                else:
                    if self._wait_or_stop(WAIT_BETWEEN_EMAILS):
                        break

            self._set_status("Stopped — pending recipients can be resumed")
        except Exception as exc:
            self._set_status("Worker stopped because of an unexpected error", str(exc))


@st.cache_resource
def get_email_worker():
    # cache_resource keeps the worker alive across ordinary Streamlit reruns
    # within the same app process.
    return EmailWorker()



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

email_worker = get_email_worker()


@st.fragment(run_every=2)
def render_sending_dashboard():
    with db() as conn:
        counts = {
            row["status"]: row["n"]
            for row in conn.execute(
                "SELECT status, COUNT(*) AS n FROM recipients GROUP BY status"
            )
        }

    total_rows = sum(counts.values())
    sent_total = get_send_state()
    pending_count = counts.get("pending", 0)
    sent_in_list = counts.get("sent", 0)
    failed_count = counts.get("failed", 0)
    running = email_worker.is_running()
    worker_status, worker_error = email_worker.status()

    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Recipients", total_rows)
    c2.metric("Sent in current list", sent_in_list)
    c3.metric("Pending", pending_count)
    c4.metric("Failed", failed_count)

    if total_rows:
        st.progress(min(sent_in_list / total_rows, 1.0))
    st.caption(f"Successful sends recorded across runs: {sent_total}")

    if running:
        st.info(f"Email worker: {worker_status}")
    else:
        st.caption(f"Email worker: {worker_status}")

    if worker_error:
        st.error(f"Last worker error: {worker_error}")

    b1, b2, b3 = st.columns(3)
    with b1:
        start_clicked = st.button(
            "Start / Resume all pending",
            type="primary",
            disabled=(pending_count == 0 or running),
            key="continuous_start",
            use_container_width=True,
        )
    with b2:
        stop_clicked = st.button(
            "Stop after current email",
            disabled=(not running),
            key="continuous_stop",
            use_container_width=True,
        )
    with b3:
        retry_clicked = st.button(
            "Move failed emails back to pending",
            disabled=(failed_count == 0 or running),
            key="continuous_retry",
            use_container_width=True,
        )

    if start_clicked:
        current_settings = load_settings()
        if not current_settings["from_email"] or not current_settings["app_password"]:
            st.error("Save your sender email and app password in Email configuration first.")
        elif (
            not current_settings["subject_1"]
            or not current_settings["subject_2"]
            or not current_settings["body_1"]
            or not current_settings["body_2"]
        ):
            st.error("Please save both subject lines and both email body templates before sending.")
        elif email_worker.start(current_settings):
            st.success("Continuous sending started. The worker will process all pending recipients.")
        else:
            st.warning("The email worker is already running.")

    if stop_clicked:
        email_worker.stop()
        st.warning("Stop requested. The current email will finish before the worker stops.")

    if retry_clicked:
        reset_failed()
        st.success("Failed recipients moved to pending. Click Start / Resume all pending when ready.")

    st.caption(
        f"Timing: {WAIT_BETWEEN_EMAILS} seconds between ordinary attempts; "
        f"{COOLDOWN_SECONDS} seconds after every {COOLDOWN_AFTER} successful emails."
    )


render_sending_dashboard()

st.info(
    "Continuous sending: one click starts all pending recipients in a background worker. "
    "The worker checkpoints each successful email in Supabase. Ordinary page refreshes do not "
    "stop it while the Streamlit app process remains alive. If the app process restarts or sleeps, "
    "the worker stops; reopen the app and click Start / Resume all pending to continue. "
    "Use Stop after current email for a safe stop."
)


with st.expander("Important deployment and security notes"):
    st.markdown("""
- **Database:** recipient data, settings and delivery status are stored in Supabase PostgreSQL. Keep `DATABASE_URL` private in Streamlit Secrets.
- **Encryption key:** keep the stable `APP_ENCRYPTION_KEY` in Streamlit Secrets. If it is lost or changed, the saved app password cannot be decrypted.
- Never commit credentials, database connection strings, or encryption keys to GitHub.
- SMTP cannot guarantee exactly-once delivery if the process crashes in the tiny interval after Gmail accepts a message but before the database checkpoint is written. In that rare case, a recipient may be attempted again after resume.
- The app password is stored encrypted at rest, but anyone with access to both the database and encryption key can decrypt it. Restrict access to both.
""")
