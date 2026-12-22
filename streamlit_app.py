import io
import re
import hashlib
import time
from collections import defaultdict
from email.header import Header
from email.utils import formataddr, parseaddr

import streamlit as st
import pandas as pd
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

st.set_page_config(page_title="Team Niwrutti")

# --- SMTP Settings (Gmail by default) ---
SMTP_SERVER = "smtp.gmail.com"
SMTP_PORT = 587
USE_TLS = True

# ---------------- Helpers ----------------
def clean_value(val):
    """Clean individual cell values (remove invisible characters)."""
    if isinstance(val, str):
        return (
            val.replace("\xa0", " ")      # non-breaking space
               .replace("\u200b", "")     # zero-width space
               .strip()
        )
    return val

def clean_email_address(raw_email: str) -> str | None:
    """Parse and sanitize an email address string."""
    if not raw_email:
        return None
    raw_email = clean_value(raw_email)
    _, addr = parseaddr(raw_email)
    if not addr:
        addr = re.sub(r"[<>\s\"']", "", raw_email)
    addr = addr.strip()
    if "@" not in addr:
        return None
    try:
        local, domain = addr.rsplit("@", 1)
    except ValueError:
        return None
    try:
        domain_ascii = domain.encode("idna").decode("ascii")
    except Exception:
        domain_ascii = "".join(ch for ch in domain if ord(ch) < 128)
    return f"{local}@{domain_ascii}"

def safe_format(template: str, mapping: dict) -> str:
    """Format template safely with missing keys allowed."""
    return template.format_map(defaultdict(str, mapping))

def clean_display_name(name: str) -> str:
    """Clean and normalize display names for email headers."""
    if not name:
        return ""
    # Replace non-breaking spaces and zero-width spaces with normal space
    name = name.replace("\xa0", " ").replace("\u200b", "")
    # Strip leading/trailing spaces
    name = name.strip()
    return name

def extract_display_name(full_name: str) -> str:
    """
    Returns a clean display name based on rules:
    - Preserve title (Dr./Mr./Prof.) if present
    - Skip 1-letter words
    - Use first valid name word
    """
    if not full_name:
        return ""

    # Normalize spaces
    words = full_name.replace(".", ". ").split()
    words = [w.strip() for w in words if w.strip()]

    if not words:
        return ""

    titles = {"dr", "mr", "prof"}
    title = None

    # Check if first word is a title
    first_word_clean = words[0].replace(".", "").lower()
    if first_word_clean in titles:
        title = first_word_clean.capitalize() + "."
        words = words[1:]  # remove title from name list

    # Find first valid name (skip 1-letter words)
    first_name = ""
    for w in words:
        if len(w) > 1:
            first_name = w
            break

    if not first_name:
        return title or ""

    if title:
        return f"{title} {first_name}"
    return first_name


def clean_invisible_unicode(s: str) -> str:
    """Remove invisible unicode characters such as non-breaking spaces."""
    if not isinstance(s, str):
        return s
    return s.replace('\xa0', '').replace('\u200b', '').strip()

# ---------------- Upload & Sample CSV ----------------
st.title("Team Niwrutti")
st.subheader("Upload recipient list")
uploaded_file = st.file_uploader("Upload CSV file", type=["csv"], key="csv_uploader")

# Sample CSV for download
sample_df = pd.DataFrame({
    "email": ["john.doe@example.com", "jane.smith@example.com"],
    "name": ["John Doe", "Jane Smith"],
    "company": ["Acme Corp", "Globex Inc"]
})
buf = io.StringIO()
sample_df.to_csv(buf, index=False)
st.download_button(
    "Download sample CSV",
    data=buf.getvalue(),
    file_name="sample_recipients.csv",
    mime="text/csv",
    key="download_sample_csv"
)

# Keep the uploaded recipient list in session state so Streamlit reruns do not
# restore rows that the user has deleted in the editor.
df = pd.DataFrame()
if uploaded_file is not None:
    uploaded_bytes = uploaded_file.getvalue()
    upload_id = hashlib.sha256(uploaded_bytes).hexdigest()

    if st.session_state.get("recipient_upload_id") != upload_id:
        try:
            try:
                loaded_df = pd.read_csv(io.BytesIO(uploaded_bytes))
            except Exception:
                loaded_df = pd.read_csv(io.BytesIO(uploaded_bytes), encoding="latin1")

            loaded_df = loaded_df.applymap(clean_value)
            loaded_df.columns = [clean_value(c) for c in loaded_df.columns]
            st.session_state.recipient_df = loaded_df
            st.session_state.recipient_upload_id = upload_id
        except Exception as e:
            st.error(f"Couldn't read CSV: {e}")

if "recipient_df" in st.session_state:
    st.subheader("Edit recipient list")
    st.caption(
        "Delete recipients who have already received an email by selecting the row "
        "in the table and using the delete option. You can also edit cells or add rows."
    )

    # dynamic rows enables row deletion and editing in Streamlit's data editor.
    editor_key = f"recipient_editor_{st.session_state.get('recipient_upload_id', 'current')}"
    df = st.data_editor(
        st.session_state.recipient_df,
        num_rows="dynamic",
        use_container_width=True,
        key=editor_key,
    )
    # The returned dataframe is the current edited version and is used for sending.
    st.session_state.recipient_df = df.copy()

    csv_buffer = io.StringIO()
    df.to_csv(csv_buffer, index=False)
    st.download_button(
        "Download updated recipient list",
        data=csv_buffer.getvalue(),
        file_name="updated_recipients.csv",
        mime="text/csv",
        key="download_updated_recipients",
    )
    st.caption(f"Recipients currently in list: {len(df)}")
else:
    st.info("Upload a CSV file to view and edit the recipient list.")

# Initialize session state variables for controlling UI
if "sending" not in st.session_state:
    st.session_state.sending = False
if "stop_sending" not in st.session_state:
    st.session_state.stop_sending = False
if "sent_count" not in st.session_state:
    st.session_state.sent_count = 0

# ---------------- Send & Stop Buttons ----------------
col1, col2, col3 = st.columns(3)

with col1:
    send_clicked = st.button("Send Emails", key="send_emails_btn")

with col2:
    stop_clicked = st.button("Stop Sending", key="stop_sending_btn")

with col3:
    cooling_timer_placeholder = st.empty()

if stop_clicked:
    st.session_state.stop_sending = True

# ---------------- Email Config ----------------
st.subheader("Email configuration")
from_email = clean_invisible_unicode(st.text_input("Your email address", key="from_email"))
app_password = clean_invisible_unicode(st.text_input("App password", type="password", key="app_password"))
from_name = st.text_input("Your name (optional)", key="from_name")
cc_emails_raw = clean_invisible_unicode(
    st.text_input(
        "CC email address (optional)",
        placeholder="cc@example.com"
    )
)

#st.subheader("Cost Associated")
#currency = st.selectbox("Currency", ["USD", "AED"], key="currency_select")
#cost = st.number_input(f"Cost in {currency}", min_value=0.0, step=50.0, value=1000.0, key="cost_input")

# ---------------- Compose Message ----------------
st.subheader("Compose message")

subject_tpl_1 = st.text_input(
    "Enter Subject Line Template 1",
    placeholder="Subject Line – Version 1",
    value="",
    key="subject_input_1"
)

subject_tpl_2 = st.text_input(
    "Enter Subject Line Template 2",
    placeholder="Subject Line – Version 2",
    value="",
    key="subject_input_2"
)

body_tpl_1 = st.text_area(
    "Enter Email Body Template 1",
    placeholder="Email Body – Version 1",
    value="",
    height=400,
    key="body_input_1"
)

body_tpl_2 = st.text_area(
    "Enter Email Body Template 2",
    placeholder="Email Body – Version 2",
    value="",
    height=400,
    key="body_input_2"
)

# live counter placeholder (shows 0 initially)
sent_count_placeholder = st.empty()
sent_count_placeholder.metric("", st.session_state.sent_count)

progress = st.progress(0)

cc_email = clean_email_address(cc_emails_raw) if cc_emails_raw else None

# Initialize stop flag before sending
if send_clicked:
    st.session_state.stop_sending = False
    st.session_state.sent_count = 0

    # ... your existing validation code ...

    for idx, row in df.iterrows():
        if st.session_state.get("stop_sending", False):
            st.warning("Email sending stopped by user.")
            break
    st.session_state.sending = True
    st.session_state.stop_sending = False
    st.session_state.sent_count = 0
    
    progress = st.progress(0)
    total = len(df)
    sent = 0
    skipped_rows = []
    failed_rows = []

    for idx, row in df.iterrows():
        rowd = {str(k): clean_value(v) for k, v in row.to_dict().items()}

        # Validate recipient email
        recip_addr = clean_email_address(rowd.get("email", ""))
        if not recip_addr:
            skipped_rows.append({**rowd, "__reason": "missing/invalid email"})
            progress.progress((idx + 1) / total)
            continue

        # Defaults
        rowd.setdefault("sender", from_name)
        rowd.setdefault("company", "")
        rowd.setdefault("name", "")

        # Extract first name for body only
        full_name = rowd.get("name", "")
        display_name = extract_display_name(full_name)

        # Prepare mappings for subject and body separately
        subject_mapping = dict(rowd)  # full name for subject
        body_mapping = dict(rowd)
        body_mapping["name"] = display_name  # first name for body

        #subj_text = safe_format(subject_tpl, subject_mapping)
        #body_text = safe_format(body_tpl, body_mapping)

        # 🔁 Alternate subject & body after every email
        if sent % 2 == 0:
            subj_text = safe_format(subject_tpl_1, subject_mapping)
            body_text = safe_format(body_tpl_1, body_mapping)
        else:
            subj_text = safe_format(subject_tpl_2, subject_mapping)
            body_text = safe_format(body_tpl_2, body_mapping)
        
        # Build HTML body with Times New Roman font and preserve formatting
        html_body = f"""\
<html>
  <body style="font-family: 'Times New Roman', serif;">
    <pre style="font-family: 'Times New Roman', serif; white-space: pre-wrap;">{body_text}</pre>
  </body>
</html>
"""

        # Build message
        msg = MIMEMultipart()

        from_display = clean_display_name(from_name or "")
        to_display = clean_display_name(rowd.get("name", "") or "")

        from_header = formataddr((str(Header(from_display, "utf-8")), from_email))
        to_header = formataddr((str(Header(to_display, "utf-8")), recip_addr))

        msg["From"] = from_header
        msg["To"] = to_header
        if cc_email:
            msg["Cc"] = cc_email
        msg["Subject"] = str(Header(subj_text, "utf-8"))
        # Request read receipts (client-dependent; often ignored)
        msg["Disposition-Notification-To"] = from_email
        msg["Return-Receipt-To"] = from_email
        msg["X-Confirm-Reading-To"] = from_email
        msg.attach(MIMEText(html_body, "html", "utf-8"))

        try:
            if USE_TLS:
                with smtplib.SMTP(SMTP_SERVER, SMTP_PORT) as server:
                    server.starttls()
                    server.login(from_email, app_password)
                    server.send_message(msg)
            else:
                with smtplib.SMTP_SSL(SMTP_SERVER, SMTP_PORT) as server:
                    server.login(from_email, app_password)
                    server.send_message(msg)
            
        # increment local and session counters
            sent += 1
            st.session_state.sent_count += 1

            # live counter placeholder (shows 0 initially)
            counter_col1 = st.columns(1)[0]
            
            with counter_col1:
                try:
                    sent_count_placeholder.metric("Emails sent", st.session_state.sent_count)
                except Exception:
                    st.write(f"Emails sent: {st.session_state.sent_count}")
            
      #      with counter_col2:
      #          cooling_timer_placeholder = st.empty()
       
     
 # ------- 🧊 Cooling period after every 5 emails --------
            if st.session_state.sent_count % 5 == 0:
                cooling_time = 120  # 2 minutes
                start_cool = time.time()

                while True:
                    elapsed = time.time() - start_cool
                    remaining = int(cooling_time - elapsed)

                    if remaining <= 0:
                        break

                    mins, secs = divmod(remaining, 60)
                    cooling_timer_placeholder.info(
                        f"🧊 Cooling period: {mins:02d}:{secs:02d} remaining"
                    )
                    time.sleep(1)

                cooling_timer_placeholder.empty() 

            st.success(f"✅ Sent to {recip_addr}")
        
        except Exception as e:
            st.error(f"Failed to send to {recip_addr}: {e}")
            failed_rows.append({**rowd, "__reason": str(e)})

        progress.progress((idx + 1) / total)

        # --- ⏳ Wait 28s before next email ---
        wait_time = 22
        countdown_placeholder = st.empty()
        start_time = time.time()

        while True:
            elapsed = time.time() - start_time
            remaining = int(wait_time - elapsed)
            if remaining <= 0:
                break
            countdown_placeholder.info(f"⏳ Waiting {remaining} seconds before next email...")
            time.sleep(1)

        countdown_placeholder.empty()

    st.info(f"Done — attempted {total}, sent {sent}, skipped {len(skipped_rows)}, failed {len(failed_rows)}")
    
    # Show total sent count separately
    #st.markdown(f"### Total Emails Sent: {sent}")
    st.markdown(f"**Total emails successfully sent:** {st.session_state.sent_count}")

    # Download skipped/failed rows if any
    if skipped_rows:
        skipped_df = pd.DataFrame(skipped_rows)
        buf_skipped = io.StringIO()
        skipped_df.to_csv(buf_skipped, index=False)
        st.download_button(
            "Download skipped rows",
            data=buf_skipped.getvalue(),
            file_name="skipped_recipients.csv",
            mime="text/csv",
            key="download_skipped"
        )
    if failed_rows:
        failed_df = pd.DataFrame(failed_rows)
        buf_failed = io.StringIO()
        failed_df.to_csv(buf_failed, index=False)
        st.download_button(
            "Download failed rows",
            data=buf_failed.getvalue(),
            file_name="failed_recipients.csv",
            mime="text/csv",
            key="download_failed"
        )
        
st.session_state.sending = False

