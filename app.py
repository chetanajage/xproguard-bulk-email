"""
XProGuard Bulk Email Dashboard
------------------------------
- Upload an Excel of recipients (column: Email, optional Name)
- Compose Subject + Body once in UI
- Send the SAME mail to every recipient in TO field (one mail per recipient)
- Start / Pause / Resume / Stop controls
- Resumes from where it stopped (next un-sent row)
- Light / Dark mode toggle
- Works with Gmail / Google Workspace (default) or any SMTP server
- Optional attachments (multiple files)
- Live progress, per-row status table, downloadable report
- Validates email addresses: invalid ones (e.g. abc.@gmail.comm) are
  skipped and marked "Email not valid" in the report.

Run:
    pip install -r requirements.txt
    streamlit run app.py
"""

import streamlit as st
import pandas as pd
from email.message import EmailMessage
import smtplib
import time
import mimetypes
import io
import os
import re
import html as html_lib
import sys
from email.utils import make_msgid

# ---------------------------------------------------------------------------
# EMAIL VALIDATION
# ---------------------------------------------------------------------------
# Practical RFC-ish check. Catches the common real-world mistakes:
#   - trailing dot in local part        -> "abc.@gmail.com"
#   - consecutive dots                  -> "a..b@gmail.com"
#   - missing/blank local or domain     -> "@gmail.com", "abc@"
#   - missing dot in domain             -> "abc@gmail"
#   - illegal characters / spaces
# Note: it cannot tell whether a TLD really exists (e.g. ".comm" passes the
# structural check) — but the structural errors above are the ones that
# actually break sending, and your example is caught by them.
_EMAIL_REGEX = re.compile(
    r"^[A-Za-z0-9!#$%&'*+/=?^_`{|}~-]+"
    r"(?:\.[A-Za-z0-9!#$%&'*+/=?^_`{|}~-]+)*"
    r"@(?:[A-Za-z0-9](?:[A-Za-z0-9-]{0,61}[A-Za-z0-9])?\.)+"
    r"[A-Za-z]{2,}$"
)


def is_valid_email(email) -> bool:
    """Return True only for structurally valid email addresses."""
    if email is None:
        return False
    email = str(email).strip()
    if not email or len(email) > 254:
        return False
    if ".." in email:            # consecutive dots not allowed
        return False
    if email.count("@") != 1:    # exactly one @
        return False
    return bool(_EMAIL_REGEX.match(email))


# ---------------------------------------------------------------------------
# PAGE CONFIG
# ---------------------------------------------------------------------------
st.set_page_config(
    page_title="XProGuard Bulk Email Sender",
    page_icon="✉️",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ---------------------------------------------------------------------------
# SESSION STATE INIT
# ---------------------------------------------------------------------------
def _init_state():
    defaults = {
        "theme": "Light",
        "recipients_df": None,        # DataFrame of recipients
        "status_df": None,            # Per-row status tracking
        "current_index": 0,           # Next row to send
        "is_running": False,          # Currently sending?
        "stop_flag": False,           # User pressed Stop
        "pause_flag": False,          # User pressed Pause
        "log": [],                    # Log messages
        "subject": "",
        "body": "",
        "sender_email": "",
        "app_password": "",
        "delay_seconds": 2,
        "send_via": "Outlook desktop",
        "outlook_draft_only": False,      # save to Outlook Drafts instead of sending
        "outlook_account": "",            # optional From account (Outlook with several accounts)
        "smtp_host": "smtp.gmail.com",
        "smtp_port": 465,
        "attachments": [],
        "body_image": None,           # inline clickable image {name, data}
        "image_link": "",             # URL the inline image redirects to
        "image_position": "Top",      # Top / Bottom of body
        "image_width": 0,             # px (0 = original/responsive)
    }
    for k, v in defaults.items():
        if k not in st.session_state:
            st.session_state[k] = v

_init_state()

# ---------------------------------------------------------------------------
# THEME / CSS
# ---------------------------------------------------------------------------
def inject_theme_css(theme: str):
    if theme == "Dark":
        bg = "#0f1419"
        panel = "#1a1f2e"
        panel_alt = "#222838"
        text = "#e6e9ef"
        muted = "#8a93a6"
        border = "#2a3142"
        accent = "#3b82f6"
        accent_hover = "#0ea5c6"
        success = "#22c55e"
        danger = "#ef4444"
        warn = "#f59e0b"
    else:
        bg = "#f6f8fb"
        panel = "#ffffff"
        panel_alt = "#f0f3f8"
        text = "#1a2233"
        muted = "#5b6577"
        border = "#e2e6ee"
        accent = "#1e5bd8"
        accent_hover = "#0e9fc4"
        success = "#16a34a"
        danger = "#dc2626"
        warn = "#d97706"

    css = f"""
    <style>
    .stApp {{
        background-color: {bg};
        color: {text};
    }}
    section[data-testid="stSidebar"] {{
        background-color: {panel};
        border-right: 1px solid {border};
    }}
    section[data-testid="stSidebar"] * {{
        color: {text} !important;
    }}
    .block-container {{
        padding-top: 1.5rem;
        padding-bottom: 2rem;
        max-width: 1200px;
    }}
    h1, h2, h3, h4, h5, h6, p, span, label, div {{
        color: {text};
    }}
    .ep-header {{
        background: linear-gradient(135deg, {accent} 0%, {accent_hover} 100%);
        color: white;
        padding: 22px 28px;
        border-radius: 14px;
        margin-bottom: 22px;
        box-shadow: 0 4px 16px rgba(0,0,0,0.12);
    }}
    .ep-header h1 {{
        color: white !important;
        margin: 0;
        font-size: 26px;
        font-weight: 600;
    }}
    .ep-header p {{
        color: rgba(255,255,255,0.88) !important;
        margin: 4px 0 0 0;
        font-size: 14px;
    }}
    .ep-card {{
        background-color: {panel};
        border: 1px solid {border};
        border-radius: 12px;
        padding: 20px;
        margin-bottom: 16px;
        box-shadow: 0 1px 3px rgba(0,0,0,0.04);
    }}
    .ep-card h3 {{
        margin-top: 0;
        font-size: 16px;
        font-weight: 600;
        color: {text};
        border-bottom: 1px solid {border};
        padding-bottom: 10px;
        margin-bottom: 14px;
    }}
    .ep-stat {{
        background-color: {panel_alt};
        border: 1px solid {border};
        border-radius: 10px;
        padding: 14px 16px;
        text-align: center;
    }}
    .ep-stat .label {{
        font-size: 12px;
        color: {muted};
        text-transform: uppercase;
        letter-spacing: 0.5px;
        margin-bottom: 4px;
    }}
    .ep-stat .value {{
        font-size: 24px;
        font-weight: 700;
        color: {text};
    }}
    .ep-pill {{
        display: inline-block;
        padding: 3px 10px;
        border-radius: 999px;
        font-size: 12px;
        font-weight: 600;
    }}
    .ep-pill.ok    {{ background: {success}22; color: {success}; }}
    .ep-pill.err   {{ background: {danger}22;  color: {danger}; }}
    .ep-pill.wait  {{ background: {warn}22;    color: {warn}; }}
    .ep-pill.idle  {{ background: {muted}22;   color: {muted}; }}
    /* Buttons */
    .stButton > button {{
        border-radius: 8px;
        border: 1px solid {border};
        font-weight: 600;
        padding: 8px 18px;
        transition: all 0.15s ease;
    }}
    .stButton > button:hover {{
        border-color: {accent};
        color: {accent};
    }}
    /* Inputs */
    .stTextInput input, .stTextArea textarea, .stNumberInput input {{
        background-color: {panel} !important;
        color: {text} !important;
        border: 1px solid {border} !important;
        border-radius: 8px !important;
    }}
    .stTextArea textarea {{
        font-family: -apple-system, "Segoe UI", Roboto, sans-serif;
    }}
    /* File uploader */
    [data-testid="stFileUploader"] section {{
        background-color: {panel_alt};
        border: 1.5px dashed {border};
        border-radius: 10px;
    }}
    /* Dataframe */
    [data-testid="stDataFrame"] {{
        background-color: {panel};
        border-radius: 10px;
    }}
    /* Progress bar */
    .stProgress > div > div > div > div {{
        background-color: {accent};
    }}
    .ep-footer {{
        text-align: center;
        color: {muted};
        font-size: 12px;
        padding: 16px 0 0 0;
        border-top: 1px solid {border};
        margin-top: 24px;
    }}
    </style>
    """
    st.markdown(css, unsafe_allow_html=True)

inject_theme_css(st.session_state.theme)

# ---------------------------------------------------------------------------
# SIDEBAR — Settings
# ---------------------------------------------------------------------------
with st.sidebar:
    st.markdown("### ⚙️ Settings")

    theme_choice = st.radio(
        "Theme",
        ["Light", "Dark"],
        horizontal=True,
        index=0 if st.session_state.theme == "Light" else 1,
        key="theme_radio",
    )
    if theme_choice != st.session_state.theme:
        st.session_state.theme = theme_choice
        st.rerun()

    st.markdown("---")
    st.markdown("### 📤 Send via")
    VIA = ["Outlook desktop", "Gmail / SMTP"]
    if st.session_state.send_via not in VIA:
        st.session_state.send_via = VIA[0]
    st.session_state.send_via = st.radio(
        "Send via", VIA, index=VIA.index(st.session_state.send_via), label_visibility="collapsed",
        help="Outlook desktop: uses the Outlook app already signed in on this computer (no password needed). "
             "Windows: classic Outlook. Mac: Legacy Outlook (Outlook menu > untick 'New Outlook').",
    )
    use_outlook_ui = st.session_state.send_via.startswith("Outlook")
    if use_outlook_ui:
        st.caption("Uses the Outlook app on this computer. Keep Outlook open and signed in. Mails appear in its Sent / Drafts folder."
                   + (" Mac: use Legacy Outlook (Outlook menu > untick 'New Outlook'); the body image is sent as an attachment."
                      if sys.platform == "darwin" else ""))
        # key= binds the widget straight to session_state (value= + reassign made untick lag one rerun)
        st.checkbox(
            "Save to Drafts only (don't send)", key="outlook_draft_only",
            help="Creates one draft per recipient in Outlook > Drafts. Check them, then send from Outlook.",
        )
        st.text_input(
            "From account (optional)", key="outlook_account", placeholder="name@xproguard.com",
            help="Only needed if Outlook has more than one account. Empty = Outlook's default account.",
        )
        _acc = st.session_state.outlook_account.strip()
        if _acc and not is_valid_email(_acc):
            st.error(f"'{_acc}' is not a valid email. Write it like name@xproai.com, or leave it empty.")
        st.caption("Mode now: **" + ("DRAFTS only, nothing is sent" if st.session_state.outlook_draft_only else "SEND for real") + "**")
    st.markdown("---")
    st.markdown("### 🔐 SMTP Credentials" if not use_outlook_ui else "### 🔐 SMTP Credentials (not used for Outlook)")
    st.session_state.sender_email = st.text_input(
        "Sender email",
        value=st.session_state.sender_email,
        placeholder="yourname@xproguard.com",
    )
    st.session_state.app_password = st.text_input(
        "App Password",
        value=st.session_state.app_password,
        type="password",
        help="Gmail / Google Workspace: Google Account → Security → App Passwords. Never commit it anywhere.",
    )
    with st.expander("SMTP server (advanced)"):
        st.session_state.smtp_host = st.text_input("SMTP host", value=st.session_state.smtp_host,
                                                   help="smtp.gmail.com for Gmail / Google Workspace, smtp.zoho.in for Zoho, etc.")
        st.session_state.smtp_port = st.number_input("SMTP port", min_value=1, max_value=65535,
                                                     value=int(st.session_state.smtp_port),
                                                     help="465 = SSL, 587 = STARTTLS")

    st.markdown("---")
    st.markdown("### ⏱️ Sending Options")
    st.session_state.delay_seconds = st.number_input(
        "Delay between mails (sec)",
        min_value=0,
        max_value=60,
        value=int(st.session_state.delay_seconds),
        help="To avoid Gmail rate limits, keep 2-5 seconds.",
    )

    st.markdown("---")
    if st.button("🔄 Reset All", use_container_width=True):
        for k in list(st.session_state.keys()):
            if k != "theme":
                del st.session_state[k]
        _init_state()
        st.rerun()

# ---------------------------------------------------------------------------
# HEADER
# ---------------------------------------------------------------------------
logo_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "xproguard_logo.png")
hdr_col1, hdr_col2 = st.columns([1, 6])
with hdr_col1:
    if os.path.exists(logo_path):
        st.image(logo_path, width=110)
with hdr_col2:
    st.markdown(
        """
        <div class="ep-header">
            <h1>✉️ XProGuard Bulk Email Dashboard</h1>
            <p>Send one email to your whole contact list — pause, resume, stop anytime.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

# ---------------------------------------------------------------------------
# LAYOUT: 2 COLUMNS
# ---------------------------------------------------------------------------
left, right = st.columns([1.05, 1])

# ============================================================ LEFT COLUMN
with left:
    # --- Recipients ---
    st.markdown('<div class="ep-card"><h3>📋 Recipients</h3>', unsafe_allow_html=True)
    uploaded = st.file_uploader(
        "Upload Excel/CSV with recipients",
        type=["xlsx", "xls", "csv"],
        help="Any column name works. The app auto-detects emails. Header row is optional.",
    )
    if uploaded is not None:
        try:
            # Read raw (try with header first, then without if first row looks like data)
            if uploaded.name.lower().endswith(".csv"):
                df_raw = pd.read_csv(uploaded, dtype=str, keep_default_na=False)
            else:
                df_raw = pd.read_excel(uploaded, dtype=str)
            df_raw = df_raw.fillna("")
            df_raw.columns = [str(c).strip() for c in df_raw.columns]

            # If any header cell itself contains '@', treat the file as header-less
            if any("@" in str(c) for c in df_raw.columns):
                uploaded.seek(0)
                if uploaded.name.lower().endswith(".csv"):
                    df_raw = pd.read_csv(uploaded, dtype=str, header=None, keep_default_na=False)
                else:
                    df_raw = pd.read_excel(uploaded, dtype=str, header=None)
                df_raw = df_raw.fillna("")
                df_raw.columns = [f"Column_{i+1}" for i in range(df_raw.shape[1])]

            # Auto-detect the email column: pick the column with the most '@' values
            best_col, best_count = None, 0
            for c in df_raw.columns:
                count = df_raw[c].astype(str).str.contains("@", na=False).sum()
                if count > best_count:
                    best_col, best_count = c, count

            if best_col is None or best_count == 0:
                st.error("❌ Couldn't find any email addresses in the file.")
            else:
                df = df_raw.copy()
                if best_col != "Email":
                    # If a column already named 'Email' exists but isn't the best one, rename it to avoid clash
                    if "Email" in df.columns:
                        df = df.rename(columns={"Email": "Email_original"})
                    df = df.rename(columns={best_col: "Email"})

                df["Email"] = df["Email"].astype(str).str.strip()
                # Keep every non-empty row (so invalid emails still show in the report)
                df = df[df["Email"] != ""].reset_index(drop=True)
                st.session_state.recipients_df = df

                # Validate each email up front
                valid_mask = df["Email"].apply(is_valid_email)
                valid_count = int(valid_mask.sum())
                invalid_count = int((~valid_mask).sum())

                # Build / preserve status_df — pre-flag invalid emails right away
                file_sig = (uploaded.name, getattr(uploaded, "size", None), len(df))
                if (
                    st.session_state.status_df is None
                    or len(st.session_state.status_df) != len(df)
                    or st.session_state.get("file_sig") != file_sig   # a different file -> fresh status
                ):
                    st.session_state.file_sig = file_sig
                    statuses = ["Pending" if v else "Invalid" for v in valid_mask]
                    details = ["" if v else "Email not valid" for v in valid_mask]
                    st.session_state.status_df = pd.DataFrame({
                        "Email": df["Email"],
                        "Status": statuses,
                        "Detail": details,
                    })
                    st.session_state.current_index = 0

                if invalid_count:
                    st.success(
                        f"✅ Loaded {len(df)} row(s) from column '{best_col}' — "
                        f"{valid_count} valid, {invalid_count} invalid (will be skipped)."
                    )
                    st.warning(
                        f"⚠️ {invalid_count} invalid email(s) found. "
                        "They will NOT be sent and are marked 'Email not valid' in the report."
                    )
                else:
                    st.success(f"✅ Loaded {valid_count} valid recipient(s) from column '{best_col}'.")
        except Exception as e:
            st.error(f"Failed to read file: {e}")

    if st.session_state.recipients_df is not None:
        with st.expander(f"Preview ({len(st.session_state.recipients_df)} rows)"):
            st.dataframe(
                st.session_state.recipients_df.head(50),
                use_container_width=True,
                hide_index=True,
            )
    st.markdown("</div>", unsafe_allow_html=True)

    # --- Compose ---
    st.markdown('<div class="ep-card"><h3>✍️ Compose Email</h3>', unsafe_allow_html=True)
    st.session_state.subject = st.text_input(
        "Subject",
        value=st.session_state.subject,
        placeholder="Know what's real: try XproAI free",
    )
    st.session_state.body = st.text_area(
        "Message Body",
        value=st.session_state.body,
        height=280,
        placeholder=(
            "Dear {Name},\n\n"
            "XproAI checks images, video, audio, text and links for AI-generated or manipulated content.\n\n"
            "Try it here: https://www.xproai.com\n\n"
            "Thanks & Regards,\nTeam XProGuard"
        ),
        help="You can use {ColumnName} placeholders — e.g. {Name}, {Company} — to personalize from your Excel.",
    )
    st.caption("💡 Tip: Use `{ColumnName}` in subject or body to insert values from your Excel columns.")
    st.markdown("</div>", unsafe_allow_html=True)

    # --- Inline clickable image (shows inside the email body) ---
    st.markdown('<div class="ep-card"><h3>🖼️ Image in Body (clickable)</h3>', unsafe_allow_html=True)
    st.caption(
        "This image shows **inside the email body** (not as an attachment). "
        "Clicking it opens the link below."
    )
    body_img_file = st.file_uploader(
        "Upload image to show inside the email body",
        type=["png", "jpg", "jpeg", "gif"],
        key="body_image_uploader",
    )
    if body_img_file is not None:
        st.session_state.body_image = {
            "name": body_img_file.name,
            "data": body_img_file.getvalue(),
        }
    if st.session_state.body_image:
        st.image(st.session_state.body_image["data"], width=220)
        if st.button("🗑️ Remove body image", key="remove_body_img"):
            st.session_state.body_image = None
            st.rerun()

    st.session_state.image_link = st.text_input(
        "Image click → redirect link",
        value=st.session_state.image_link,
        placeholder="https://www.xproai.com",
        help="Where the image click takes the reader. Leave empty to make the image non-clickable.",
    )
    pos_col, w_col = st.columns(2)
    with pos_col:
        st.session_state.image_position = st.radio(
            "Image position",
            ["Top", "Bottom"],
            horizontal=True,
            index=0 if st.session_state.image_position == "Top" else 1,
        )
    with w_col:
        st.session_state.image_width = st.number_input(
            "Image width (px, 0 = auto)",
            min_value=0,
            max_value=1200,
            value=int(st.session_state.image_width),
            step=50,
            help="0 keeps the image responsive (max 100% width).",
        )
    if st.session_state.body_image and not st.session_state.image_link.strip():
        st.caption("ℹ️ No link set — the image will show but will not be clickable.")
    st.markdown("</div>", unsafe_allow_html=True)

    # --- Attachments ---
    st.markdown('<div class="ep-card"><h3>📎 Attachments (optional)</h3>', unsafe_allow_html=True)
    st.caption("These files are attached separately (downloadable). Put the body image in the section above.")
    attached_files = st.file_uploader(
        "Attach files to every email",
        type=None,
        accept_multiple_files=True,
        key="attach_uploader",
    )
    if attached_files:
        # Cache bytes in session so we don't re-read after stream is consumed
        cached = []
        for f in attached_files:
            cached.append({"name": f.name, "data": f.getvalue()})
        st.session_state.attachments = cached
        st.caption(f"📎 {len(cached)} file(s) attached: " + ", ".join(a["name"] for a in cached))
    elif st.session_state.attachments:
        st.caption(f"📎 {len(st.session_state.attachments)} file(s) currently attached.")
    st.markdown("</div>", unsafe_allow_html=True)

# ============================================================ RIGHT COLUMN
with right:
    # --- Stats ---
    total = len(st.session_state.recipients_df) if st.session_state.recipients_df is not None else 0
    sent = 0
    failed = 0
    invalid = 0
    pending = total
    if st.session_state.status_df is not None:
        sent = int(st.session_state.status_df["Status"].isin(["Sent", "Drafted"]).sum())
        failed = int((st.session_state.status_df["Status"] == "Failed").sum())
        invalid = int((st.session_state.status_df["Status"] == "Invalid").sum())
        pending = total - sent - failed - invalid

    processed = sent + failed + invalid

    st.markdown('<div class="ep-card"><h3>📊 Progress</h3>', unsafe_allow_html=True)
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.markdown(f'<div class="ep-stat"><div class="label">Total</div><div class="value">{total}</div></div>', unsafe_allow_html=True)
    c2.markdown(f'<div class="ep-stat"><div class="label">Sent / Drafted</div><div class="value">{sent}</div></div>', unsafe_allow_html=True)
    c3.markdown(f'<div class="ep-stat"><div class="label">Failed</div><div class="value">{failed}</div></div>', unsafe_allow_html=True)
    c4.markdown(f'<div class="ep-stat"><div class="label">Invalid</div><div class="value">{invalid}</div></div>', unsafe_allow_html=True)
    c5.markdown(f'<div class="ep-stat"><div class="label">Pending</div><div class="value">{pending}</div></div>', unsafe_allow_html=True)

    progress_value = processed / total if total > 0 else 0
    st.progress(progress_value, text=f"{processed} / {total} processed")

    # State pill
    if st.session_state.is_running:
        pill = '<span class="ep-pill wait">● Running</span>'
    elif st.session_state.pause_flag:
        pill = '<span class="ep-pill wait">⏸ Paused</span>'
    elif processed == total and total > 0:
        pill = '<span class="ep-pill ok">✓ Completed</span>'
    elif st.session_state.current_index > 0:
        pill = '<span class="ep-pill idle">⏹ Stopped</span>'
    else:
        pill = '<span class="ep-pill idle">○ Idle</span>'
    st.markdown(f"**Status:** {pill}", unsafe_allow_html=True)
    st.caption(f"Next email to send: row #{st.session_state.current_index + 1}" if pending > 0 else "All done.")
    st.markdown("</div>", unsafe_allow_html=True)

    # --- Controls ---
    st.markdown('<div class="ep-card"><h3>🎛️ Controls</h3>', unsafe_allow_html=True)
    ctrl1, ctrl2, ctrl3 = st.columns(3)
    start_clicked = ctrl1.button(
        "▶️ Start / Resume",
        use_container_width=True,
        type="primary",
        disabled=st.session_state.is_running,
    )
    pause_clicked = ctrl2.button(
        "⏸️ Pause",
        use_container_width=True,
        disabled=not st.session_state.is_running,
    )
    stop_clicked = ctrl3.button(
        "⏹️ Stop",
        use_container_width=True,
        disabled=not st.session_state.is_running,
    )
    st.markdown("</div>", unsafe_allow_html=True)

    # --- Live Status Table ---
    st.markdown('<div class="ep-card"><h3>📜 Status Log</h3>', unsafe_allow_html=True)
    status_placeholder = st.empty()
    if st.session_state.status_df is not None:
        status_placeholder.dataframe(
            st.session_state.status_df,
            use_container_width=True,
            hide_index=False,
            height=300,
        )

        # Download report
        csv_buf = io.StringIO()
        st.session_state.status_df.to_csv(csv_buf, index=False)
        st.download_button(
            "⬇️ Download Status Report (CSV)",
            data=csv_buf.getvalue(),
            file_name="xproguard_email_report.csv",
            mime="text/csv",
            use_container_width=True,
        )
    else:
        st.caption("No recipients loaded yet.")
    st.markdown("</div>", unsafe_allow_html=True)

# ---------------------------------------------------------------------------
# CORE SENDING LOGIC
# ---------------------------------------------------------------------------
def _personalize(template: str, row: pd.Series) -> str:
    """Replace {ColumnName} placeholders with values from row. Missing keys -> blank."""
    if not template:
        return ""
    out = template
    for col in row.index:
        token = "{" + str(col) + "}"
        if token in out:
            val = "" if pd.isna(row[col]) else str(row[col])
            out = out.replace(token, val)
    return out


def _text_to_html(text: str) -> str:
    """Convert plain-text body into safe HTML, preserving line breaks."""
    if not text:
        return ""
    return html_lib.escape(text).replace("\n", "<br>\n")


def _build_message(sender, to_email, subject, body, attachments,
                   body_image=None, image_link="", image_position="Top", image_width=0):
    msg = EmailMessage()
    msg["Subject"] = subject if subject else "(no subject)"
    msg["From"] = sender
    msg["To"] = to_email

    if body_image and body_image.get("data"):
        # ---- HTML email with an inline (embedded) clickable image ----
        body_html = _text_to_html(body)
        cid = make_msgid()          # e.g. <...@host>
        cid_ref = cid[1:-1]         # strip < > for use in HTML

        if image_width and int(image_width) > 0:
            size_style = f"width:{int(image_width)}px;max-width:100%;"
        else:
            size_style = "max-width:100%;"
        img_tag = (
            f'<img src="cid:{cid_ref}" alt="" '
            f'style="{size_style}height:auto;display:block;border:0;outline:none;">'
        )
        link = (image_link or "").strip()
        if link:
            img_block = (
                f'<a href="{html_lib.escape(link)}" target="_blank" '
                f'style="text-decoration:none;">{img_tag}</a>'
            )
        else:
            img_block = img_tag

        if image_position == "Bottom":
            inner = f'{body_html}<div style="margin-top:18px;">{img_block}</div>'
        else:
            inner = f'<div style="margin-bottom:18px;">{img_block}</div>{body_html}'

        full_html = (
            '<!DOCTYPE html><html><body '
            'style="font-family:Arial,Helvetica,sans-serif;font-size:14px;'
            'color:#1a2233;line-height:1.55;margin:0;padding:0;">'
            f'{inner}</body></html>'
        )

        # plain-text fallback (for clients that block HTML)
        msg.set_content(body if body else "")
        msg.add_alternative(full_html, subtype="html")

        # embed the image into the HTML alternative (multipart/related)
        img_name = body_image.get("name", "image.png")
        img_data = body_image["data"]
        ctype, _ = mimetypes.guess_type(img_name)
        if not ctype or not ctype.startswith("image/"):
            ctype = "image/png"
        img_subtype = ctype.split("/", 1)[1]
        msg.get_payload()[1].add_related(img_data, "image", img_subtype, cid=cid)
    else:
        # ---- plain-text email ----
        msg.set_content(body if body else "")

    # ---- regular downloadable attachments ----
    for att in attachments or []:
        name = att["name"]
        data = att["data"]
        ctype, _ = mimetypes.guess_type(name)
        if ctype is None:
            ctype = "application/octet-stream"
        maintype, subtype = ctype.split("/", 1)
        msg.add_attachment(data, maintype=maintype, subtype=subtype, filename=name)
    return msg


def _body_html(body, cid_ref=None, image_link="", image_position="Top", image_width=0) -> str:
    """HTML body (same look for SMTP and Outlook); optional inline image referenced as cid:<cid_ref>."""
    body_html = _text_to_html(body)
    if cid_ref:
        size_style = f"width:{int(image_width)}px;max-width:100%;" if image_width and int(image_width) > 0 else "max-width:100%;"
        img_tag = f'<img src="cid:{cid_ref}" alt="" style="{size_style}height:auto;display:block;border:0;outline:none;">'
        link = (image_link or "").strip()
        img_block = f'<a href="{html_lib.escape(link)}" target="_blank" style="text-decoration:none;">{img_tag}</a>' if link else img_tag
        if image_position == "Bottom":
            body_html = f'{body_html}<div style="margin-top:18px;">{img_block}</div>'
        else:
            body_html = f'<div style="margin-bottom:18px;">{img_block}</div>{body_html}'
    return ('<!DOCTYPE html><html><body style="font-family:Arial,Helvetica,sans-serif;font-size:14px;'
            f'color:#1a2233;line-height:1.55;margin:0;padding:0;">{body_html}</body></html>')


class OutlookSession:
    """Send (or save as draft) through the classic Outlook desktop app on Windows, via COM.
    No password: Outlook uses the account already signed in on this PC."""
    PR_ATTACH_CONTENT_ID = "http://schemas.microsoft.com/mapi/proptag/0x3712001F"

    def __init__(self, account="", draft_only=False):
        self.account_name = (account or "").strip().lower()
        self.draft_only = draft_only

    def __enter__(self):
        import tempfile
        try:
            import pythoncom
            import win32com.client
        except ImportError:
            raise RuntimeError("Outlook support is not installed. Run '1-Setup (Windows).bat' again.")
        pythoncom.CoInitialize()
        try:
            self.app = win32com.client.Dispatch("Outlook.Application")
        except Exception as e:
            raise RuntimeError(f"Could not open Outlook ({e}). Open the classic Outlook app, sign in, and try again.")
        self.account = None
        if self.account_name:
            for acc in self.app.Session.Accounts:
                if str(acc.SmtpAddress).lower() == self.account_name:
                    self.account = acc
                    break
            if self.account is None:
                names = ", ".join(str(a.SmtpAddress) for a in self.app.Session.Accounts)
                raise RuntimeError(f"Account '{self.account_name}' not found in Outlook. Accounts: {names}")
        self.tmp = tempfile.TemporaryDirectory()
        return self

    def __exit__(self, *exc):
        try:
            self.tmp.cleanup()
        finally:
            import pythoncom
            pythoncom.CoUninitialize()
        return False

    def _file(self, name, data):
        path = os.path.join(self.tmp.name, f"{time.time_ns()}_{os.path.basename(name)}")
        with open(path, "wb") as f:
            f.write(data)
        return path

    def send(self, to_email, subject, body, attachments, body_image=None,
             image_link="", image_position="Top", image_width=0):
        mail = self.app.CreateItem(0)  # 0 = olMailItem
        if self.account is not None:
            mail._oleobj_.Invoke(*(64209, 0, 8, 0, self.account))  # SendUsingAccount (works for drafts too)
        mail.To = to_email
        mail.Subject = subject if subject else "(no subject)"
        if body_image and body_image.get("data"):
            cid = f"img{time.time_ns()}"
            att = mail.Attachments.Add(self._file(body_image.get("name", "image.png"), body_image["data"]), 1, 0)
            att.PropertyAccessor.SetProperty(self.PR_ATTACH_CONTENT_ID, cid)
            mail.HTMLBody = _body_html(body, cid, image_link, image_position, image_width)
        else:
            mail.HTMLBody = _body_html(body)
        for a in attachments or []:
            mail.Attachments.Add(self._file(a["name"], a["data"]))
        if self.draft_only:
            mail.Save()
        else:
            mail.Send()


class OutlookMacSession:
    """Mac: drive Legacy Outlook through AppleScript (assets/outlook_mac.applescript).
    New Outlook for Mac has no scripting, so the user must switch to Legacy Outlook."""
    SCRIPT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "outlook_mac.applescript")

    def __init__(self, account="", draft_only=False):
        self.account = (account or "").strip()
        self.draft_only = draft_only

    def __enter__(self):
        import subprocess, tempfile
        self._run = subprocess.run
        chk = subprocess.run(["osascript", "-e", 'tell application "Microsoft Outlook" to get email address of every exchange account & email address of every imap account'],
                             capture_output=True, text=True, timeout=60)
        if chk.returncode != 0 or not chk.stdout.strip():
            raise RuntimeError("Outlook did not answer. Open Outlook, switch to Legacy Outlook "
                               "(Outlook menu > untick 'New Outlook'), sign in, and try again.")
        self.tmp = tempfile.TemporaryDirectory()
        return self

    def __exit__(self, *exc):
        self.tmp.cleanup()
        return False

    def _file(self, name, data):
        path = os.path.join(self.tmp.name, f"{time.time_ns()}_{os.path.basename(name)}")
        with open(path, "wb") as f:
            f.write(data)
        return path

    def send(self, to_email, subject, body, attachments, body_image=None,
             image_link="", image_position="Top", image_width=0):
        files = []
        html = _body_html(body)
        if body_image and body_image.get("data"):
            # Legacy Outlook for Mac cannot embed a cid image by script: send it as an attachment,
            # and keep the click-through link as text in the body.
            files.append(self._file(body_image.get("name", "image.png"), body_image["data"]))
            link = (image_link or "").strip()
            if link:
                extra = f'<p><a href="{html_lib.escape(link)}">{html_lib.escape(link)}</a></p>'
                html = html.replace("</body>", extra + "</body>") if image_position == "Bottom" else html.replace(
                    'padding:0;">', 'padding:0;">' + extra, 1)
        files += [self._file(a["name"], a["data"]) for a in attachments or []]
        html_path = self._file("body.html", html.encode("utf-8"))
        r = self._run(["osascript", self.SCRIPT, html_path, to_email, subject or "(no subject)",
                       "0" if self.draft_only else "1", self.account, *files],
                      capture_output=True, text=True, timeout=120)
        print(f"[outlook-mac] to={to_email} draft_only={self.draft_only} rc={r.returncode} out={r.stdout.strip()!r} err={r.stderr.strip()[:200]!r}",
              file=sys.stderr, flush=True)
        if r.returncode != 0:
            raise RuntimeError((r.stderr or r.stdout).strip()[:300])


def _validate_before_send() -> str:
    if st.session_state.recipients_df is None or len(st.session_state.recipients_df) == 0:
        return "Please upload a recipients file first."
    if st.session_state.send_via.startswith("Outlook"):
        _acc = st.session_state.outlook_account.strip()
        if _acc and not is_valid_email(_acc):
            return f"From account '{_acc}' is not a valid email (e.g. name@xproai.com). Fix it or leave it empty."
        if os.name != "nt" and sys.platform != "darwin":
            return "Outlook desktop sending works only on Windows or Mac. Choose 'Gmail / SMTP' on this computer."
    else:
        if not st.session_state.sender_email or "@" not in st.session_state.sender_email:
            return "Enter a valid sender email address in the sidebar."
        if not st.session_state.app_password:
            return "Enter your App Password in the sidebar."
    if not st.session_state.subject and not st.session_state.body:
        return "Subject and body are both empty — write your message first."
    return ""


# ---------------------------------------------------------------------------
# HANDLE CONTROL CLICKS
# ---------------------------------------------------------------------------
if pause_clicked:
    st.session_state.pause_flag = True

if stop_clicked:
    st.session_state.stop_flag = True

if start_clicked:
    err = _validate_before_send()
    if err:
        st.error(f"⚠️ {err}")
    else:
        # If everything was already done, reset to start fresh
        # In SEND mode, rows only saved as drafts earlier are sent for real.
        _todo = ["Pending"] + ([] if (st.session_state.send_via.startswith("Outlook")
                                      and st.session_state.outlook_draft_only) else ["Drafted"])
        if (
            st.session_state.status_df is not None
            and st.session_state.status_df["Status"].isin(_todo).sum() == 0
        ):
            st.info("No pending valid emails to send. Click 🔄 Reset All in the sidebar to start over.")
        else:
            st.session_state.is_running = True
            st.session_state.pause_flag = False
            st.session_state.stop_flag = False

            df = st.session_state.recipients_df
            sdf = st.session_state.status_df
            subject_tpl = st.session_state.subject
            body_tpl = st.session_state.body
            sender = st.session_state.sender_email
            password = st.session_state.app_password
            delay = int(st.session_state.delay_seconds)
            attachments = st.session_state.attachments
            body_image = st.session_state.body_image
            image_link = st.session_state.image_link
            image_position = st.session_state.image_position
            image_width = st.session_state.image_width
            smtp_host = st.session_state.smtp_host.strip() or "smtp.gmail.com"
            smtp_port = int(st.session_state.smtp_port)

            use_outlook = st.session_state.send_via.startswith("Outlook")
            draft_only = use_outlook and bool(st.session_state.outlook_draft_only)
            print(f"[start] send_via={st.session_state.send_via!r} draft_only_state={st.session_state.outlook_draft_only!r} -> draft_only={draft_only}",
                  file=sys.stderr, flush=True)
            done_status = "Drafted" if draft_only else "Sent"
            try:
                if use_outlook:
                    conn = (OutlookMacSession if sys.platform == "darwin" else OutlookSession)(
                        st.session_state.outlook_account, draft_only)
                elif smtp_port == 465:  # one SMTP session for the whole batch
                    conn = smtplib.SMTP_SSL(smtp_host, smtp_port, timeout=30)
                else:
                    conn = smtplib.SMTP(smtp_host, smtp_port, timeout=30)
                    conn.starttls()
                with conn as smtp:
                    if not use_outlook:
                        try:
                            smtp.login(sender, password)
                        except smtplib.SMTPAuthenticationError as e:
                            st.session_state.is_running = False
                            st.error(f"❌ SMTP login failed: {e}. Check sender email and App Password.")
                            st.stop()

                    # Resume from current_index
                    start_idx = 0  # finished rows are skipped below, so always scan from the top
                    for i in range(start_idx, len(df)):
                        # Check flags
                        if st.session_state.stop_flag:
                            if sdf.at[i, "Status"] == "Pending":
                                sdf.at[i, "Detail"] = "Stopped by user"
                            break
                        if st.session_state.pause_flag:
                            if sdf.at[i, "Status"] == "Pending":
                                sdf.at[i, "Detail"] = "Paused by user"
                            break

                        # Skip rows already finalized (sent / failed / invalid)
                        if sdf.at[i, "Status"] in (("Sent", "Drafted", "Failed", "Invalid") if draft_only
                                                   else ("Sent", "Failed", "Invalid")):
                            st.session_state.current_index = i + 1
                            continue

                        row = df.iloc[i]
                        to_email = str(row["Email"]).strip()

                        # Re-check validity — never send to a bad address
                        if not is_valid_email(to_email):
                            sdf.at[i, "Status"] = "Invalid"
                            sdf.at[i, "Detail"] = "Email not valid"
                            st.session_state.current_index = i + 1
                            status_placeholder.dataframe(
                                sdf, use_container_width=True, hide_index=False, height=300
                            )
                            continue

                        subject = _personalize(subject_tpl, row)
                        body = _personalize(body_tpl, row)

                        try:
                            if use_outlook:
                                smtp.send(to_email, subject, body, attachments, body_image,
                                          image_link, image_position, image_width)
                            else:
                                msg = _build_message(
                                    sender, to_email, subject, body, attachments,
                                    body_image=body_image,
                                    image_link=image_link,
                                    image_position=image_position,
                                    image_width=image_width,
                                )
                                smtp.send_message(msg)
                            sdf.at[i, "Status"] = done_status
                            sdf.at[i, "Detail"] = time.strftime("%Y-%m-%d %H:%M:%S")
                        except Exception as e:
                            sdf.at[i, "Status"] = "Failed"
                            sdf.at[i, "Detail"] = str(e)[:160]

                        st.session_state.current_index = i + 1

                        # Live update
                        status_placeholder.dataframe(
                            sdf, use_container_width=True, hide_index=False, height=300
                        )

                        # Polite delay (but check flags during sleep)
                        for _ in range(delay):
                            if st.session_state.stop_flag or st.session_state.pause_flag:
                                break
                            time.sleep(1)
            except Exception as e:
                st.error(f"❌ Sending stopped due to error: {e}")
            finally:
                st.session_state.is_running = False

            # Final flags
            if st.session_state.stop_flag:
                st.warning(f"⏹ Stopped at row {st.session_state.current_index}. Click ▶️ Start / Resume to continue from this row.")
            elif st.session_state.pause_flag:
                st.info(f"⏸ Paused at row {st.session_state.current_index}. Click ▶️ Start / Resume to continue.")
            else:
                st.success("✅ All recipients processed.")
            st.rerun()

# ---------------------------------------------------------------------------
# FOOTER
# ---------------------------------------------------------------------------
st.markdown(
    '<div class="ep-footer">© XProGuard — Internal Bulk Email Tool</div>',
    unsafe_allow_html=True,
)
