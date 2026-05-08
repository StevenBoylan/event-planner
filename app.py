import streamlit as st
import gspread
from google.oauth2.service_account import Credentials
from datetime import datetime
import pandas as pd
import os
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart

# ── Page config ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Event Invite Tracker",
    page_icon="📋",
    layout="wide",
    initial_sidebar_state="collapsed",
)

# ── Styling ───────────────────────────────────────────────────────────────────
st.markdown("""
<style>
  @import url('https://fonts.googleapis.com/css2?family=IBM+Plex+Mono:wght@400;600&family=IBM+Plex+Sans:wght@300;400;600&display=swap');
  html, body, [class*="css"] { font-family: 'IBM Plex Sans', sans-serif; background-color: #ffffff; color: #1a1a1a; }
  .stApp { background-color: #ffffff; }
  h1, h2, h3 { font-family: 'IBM Plex Mono', monospace !important; }
  .page-title { font-family: 'IBM Plex Mono', monospace; font-size: 2rem; font-weight: 600; color: #1a1a1a; border-bottom: 2px solid #e0e0e0; padding-bottom: 0.5rem; margin-bottom: 0.25rem; }
  .page-subtitle { font-size: 0.85rem; color: #666; margin-bottom: 2rem; font-family: 'IBM Plex Mono', monospace; }
  .metric-card { background: #f5f5f5; border: 1px solid #e0e0e0; border-radius: 8px; padding: 1.2rem 1.5rem; text-align: center; }
  .metric-value { font-family: 'IBM Plex Mono', monospace; font-size: 2.2rem; font-weight: 600; line-height: 1; }
  .metric-label { font-size: 0.72rem; color: #666; text-transform: uppercase; letter-spacing: 1.5px; margin-top: 0.4rem; }
  .section-header { font-family: 'IBM Plex Mono', monospace; font-size: 0.75rem; text-transform: uppercase; letter-spacing: 2px; color: #888; margin-bottom: 1rem; margin-top: 1.5rem; }
  .stTextInput > div > div > input, .stSelectbox > div > div, .stTextArea > div > div > textarea { background-color: #ffffff !important; border: 1px solid #cccccc !important; color: #1a1a1a !important; border-radius: 6px !important; }
  .stButton > button { background-color: #1a1a1a !important; color: #ffffff !important; font-family: 'IBM Plex Mono', monospace !important; font-weight: 600 !important; font-size: 0.8rem !important; letter-spacing: 1px !important; border: none !important; border-radius: 6px !important; padding: 0.6rem 1.5rem !important; width: 100%; }
  .stButton > button:hover { background-color: #065f46 !important; color: #ffffff !important; }
  .delete-btn > button { background-color: #ffffff !important; color: #b91c1c !important; border: 1px solid #b91c1c !important; font-size: 0.75rem !important; }
  .badge { display: inline-block; padding: 0.15rem 0.6rem; border-radius: 20px; font-size: 0.75rem; font-family: 'IBM Plex Mono', monospace; font-weight: 600; }
  .badge-not-contacted { background:#f3f4f6; color:#6b7280; }
  .badge-contacted { background:#dbeafe; color:#1d4ed8; }
  .badge-no-answer { background:#fef3c7; color:#b45309; }
  .badge-attending { background:#d1fae5; color:#065f46; }
  .badge-cant-attend { background:#fee2e2; color:#b91c1c; }
  .badge-outreach { background:#dbeafe; color:#1d4ed8; }
  .badge-signup { background:#d1fae5; color:#065f46; }
  .badge-inbound { background:#ede9fe; color:#6d28d9; }
  .stDataFrame { border: 1px solid #e0e0e0; border-radius: 8px; overflow: hidden; }
  hr { border-color: #e0e0e0; }
  .stTabs [data-baseweb="tab-list"] { background-color: #f0f0f0; border-radius: 8px; gap: 4px; padding: 4px; }
  .stTabs [data-baseweb="tab"] { border-radius: 6px; color: #666; font-family: 'IBM Plex Mono', monospace; font-size: 0.8rem; }
  .stTabs [aria-selected="true"] { background-color: #ffffff; color: #1a1a1a; }
</style>
""", unsafe_allow_html=True)

# ── Constants ─────────────────────────────────────────────────────────────────
SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

STATUS_OPTIONS = ["Not Contacted Yet", "Contacted", "No Answer", "Attending", "Can't Attend"]
TYPE_OPTIONS   = ["Client", "Fleet Owner", "Investor", "Advisor", "Government", "Other"]
COLUMNS        = ["Name", "Email", "Role", "Type", "Status", "Notes", "Added By", "Date Added"]

STATUS_BADGE = {
    "Not Contacted Yet": "badge-not-contacted",
    "Contacted":         "badge-contacted",
    "No Answer":         "badge-no-answer",
    "Attending":         "badge-attending",
    "Can't Attend":      "badge-cant-attend",
}

# Google Form response sheet name — must match exactly what Google creates
SIGNUP_SHEET_NAME = os.environ.get("SIGNUP_SHEET_NAME", "Event Signup (Responses)")

# Form column headers — update these if your form question text differs
FC_TIMESTAMP = "Timestamp"
FC_NAME      = "Full Name"
FC_EMAIL     = "Email"
FC_COMPANY   = "Company"
FC_AREA      = "Area of Work"
FC_GUEST     = "Bringing a guest?"
FC_SOURCE    = ""  # removed from form
FC_GOAL      = "What are you hoping to get from attending?"
FC_INVITED   = ""  # removed from form
FC_REFERRER  = ""  # removed from form

# ── Google Sheets connections ─────────────────────────────────────────────────
@st.cache_resource
def get_client():
    creds_path = os.path.join(os.path.dirname(__file__), "credentials.json")
    creds = Credentials.from_service_account_file(creds_path, scopes=SCOPES)
    return gspread.authorize(creds)

def get_tracker_sheet(client):
    sheet_name = os.environ.get("SHEET_NAME", "EventInviteTracker")
    try:
        spreadsheet = client.open(sheet_name)
    except gspread.SpreadsheetNotFound:
        raise Exception(
            f"Tracker sheet '{sheet_name}' not found. "
            "Create it in Google Drive and share it with your service account."
        )
    ws = spreadsheet.sheet1
    if not ws.row_values(1):
        ws.append_row(COLUMNS, value_input_option="RAW")
    return ws

def get_signup_sheet(client):
    try:
        spreadsheet = client.open(SIGNUP_SHEET_NAME)
        return spreadsheet.sheet1, None
    except gspread.SpreadsheetNotFound:
        return None, f"Signup sheet '{SIGNUP_SHEET_NAME}' not found."
    except Exception as e:
        return None, str(e)

# ── Data helpers ──────────────────────────────────────────────────────────────
def load_tracker(sheet):
    records = sheet.get_all_records()
    return pd.DataFrame(records) if records else pd.DataFrame(columns=COLUMNS)

def load_signups(sheet):
    records = sheet.get_all_records()
    if not records:
        return pd.DataFrame()
    return pd.DataFrame(records)

def add_contact(sheet, name, email, role, ctype, status, notes, added_by):
    row = [name, email, role, ctype, status, notes, added_by,
           datetime.now().strftime("%Y-%m-%d %H:%M")]
    sheet.append_row(row, value_input_option="RAW")

def update_status(sheet, row_index, new_status):
    sheet.update_cell(row_index + 2, COLUMNS.index("Status") + 1, new_status)

def delete_contact(sheet, row_index):
    sheet.delete_rows(row_index + 2)

def send_invite_email(to_email, subject, body):
    smtp_host = os.environ.get("SMTP_HOST", "smtp.ionos.com")
    smtp_port = int(os.environ.get("SMTP_PORT", "587"))
    smtp_user = os.environ.get("SMTP_USER", "")
    smtp_pass = os.environ.get("SMTP_PASS", "")
    if not smtp_user or not smtp_pass:
        raise ValueError("SMTP_USER and SMTP_PASS are not set in run.bat.")
    msg = MIMEMultipart()
    msg["From"] = smtp_user
    msg["To"] = to_email
    msg["Subject"] = subject
    msg.attach(MIMEText(body, "plain"))
    with smtplib.SMTP(smtp_host, smtp_port) as server:
        server.starttls()
        server.login(smtp_user, smtp_pass)
        server.send_message(msg)

# ── UI helpers ────────────────────────────────────────────────────────────────
def badge(text, cls):
    return f'<span class="badge {cls}">{text}</span>'

def status_badge(status):
    return badge(status, STATUS_BADGE.get(status, "badge-contacted"))

def source_badge(source):
    labels = {"Outreach": "badge-outreach", "Signup": "badge-signup", "Inbound": "badge-inbound"}
    return badge(source, labels.get(source, "badge-outreach"))

def render_metrics(tracker_df, signup_df):
    attending_tracker = len(tracker_df[tracker_df["Status"] == "Attending"]) if not tracker_df.empty else 0
    signup_count      = len(signup_df) if signup_df is not None and not signup_df.empty else 0
    total             = len(tracker_df) + signup_count
    contacted         = len(tracker_df[tracker_df["Status"] == "Contacted"]) if not tracker_df.empty else 0
    no_answer         = len(tracker_df[tracker_df["Status"] == "No Answer"]) if not tracker_df.empty else 0

    cols = st.columns(5)
    cards = [
        (cols[0], total,             "#e8e8e8", "Total"),
        (cols[1], attending_tracker, "#34d399", "Attending (Outreach)"),
        (cols[2], signup_count,      "#c084fc", "Form Signups"),
        (cols[3], contacted,         "#60a5fa", "Contacted"),
        (cols[4], no_answer,         "#f59e0b", "No Answer"),
    ]
    for col, val, colour, label in cards:
        with col:
            st.markdown(f"""
            <div class="metric-card">
              <div class="metric-value" style="color:{colour}">{val}</div>
              <div class="metric-label">{label}</div>
            </div>""", unsafe_allow_html=True)

# ── Main ──────────────────────────────────────────────────────────────────────
def main():
    if "email_subject" not in st.session_state:
        st.session_state.email_subject = "You're Invited — Mirality Event"
    if "email_body" not in st.session_state:
        st.session_state.email_body = (
            "Dear {first_name},\n\n"
            "We would like to personally invite you to our upcoming Mirality event. "
            "We believe your presence would add tremendous value and we would be honoured to have you join us.\n\n"
            "Please let us know if you are able to attend — we would love to confirm your place.\n\n"
            "Kind regards,\n"
            "The Mirality Team"
        )

    st.markdown('<div class="page-title">📋 Event Invite Tracker</div>', unsafe_allow_html=True)
    st.markdown('<div class="page-subtitle">Mirality Event — Outreach, Signups & Headcount</div>', unsafe_allow_html=True)

    # Connect
    try:
        client = get_client()
    except Exception as e:
        st.error(f"Credentials error: {e}\n\nMake sure credentials.json is in the project folder.")
        st.stop()

    try:
        tracker_sheet = get_tracker_sheet(client)
    except Exception as e:
        st.error(str(e))
        st.stop()

    signup_sheet, signup_err = get_signup_sheet(client)

    tracker_df = load_tracker(tracker_sheet)
    signup_df  = load_signups(signup_sheet) if signup_sheet else None

    # Metrics
    render_metrics(tracker_df, signup_df)
    st.markdown("<br>", unsafe_allow_html=True)

    # Tabs
    tab_tracker, tab_signups, tab_combined, tab_add, tab_edit, tab_email = st.tabs([
        "  📋  Outreach List  ",
        "  📝  Form Signups  ",
        "  👥  Combined View  ",
        "  ➕  Add Contact  ",
        "  ✏️  Update Status  ",
        "  ✉️  Send Email  ",
    ])

    # ── TAB 1: Outreach List ──────────────────────────────────────────────────
    with tab_tracker:
        st.markdown('<div class="section-header">Direct Outreach Contacts</div>', unsafe_allow_html=True)

        col_f1, col_f2, col_f3 = st.columns([2, 2, 3])
        with col_f1:
            sf = st.selectbox("Filter by Status", ["All"] + STATUS_OPTIONS, key="sf")
        with col_f2:
            tf = st.selectbox("Filter by Type", ["All"] + TYPE_OPTIONS, key="tf")
        with col_f3:
            search = st.text_input("Search name / email / role", placeholder="Type to search…", key="search")

        filtered = tracker_df.copy()
        if sf != "All":
            filtered = filtered[filtered["Status"] == sf]
        if tf != "All":
            filtered = filtered[filtered["Type"] == tf]
        if search:
            mask = (
                filtered["Name"].str.contains(search, case=False, na=False) |
                filtered["Email"].str.contains(search, case=False, na=False) |
                filtered["Role"].str.contains(search, case=False, na=False)
            )
            filtered = filtered[mask]

        st.markdown(f'<div class="section-header">{len(filtered)} contact(s)</div>', unsafe_allow_html=True)

        if filtered.empty:
            st.info("No contacts match the current filters.")
        else:
            hcols = st.columns([3, 3, 2, 2, 2, 3, 2])
            for c, h in zip(hcols, ["Name", "Email", "Role", "Type", "Status", "Notes", "Added By"]):
                c.markdown(f"**{h}**")
            st.markdown("<hr style='margin:0.3rem 0 0.5rem'>", unsafe_allow_html=True)
            for _, row in filtered.iterrows():
                cols = st.columns([3, 3, 2, 2, 2, 3, 2])
                cols[0].write(row.get("Name", ""))
                cols[1].write(row.get("Email", ""))
                cols[2].write(row.get("Role", ""))
                cols[3].write(row.get("Type", ""))
                cols[4].markdown(status_badge(row.get("Status", "")), unsafe_allow_html=True)
                cols[5].write(row.get("Notes", ""))
                cols[6].write(row.get("Added By", ""))

        if not filtered.empty:
            st.markdown("<br>", unsafe_allow_html=True)
            csv = filtered.to_csv(index=False).encode("utf-8")
            st.download_button("⬇ Export as CSV", csv, "outreach_list.csv", "text/csv")

    # ── TAB 2: Form Signups ───────────────────────────────────────────────────
    with tab_signups:
        st.markdown('<div class="section-header">Google Form Responses</div>', unsafe_allow_html=True)

        if signup_err:
            st.warning(f"Form responses not connected yet: {signup_err}")
            st.markdown("""
            **To connect:**
            1. Create your Google Form and link it to a Google Sheet
            2. Share that sheet with your service account email (Editor access)
            3. Set the sheet name in `run.bat`: `set SIGNUP_SHEET_NAME=Your Sheet Name`
            4. Restart the app
            """)
        elif signup_df is None or signup_df.empty:
            st.info("No signups yet.")
        else:
            # Area filter
            areas = ["All"] + sorted(signup_df[FC_AREA].dropna().unique().tolist()) if FC_AREA in signup_df.columns else ["All"]
            area_f = st.selectbox("Filter by Area of Work", areas, key="area_f")
            invited_f = st.selectbox("Filter by Invited Status", ["All", "Yes", "No"], key="inv_f")

            view = signup_df.copy()
            if area_f != "All" and FC_AREA in view.columns:
                view = view[view[FC_AREA] == area_f]
            if invited_f != "All" and FC_INVITED in view.columns:
                view = view[view[FC_INVITED] == invited_f]

            st.markdown(f'<div class="section-header">{len(view)} signup(s)</div>', unsafe_allow_html=True)

            display_cols = [c for c in [FC_NAME, FC_EMAIL, FC_COMPANY, FC_AREA, FC_GUEST, FC_SOURCE, FC_INVITED, FC_REFERRER] if c in view.columns]
            st.dataframe(view[display_cols], use_container_width=True, hide_index=True)

            csv = view.to_csv(index=False).encode("utf-8")
            st.download_button("⬇ Export signups as CSV", csv, "signups.csv", "text/csv")

    # ── TAB 3: Combined View ──────────────────────────────────────────────────
    with tab_combined:
        st.markdown('<div class="section-header">All Attendees — Outreach + Signups</div>', unsafe_allow_html=True)

        # Build unified dataframe
        rows = []

        for _, r in tracker_df.iterrows():
            rows.append({
                "Name":    r.get("Name", ""),
                "Email":   r.get("Email", ""),
                "Company": r.get("Role", ""),
                "Source":  "Outreach",
                "Status":  r.get("Status", ""),
                "Type":    r.get("Type", ""),
                "Notes":   r.get("Notes", ""),
            })

        if signup_df is not None and not signup_df.empty:
            tracker_emails = set(tracker_df["Email"].str.lower().dropna()) if not tracker_df.empty else set()
            for _, r in signup_df.iterrows():
                email = str(r.get(FC_EMAIL, "")).strip().lower()
                invited = str(r.get(FC_INVITED, "")).strip()
                # Classify: on tracker = Signup (known), not on tracker + not personally invited = Inbound
                if email in tracker_emails:
                    source = "Signup"
                elif invited.lower() == "no":
                    source = "Inbound"
                else:
                    source = "Signup"
                rows.append({
                    "Name":    r.get(FC_NAME, ""),
                    "Email":   r.get(FC_EMAIL, ""),
                    "Company": r.get(FC_COMPANY, ""),
                    "Source":  source,
                    "Status":  "Attending" if source in ("Signup", "Inbound") else "",
                    "Type":    r.get(FC_AREA, ""),
                    "Notes":   r.get(FC_REFERRER, ""),
                })

        combined = pd.DataFrame(rows)

        if combined.empty:
            st.info("No data yet.")
        else:
            # Summary by source
            c1, c2, c3 = st.columns(3)
            for col, src, colour in [(c1, "Outreach", "#60a5fa"), (c2, "Signup", "#86efac"), (c3, "Inbound", "#c084fc")]:
                count = len(combined[combined["Source"] == src])
                with col:
                    st.markdown(f"""
                    <div class="metric-card">
                      <div class="metric-value" style="color:{colour}">{count}</div>
                      <div class="metric-label">{src}</div>
                    </div>""", unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)

            src_filter = st.selectbox("Filter by Source", ["All", "Outreach", "Signup", "Inbound"], key="src_f")
            view = combined if src_filter == "All" else combined[combined["Source"] == src_filter]

            st.markdown(f'<div class="section-header">{len(view)} total</div>', unsafe_allow_html=True)

            hcols = st.columns([3, 3, 3, 2, 2])
            for c, h in zip(hcols, ["Name", "Email", "Company / Area", "Source", "Status"]):
                c.markdown(f"**{h}**")
            st.markdown("<hr style='margin:0.3rem 0 0.5rem'>", unsafe_allow_html=True)

            for _, row in view.iterrows():
                cols = st.columns([3, 3, 3, 2, 2])
                cols[0].write(row.get("Name", ""))
                cols[1].write(row.get("Email", ""))
                cols[2].write(row.get("Company", ""))
                cols[3].markdown(source_badge(row.get("Source", "")), unsafe_allow_html=True)
                cols[4].markdown(status_badge(row.get("Status", "")) if row.get("Status") else "", unsafe_allow_html=True)

            st.markdown("<br>", unsafe_allow_html=True)
            csv = view.to_csv(index=False).encode("utf-8")
            st.download_button("⬇ Export combined list as CSV", csv, "combined_attendees.csv", "text/csv")

    # ── TAB 4: Add Contact ────────────────────────────────────────────────────
    with tab_add:
        st.markdown('<div class="section-header">New Contact</div>', unsafe_allow_html=True)
        c1, c2 = st.columns(2)
        with c1:
            name     = st.text_input("Full Name *", placeholder="e.g. Jerome Dupont")
            email    = st.text_input("Email Address *", placeholder="email@example.com")
            role     = st.text_input("Role / Company", placeholder="e.g. CEO at LogiFleet GmbH")
        with c2:
            ctype    = st.selectbox("Type *", TYPE_OPTIONS)
            status   = st.selectbox("Status *", STATUS_OPTIONS)
            added_by = st.text_input("Your Name *", placeholder="Who is adding this?")
        notes = st.text_area("Notes", placeholder="Any context, how you know them, etc.", height=80)

        if st.button("Add Contact"):
            if not name or not email or not added_by:
                st.error("Name, Email and Your Name are required.")
            else:
                try:
                    add_contact(tracker_sheet, name, email, role, ctype, status, notes, added_by)
                    st.success(f"✓ {name} added.")
                    st.cache_resource.clear()
                    st.rerun()
                except Exception as e:
                    st.error(f"Failed: {e}")

    # ── TAB 5: Update Status ──────────────────────────────────────────────────
    with tab_edit:
        st.markdown('<div class="section-header">Update or Remove a Contact</div>', unsafe_allow_html=True)

        if tracker_df.empty:
            st.info("No contacts yet.")
        else:
            options = tracker_df.apply(
                lambda r: f"{r['Name']} — {r['Email']} ({r['Status']})", axis=1
            ).tolist()
            selected = st.selectbox("Select contact", options)
            idx = options.index(selected)
            current = tracker_df.iloc[idx]["Status"]
            new_status = st.selectbox("New Status", STATUS_OPTIONS,
                                      index=STATUS_OPTIONS.index(current) if current in STATUS_OPTIONS else 0)

            col_u, col_d = st.columns([3, 1])
            with col_u:
                if st.button("Update Status"):
                    try:
                        update_status(tracker_sheet, idx, new_status)
                        st.success("Updated.")
                        st.cache_resource.clear()
                        st.rerun()
                    except Exception as e:
                        st.error(str(e))
            with col_d:
                st.markdown('<div class="delete-btn">', unsafe_allow_html=True)
                if st.button("Delete"):
                    try:
                        delete_contact(tracker_sheet, idx)
                        st.warning(f"Deleted {tracker_df.iloc[idx]['Name']}.")
                        st.cache_resource.clear()
                        st.rerun()
                    except Exception as e:
                        st.error(str(e))
                st.markdown('</div>', unsafe_allow_html=True)

    # ── TAB 6: Send Email ─────────────────────────────────────────────────────
    with tab_email:
        smtp_configured = bool(os.environ.get("SMTP_USER") and os.environ.get("SMTP_PASS"))
        if not smtp_configured:
            st.warning("SMTP credentials not set. Add SMTP_USER and SMTP_PASS to run.bat and restart the app.")

        st.markdown('<div class="section-header">Select Contact</div>', unsafe_allow_html=True)

        if tracker_df.empty:
            st.info("No contacts yet.")
        else:
            send_options = tracker_df.apply(
                lambda r: f"{r['Name']} — {r['Email']} ({r['Status']})", axis=1
            ).tolist()
            send_selected = st.selectbox("Contact to email", send_options, key="send_contact")
            send_idx      = send_options.index(send_selected)
            send_record   = tracker_df.iloc[send_idx]
            full_name     = send_record.get("Name", "")
            first_name    = full_name.split()[0] if full_name else ""
            contact_email = send_record.get("Email", "")

            st.markdown('<div class="section-header">Email Template</div>', unsafe_allow_html=True)
            st.caption("Use **{first_name}** for their first name or **{name}** for their full name.")

            col_t1, col_t2 = st.columns(2)
            with col_t1:
                new_subject = st.text_input("Subject", value=st.session_state.email_subject, key="tpl_subject")
                new_body    = st.text_area("Body", value=st.session_state.email_body, height=240, key="tpl_body")
                if st.button("Save as default template"):
                    st.session_state.email_subject = new_subject
                    st.session_state.email_body    = new_body
                    st.success("Template saved.")

            with col_t2:
                preview_subject = new_subject.replace("{first_name}", first_name).replace("{name}", full_name)
                preview_body    = new_body.replace("{first_name}", first_name).replace("{name}", full_name)
                st.markdown("**Preview**")
                st.markdown(f"**To:** {full_name} `<{contact_email}>`")
                st.markdown(f"**Subject:** {preview_subject}")
                st.markdown("---")
                st.text(preview_body)

            st.markdown("<br>", unsafe_allow_html=True)
            if st.button("Send Email →", disabled=not smtp_configured):
                if not contact_email:
                    st.error("This contact has no email address.")
                else:
                    try:
                        send_invite_email(contact_email, preview_subject, preview_body)
                        update_status(tracker_sheet, send_idx, "Contacted")
                        st.success(f"✓ Email sent to {full_name} and status set to Contacted.")
                        st.cache_resource.clear()
                        st.rerun()
                    except Exception as e:
                        st.error(f"Failed to send: {e}")

if __name__ == "__main__":
    main()
