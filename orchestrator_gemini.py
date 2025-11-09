# orchestrator_gemini.py
# Local outreach orchestrator using:
# - Google Sheets API (service account)
# - Gmail API (per-account OAuth user tokens)
# - Gemini (google-generativeai) for drafting
#
# Usage (Windows CMD, one-time env setup each session):
#   cd /d C:\Users\ishan\hermes-outreach
#   .\.venv\Scripts\activate
#   set GEMINI_API_KEY=YOUR_GEMINI_API_KEY
#   python orchestrator_gemini.py draft      # create drafts for rows needing work
#   python orchestrator_gemini.py approve    # interactive approve/edit/send
#
# Sheet columns (row 1 headers, exact names):
# A Name | B Source | C Identifier | D GmailAccount | E Notes/Context | F Status | G Subject | H LastTouched | I Draft | J Approved
#
# Sources: gmail | linkedin  (LinkedIn stays manual-send; we output text and mark "Ready to Copy")

import os, sys, base64, re
from datetime import datetime
from dateutil import tz

import google.generativeai as genai

from google.oauth2 import service_account
from google.oauth2.credentials import Credentials
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.errors import HttpError

# ---------- CONFIG ----------
SPREADSHEET_ID = "1-iafL-gjodj_llShxjr7jM6i8Un5frQ1Q1HvB-IKmnQ"
TAB_NAME = "Contacts"              # Change if your tab is named differently
RANGE = f"'{TAB_NAME}'!A1:J"       # Includes headers
DEFAULT_EMAIL_SUBJECT = "Quick follow-up"
TIMEZONE = "America/Los_Angeles"   # For timestamps
NEWER_THAN_DAYS = 365

# How much history to pull for context
MAX_THREADS = 3
MAX_MSGS_PER_THREAD = 5
SNIPPET_CHARS = 300

# File paths (relative)
SHEETS_SA_JSON = os.path.join("creds", "sheets-service-account.json")
GMAIL_PERSONAL_OAUTH = os.path.join("creds", "gmail-personal-oauth.json")
GMAIL_UCLA_OAUTH     = os.path.join("creds", "gmail-ucla-oauth.json")
TOKENS_DIR_PERSONAL  = os.path.join("tokens", "personal")
TOKENS_DIR_UCLA      = os.path.join("tokens", "ucla")

# Gmail & Sheets API scopes
GMAIL_SCOPES = [
    "https://www.googleapis.com/auth/gmail.send",   # explicit send permission
    "https://www.googleapis.com/auth/gmail.modify"  # labels/threads if needed
]
SHEETS_SCOPES = ["https://www.googleapis.com/auth/spreadsheets"]

# ---------- UTIL ----------
def now_local_str():
    tzinfo = tz.gettz(TIMEZONE)
    return datetime.now(tzinfo).strftime("%Y-%m-%d %H:%M")

def ensure_dir(path):
    if not os.path.isdir(path):
        os.makedirs(path, exist_ok=True)

def decode_gmail_body(msg):
    """Return a text body for a Gmail message; prefer text/plain, fallback to stripped HTML/snippet."""
    payload = msg.get("payload", {})
    body_texts = []

    def walk_parts(part):
        if "parts" in part:
            for p in part["parts"]:
                walk_parts(p)
        else:
            mime = part.get("mimeType", "")
            data = part.get("body", {}).get("data")
            if data and ("text/plain" in mime or "text/html" in mime):
                try:
                    txt = base64.urlsafe_b64decode(data.encode("utf-8")).decode("utf-8", errors="ignore")
                    if "text/html" in mime:
                        txt = re.sub(r"<[^>]+>", " ", txt)
                    body_texts.append(re.sub(r"\s+", " ", txt).strip())
                except Exception:
                    pass

    if payload:
        walk_parts(payload)

    text = " ".join(body_texts).strip()
    if not text:
        text = msg.get("snippet", "").strip()
    text = text or "(no content)"
    if len(text) > SNIPPET_CHARS:
        text = text[:SNIPPET_CHARS] + "…"
    return text

def header_lookup(headers, name):
    """Case-insensitive lookup of an email header."""
    name_l = name.lower()
    for h in headers or []:
        if h.get("name","").lower() == name_l:
            return h.get("value","")
    return ""

def parse_from_address(from_header):
    """Return a lowercased email address from a From: header."""
    if not from_header:
        return ""
    m = re.search(r"<([^>]+)>", from_header)
    if m:
        return m.group(1).lower()
    return from_header.strip().lower()

# ---------- AUTH ----------
def sheets_service():
    if not os.path.isfile(SHEETS_SA_JSON):
        sys.exit(f"Missing service account JSON at {SHEETS_SA_JSON}")
    creds = service_account.Credentials.from_service_account_file(
        SHEETS_SA_JSON, scopes=SHEETS_SCOPES
    )
    return build("sheets", "v4", credentials=creds)

def gmail_service(which):
    """which: 'personal' or 'ucla'"""
    if which == "personal":
        client_json = GMAIL_PERSONAL_OAUTH
        token_dir = TOKENS_DIR_PERSONAL
    else:
        client_json = GMAIL_UCLA_OAUTH
        token_dir = TOKENS_DIR_UCLA

    ensure_dir(token_dir)
    token_path = os.path.join(token_dir, "token.json")

    creds = None
    if os.path.exists(token_path):
        creds = Credentials.from_authorized_user_file(token_path, scopes=GMAIL_SCOPES)

    if not creds or not creds.valid:
        flow = InstalledAppFlow.from_client_secrets_file(client_json, GMAIL_SCOPES)
        creds = flow.run_local_server(port=0)
        with open(token_path, "w") as f:
            f.write(creds.to_json())

    return build("gmail", "v1", credentials=creds)

# ---------- SHEETS IO ----------
def read_contacts():
    svc = sheets_service()
    resp = svc.spreadsheets().values().get(spreadsheetId=SPREADSHEET_ID, range=RANGE).execute()
    values = resp.get("values", [])
    if not values:
        return [], {}

    headers = [h.strip() for h in values[0]]
    needed = ["Name","Source","Identifier","GmailAccount","Notes/Context","Status","Subject","LastTouched","Draft","Approved"]
    header_map = {h:i for i,h in enumerate(headers)}
    changed = False
    for h in needed:
        if h not in header_map:
            headers.append(h)
            header_map[h] = len(headers)-1
            changed = True

    rows = values[1:]
    if changed:
        sheets_service().spreadsheets().values().update(
            spreadsheetId=SPREADSHEET_ID,
            range=f"'{TAB_NAME}'!A1",
            valueInputOption="RAW",
            body={"values":[headers]}
        ).execute()

    norm = []
    for r in rows:
        r = r + [""]*(len(headers)-len(r))
        norm.append(r)
    return norm, {h:i for i,h in enumerate(headers)}

def write_rows(updates):
    """updates: list of (row_index_1_based, col_index_1_based, value)"""
    if not updates:
        return
    svc = sheets_service()
    data = []
    for r,c,v in updates:
        a1 = f"'{TAB_NAME}'!{col_to_letter(c)}{r}"
        data.append({"range": a1, "values": [[v]]})
    svc.spreadsheets().values().batchUpdate(
        spreadsheetId=SPREADSHEET_ID,
        body={"valueInputOption":"RAW","data":data}
    ).execute()

def col_to_letter(col):
    s=""
    while col>0:
        col, rem = divmod(col-1, 26)
        s = chr(65+rem)+s
    return s

# ---------- EMAIL HISTORY (multi-thread) ----------
def fetch_email_history_summary(gmail, contact_email):
    """
    Pull up to MAX_THREADS recent threads with the contact within NEWER_THAN_DAYS.
    For each thread, include up to MAX_MSGS_PER_THREAD recent messages.
    Return:
      summary_text: compact, model-friendly digest
      recent_subject: subject of the most recent thread (for suggested subject)
    """
    q = f'(from:{contact_email} OR to:{contact_email}) newer_than:{NEWER_THAN_DAYS}d'
    try:
        threads_resp = gmail.users().threads().list(userId="me", q=q, maxResults=MAX_THREADS).execute()
        threads = threads_resp.get("threads", [])
        if not threads:
            return "No recent Gmail conversation found.", ""

        digest_lines = []
        recent_subject = ""

        for t_idx, tmeta in enumerate(threads, start=1):
            t = gmail.users().threads().get(userId="me", id=tmeta["id"]).execute()
            msgs = t.get("messages", [])
            msgs = msgs[-MAX_MSGS_PER_THREAD:] if MAX_MSGS_PER_THREAD else msgs

            # Subject from the last message headers
            subj = ""
            if msgs:
                hdrs_last = msgs[-1].get("payload", {}).get("headers", [])
                subj = header_lookup(hdrs_last, "Subject")
                if t_idx == 1:  # most recent thread
                    recent_subject = subj or recent_subject

            if subj:
                digest_lines.append(f"\nTHREAD {t_idx}: Subject: {subj}")

            for m in msgs:
                hdrs = m.get("payload", {}).get("headers", [])
                date = header_lookup(hdrs, "Date")
                frm  = header_lookup(hdrs, "From")
                from_addr = parse_from_address(frm)
                direction = "THEM" if contact_email.lower() in from_addr else "YOU"
                body = decode_gmail_body(m)
                digest_lines.append(f"- [{direction} @ {date}] {body}")

        summary_text = "Recent Gmail history (most recent threads first):\n" + "\n".join(digest_lines)
        return summary_text, recent_subject

    except HttpError as e:
        return f"⚠️ Gmail error: {e}", ""

# ---------- GEMINI DRAFT (auto-pick available model) ----------
def gemini_draft(context, source, name):
    import re
    api_key = os.environ.get("GEMINI_API_KEY")
    if not api_key:
        sys.exit("Set GEMINI_API_KEY first.")
    genai.configure(api_key=api_key)

    preferred_patterns = [
        r"gemini-2\.5-flash(\b|-)",
        r"gemini-flash-latest",
        r"gemini-2\.0-flash(\b|-)",
        r"gemini-2\.5-pro(\b|-)",
        r"gemini-pro-latest",
    ]
    common_candidates = [
        "gemini-2.5-flash",
        "gemini-flash-latest",
        "gemini-2.0-flash",
        "gemini-2.5-pro",
        "gemini-pro-latest",
    ]

    prompt = f"""
You are a concise outreach assistant for Ishani.
Channel: {source}
Contact: {name}

Use the following prior email/conversation context in your reasoning:
{context}

Write a short, warm follow-up (<120 words), reference one specific detail (date, topic, or action),
offer two time options for a quick call/demo, end with "— Ishani".
If channel looks like chat (whatsapp/linkedin), keep 2-3 short lines.
"""

    last_err = None
    for m in common_candidates:
        try:
            model = genai.GenerativeModel(m)
            resp = model.generate_content(prompt)
            text = (resp.text or "").strip()
            if text:
                return text
        except Exception as e:
            last_err = e
            continue

    try:
        available = [md.name for md in genai.list_models()]
    except Exception as e:
        raise SystemExit(f"Could not list models. Last error: {last_err or e}")

    chosen = None
    for pat in preferred_patterns:
        for name_av in available:
            if re.search(pat, name_av):
                chosen = name_av
                break
        if chosen:
            break
    if not chosen:
        for name_av in available:
            if "gemini" in name_av:
                chosen = name_av
                break
    if not chosen:
        raise SystemExit(
            "No suitable Gemini model found.\nAvailable:\n- " + "\n- ".join(available) +
            (f"\nLast error: {last_err}" if last_err else "")
        )

    try:
        model = genai.GenerativeModel(chosen)
        resp = model.generate_content(prompt)
        text = (resp.text or "").strip()
        if text:
            return text
    except Exception as e:
        raise SystemExit(
            f"Chosen model '{chosen}' failed. "
            f"Available were:\n- " + "\n- ".join(available) + f"\nError: {e}"
        )

# ---------- GMAIL LOGGING HELPERS ----------
def gmail_profile_email(gmail):
    try:
        prof = gmail.users().getProfile(userId="me").execute()
        return prof.get("emailAddress", "(unknown)")
    except Exception:
        return "(unknown)"

# ---------- CORE FLOWS ----------
def run_draft():
    rows, H = read_contacts()
    if not rows:
        print("No rows found.")
        return

    updates=[]
    col = lambda name: H[name]+1

    for i,row in enumerate(rows, start=2):
        name   = row[H["Name"]].strip()
        source = row[H["Source"]].strip().lower()
        ident  = row[H["Identifier"]].strip()
        acct   = row[H["GmailAccount"]].strip().lower()
        notes  = row[H["Notes/Context"]]
        status = row[H["Status"]].strip()
        subject= row[H["Subject"]].strip()

        if not name or not source or not ident:
            continue
        if status not in ("","Drafted","Needs Approval"):
            continue

        # Build rich prior context
        prior_parts = []
        if notes:
            prior_parts.append(f"Notes:\n{notes}")
        recent_subject = ""

        if source=="gmail":
            if acct not in ("personal","ucla"):
                prior_parts.append("⚠️ Missing GmailAccount (use 'personal' or 'ucla')")
            else:
                svc = gmail_service(acct)
                hist, recent_subject = fetch_email_history_summary(svc, ident)
                prior_parts.append(hist)

        prior = "\n\n".join([p for p in prior_parts if p]).strip() or "No prior context available."

        # Draft with Gemini
        draft = gemini_draft(prior, source, name)

        # Write Draft (I), Status (F), Subject (G if missing), LastTouched (H)
        updates.append((i, col("Draft"), draft))
        updates.append((i, col("Status"), "Needs Approval"))

        # If email subject is empty, propose one from most recent thread
        if source=="gmail":
            subj_suggestion = (recent_subject or "").strip()
            if not subject:
                updates.append((i, col("Subject"), subj_suggestion if subj_suggestion else DEFAULT_EMAIL_SUBJECT))

        updates.append((i, col("LastTouched"), now_local_str()))
        print(f"Drafted for {name} ({source})")

    write_rows(updates)
    print("Done. Open the sheet to review drafts in column I and set for approval.")

def run_approve_send():
    rows, H = read_contacts()
    if not rows:
        print("No rows found.")
        return

    needing=[]
    for i,row in enumerate(rows, start=2):
        status = row[H["Status"]].strip()
        if status=="Needs Approval":
            needing.append((i,row))
    if not needing:
        print("Nothing to approve. Run 'draft' first.")
        return

    print("\nItems needing approval:")
    for i,row in needing:
        name_val   = row[H['Name']]
        source_val = row[H['Source']]
        ident_val  = row[H['Identifier']]
        print(f"- Row {i}: {name_val} [{source_val}] -> {ident_val}")

    print("\nType commands like:")
    print("  APPROVE 12            (row number)")
    print("  EDIT 12: <new text>   (replace draft)")
    print("  SKIP                  (finish without sending)")
    print("When done approving/edits, type SEND to send all approved.")

    approved=set()
    edits={}
    while True:
        cmd=input("\n> ").strip()
        if not cmd: continue
        if cmd.upper().startswith("APPROVE"):
            m=re.match(r"APPROVE\s+(\d+)", cmd, re.I)
            if m:
                approved.add(int(m.group(1)))
                print(f"Marked row {m.group(1)} approved.")
            else:
                print("Format: APPROVE <row>")
        elif cmd.upper().startswith("EDIT"):
            m=re.match(r"EDIT\s+(\d+)\s*:\s*(.+)", cmd, re.I)
            if m:
                r=int(m.group(1)); text=m.group(2)
                edits[r]=text
                print(f"Edited row {r}.")
            else:
                print("Format: EDIT <row>: <text>")
        elif cmd.upper()=="SEND":
            break
        elif cmd.upper()=="SKIP":
            print("Skipping send.")
            return
        else:
            print("Commands: APPROVE <row> | EDIT <row>: <text> | SEND | SKIP")

    # Apply edits to sheet
    up=[]
    col = lambda name: H[name]+1
    for r,text in edits.items():
        up.append((r, col("Draft"), text))
    write_rows(up)

    # Re-read to get final drafts
    rows, H = read_contacts()

    # Send approved
    updates=[]
    sent_summary=[]
    for r,_row in needing:
        if r not in approved:
            continue
        row=rows[r-2]
        name   = row[H["Name"]].strip()
        source = row[H["Source"]].strip().lower()
        ident  = row[H["Identifier"]].strip()
        acct   = row[H["GmailAccount"]].strip().lower()
        subject= row[H["Subject"]].strip() or DEFAULT_EMAIL_SUBJECT
        draft  = row[H["Draft"]].strip()

        updates.append((r, col("Approved"), draft))

        try:
            if source=="gmail":
                if acct not in ("personal","ucla"):
                    raise RuntimeError("Missing GmailAccount (personal/ucla).")
                gmail = gmail_service(acct)
                print(f"Preparing to send for row {r} using account '{acct}'")
                msg_id = send_gmail_simple(gmail, ident, subject, draft)
                updates.append((r, col("Status"), "Sent"))
            elif source=="linkedin":
                updates.append((r, col("Status"), "Ready to Copy"))
            else:
                updates.append((r, col("Status"), "Error: Unsupported source"))
        except Exception as e:
            print(f"✖ Error sending row {r}: {e}")
            updates.append((r, col("Status"), f"Error: {e}"))

        updates.append((r, col("LastTouched"), now_local_str()))
        sent_summary.append(f"{name} [{source}] -> {ident}")

    write_rows(updates)

    print("\nSummary:")
    for s in sent_summary:
        print(" - " + s)
    print("\nDone. Check your sheet for Status/Approved text.\n")

def send_gmail_simple(gmail, to_addr, subject, body):
    import email, email.policy, email.utils
    acct = gmail_profile_email(gmail)
    print(f"Sending via Gmail account: {acct}")
    print(f"To: {to_addr}")
    print(f"Subject: {subject}")

    msg = email.message.EmailMessage(policy=email.policy.SMTP)
    msg["To"] = to_addr
    # Let Gmail set the actual From for the authenticated user:
    msg["From"] = email.utils.formataddr(("Ishani", ""))
    msg["Subject"] = subject
    msg.set_content(body)

    raw = base64.urlsafe_b64encode(msg.as_bytes()).decode("utf-8")
    resp = gmail.users().messages().send(userId="me", body={"raw": raw}).execute()
    msg_id = resp.get("id")
    thread_id = resp.get("threadId")
    print(f"✔ Sent. Gmail message id: {msg_id} (thread: {thread_id})")
    print("Open (try both if you use multiple Chrome profiles):")
    print(f" - https://mail.google.com/mail/u/0/#all/{msg_id}")
    print(f" - https://mail.google.com/mail/u/1/#all/{msg_id}")
    return msg_id

# ---------- MAIN ----------
if __name__=="__main__":
    if len(sys.argv)<2 or sys.argv[1] not in ("draft","approve"):
        print("Usage:\n  python orchestrator_gemini.py draft\n  python orchestrator_gemini.py approve")
        sys.exit(0)

    cmd=sys.argv[1]
    if cmd=="draft":
        run_draft()
    else:
        run_approve_send()
