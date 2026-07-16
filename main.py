# ─────────────────────────────────────────────────────────────
# IMPORTS
# ─────────────────────────────────────────────────────────────
import os
import smtplib
import logging
import pandas as pd
import imaplib
import time
import email.utils
import re
from email.message import EmailMessage
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
import io


# ─────────────────────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────────────────────
EXCEL_PATH             = "data.xlsx"  # Path to Excel file with student names and emails
GOOGLE_DRIVE_FOLDER_ID = "1g0r3k6n7J8K9L0M1N2O3P4Q5R6S7T8U9"  # Google Drive folder ID containing certificates
SERVICE_ACCOUNT_JSON   = "service_account.json"  # Path to Google service account JSON file
OUTPUT_FOLDER          = "output"  # Path to folder where certificates will be downloaded
LOG_FILE               = "email_log.txt"  # Log file path

SENDER_EMAIL = "your_email@gmail.com"  # Replace with your email address
PASSWORD     = "your_email_password"  # Replace with your email password or app-specific password

SMTP_HOST = "smtp.hostinger.com"
SMTP_PORT = 465
IMAP_HOST = "imap.hostinger.com"

EMAIL_SUBJECT = "Certificate"
EMAIL_BODY = (
    "Namaste {name},\n\n" 
     )

# Column positions in Excel (0-based)
COL_STUDENT_NAME = 0   # Column A = Student Name
COL_EMAIL        = 1   # Column B = Email

DRY_RUN = False  # Set True to test WITHOUT sending real emails


# ─────────────────────────────────────────────────────────────
# LOGGING
# ─────────────────────────────────────────────────────────────
os.makedirs(OUTPUT_FOLDER, exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s  %(levelname)s  %(message)s",
    handlers=[
        logging.FileHandler(LOG_FILE, encoding="utf-8"),
        logging.StreamHandler(),
    ],
)
log = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────────
# GOOGLE DRIVE — LIST ALL FILES IN FOLDER
# ─────────────────────────────────────────────────────────────
def get_drive_files(folder_id, service_account_json):
    creds = service_account.Credentials.from_service_account_file(
        service_account_json,
        scopes=["https://www.googleapis.com/auth/drive.readonly"]
    )
    service = build("drive", "v3", credentials=creds)

    results = service.files().list(
        q=f"'{folder_id}' in parents and trashed=false",
        fields="files(id, name)",
        pageSize=1000
    ).execute()

    files = results.get("files", [])
    log.info(f"Found {len(files)} files in Google Drive folder")

    drive_map = {}
    for f in files:
        original_name = f["name"]
        file_id       = f["id"]

        # Strip leading number + underscore/dash/dot e.g. "1_", "101-", "23."
        clean = re.sub(r"^\d+[_\-\.\s]+", "", original_name)

        # Remove file extension
        clean = os.path.splitext(clean)[0]

        # Normalize: lowercase and strip spaces
        clean_key = clean.strip().lower()

        drive_map[clean_key] = (file_id, original_name)
        log.info(f"  Drive file: '{original_name}' → key: '{clean_key}'")

    return service, drive_map


# ─────────────────────────────────────────────────────────────
# GOOGLE DRIVE — DOWNLOAD FILE
# ─────────────────────────────────────────────────────────────
def download_file(service, file_id, dest_path):
    request = service.files().get_media(fileId=file_id)
    with io.FileIO(dest_path, "wb") as fh:
        downloader = MediaIoBaseDownload(fh, request)
        done = False
        while not done:
            _, done = downloader.next_chunk()


# ─────────────────────────────────────────────────────────────
# FUZZY NAME MATCHING
# ─────────────────────────────────────────────────────────────
def find_certificate(student_name, drive_map):
    key = student_name.strip().lower()

    # Strategy 1 — exact match
    if key in drive_map:
        return drive_map[key]

    # Strategy 2 — student name inside drive filename
    for drive_key, val in drive_map.items():
        if key in drive_key:
            return val

    # Strategy 3 — drive filename inside student name
    for drive_key, val in drive_map.items():
        if drive_key in key:
            return val

    return None


# ─────────────────────────────────────────────────────────────
# SAVE TO SENT FOLDER (HOSTINGER)
# ─────────────────────────────────────────────────────────────
def save_to_sent_folder(msg):
    try:
        imap = imaplib.IMAP4_SSL(IMAP_HOST)
        imap.login(SENDER_EMAIL, PASSWORD)

        status, folder_list = imap.list()
        sent_folder = None

        for f in folder_list:
            decoded = f.decode()
            if "sent" in decoded.lower():
                parts = decoded.split('"')
                folder_name = parts[-2] if parts[-1].strip() == "" else parts[-1].strip()
                sent_folder = folder_name.strip()
                break

        if not sent_folder:
            sent_folder = "INBOX.Sent"

        imap.append(
            sent_folder,
            "\\Seen",
            imaplib.Time2Internaldate(time.time()),
            msg.as_bytes()
        )
        log.info(f"✔ Saved to Sent → '{sent_folder}'")
        

    except Exception as e:
        log.warning(f"Sent folder save failed: {e}")


# ─────────────────────────────────────────────────────────────
# SEND EMAIL
# ─────────────────────────────────────────────────────────────
def send_email(to_email, name, pdf_path):
    msg = EmailMessage()
    msg["From"]       = SENDER_EMAIL
    msg["To"]         = to_email
    msg["Subject"]    = EMAIL_SUBJECT
    msg["Date"]       = email.utils.formatdate(localtime=True)
    msg["Message-ID"] = email.utils.make_msgid()

    msg.set_content(EMAIL_BODY.format(name=name))

    with open(pdf_path, "rb") as f:
        msg.add_attachment(
            f.read(),
            maintype="application",
            subtype="pdf",
            filename=os.path.basename(pdf_path)
        )

    if DRY_RUN:
        log.info(f"[DRY RUN] Would send → {to_email}")
        return

    with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT) as smtp:
        smtp.login(SENDER_EMAIL, PASSWORD)
        smtp.send_message(msg)

    save_to_sent_folder(msg)


# ─────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────
def main():
    print("=" * 62)
    print("   CERTIFICATE EMAIL AUTOMATION")
    print(f"   Sender : {SENDER_EMAIL}")
    print("   MODE   : DRY RUN" if DRY_RUN else "   MODE   : LIVE (REAL EMAILS)")
    print("=" * 62)

    # ── Load Excel ──
    try:
        if EXCEL_PATH.endswith(".csv"):
            df = pd.read_csv(EXCEL_PATH, header=None)
        else:
            df = pd.read_excel(EXCEL_PATH, header=None)
    except Exception as e:
        print(f"\n❌ ERROR reading Excel: {e}")
        return

    # ── Load Drive files ──
    print("\n📂 Connecting to Google Drive...")
    try:
        service, drive_map = get_drive_files(GOOGLE_DRIVE_FOLDER_ID, SERVICE_ACCOUNT_JSON)
        print(f"✔ {len(drive_map)} certificates found in Drive")
        print("\n📋 Certificates found in Drive:")
        for k, (fid, fname) in drive_map.items():
            print(f"   → {fname}")
    except Exception as e:
        print(f"\n❌ ERROR connecting to Google Drive: {e}")
        return

    total     = len(df)
    success   = 0
    fail      = 0
    skipped   = 0
    unmatched = []

    print(f"\n📄 Total Students in Excel: {total}\n")
    print("-" * 62)

    for i, row in df.iterrows():
        row_num = i + 1

        try:
            name     = str(row.iloc[COL_STUDENT_NAME]).strip()
            email_id = str(row.iloc[COL_EMAIL]).strip()
        except Exception:
            name, email_id = "", ""

        print(f"\n[{row_num}/{total}] → {name}")

        # ── Validate name ──
        if name.lower() in ("nan", "", "none"):
            print("  ⚠ Skipped: No Name")
            skipped += 1
            continue

        # ── Validate email ──
        if (email_id.lower() in ("nan", "", "none")
                or "discontinued" in email_id.lower()
                or "@" not in email_id):
            print(f"  ⚠ Skipped: Invalid Email → '{email_id}'")
            skipped += 1
            continue

        # ── Skip discontinued students ──
        if "discontinued" in name.lower():
            print(f"  ⚠ Skipped: Discontinued")
            skipped += 1
            continue

        # ── Match certificate in Drive ──
        match = find_certificate(name, drive_map)
        if not match:
            print(f"  ✖ No certificate found for '{name}'")
            unmatched.append(name)
            fail += 1
            continue

        file_id, original_filename = match
        print(f"  📎 Matched → '{original_filename}'")

        try:
            # ── Download from Drive ──
            safe      = "".join(c for c in name if c.isalnum() or c in " _-").replace(" ", "_")
            dest_path = os.path.join(OUTPUT_FOLDER, f"{safe}.pdf")
            download_file(service, file_id, dest_path)
            print(f"  ⬇ Downloaded")

            # ── Send Email ──
            send_email(email_id, name, dest_path)
            print(f"  ✔ Email Sent → {email_id}")
            success += 1

        except Exception as e:
            print(f"  ✖ Failed: {e}")
            log.error(f"Row {row_num} ({name}): {e}")
            fail += 1

    # ── Summary ──
    print("\n" + "=" * 62)
    print("   ✅ PROCESS COMPLETED")
    print("=" * 62)
    print(f"   ✔ Successfully Sent : {success}")
    print(f"   ⚠ Skipped          : {skipped}")
    print(f"   ✖ Failed           : {fail}")
    print(f"   📁 Output Folder   : {OUTPUT_FOLDER}")
    print(f"   📋 Log File        : {LOG_FILE}")

    if unmatched:
        print(f"\n   ⚠ Unmatched Students ({len(unmatched)}) — no certificate found:")
        for u in unmatched:
            print(f"      - {u}")

    print("=" * 62)


# ─────────────────────────────────────────────────────────────
# RUN
# ─────────────────────────────────────────────────────────────
if __name__ == "__main__":
    main()