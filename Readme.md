# Certificate Email Automation

A Python automation tool to download student certificates from Google Drive and send them to students via email using data stored in an Excel or CSV file.

## Features

- Reads student names and email addresses from Excel or CSV.
- Connects to Google Drive using a Service Account.
- Automatically matches certificate PDFs with student names.
- Downloads certificates from Google Drive.
- Sends personalized emails with certificate attachments.
- Saves sent emails to the Sent folder (Hostinger IMAP).
- Generates logs for successful, skipped, and failed emails.
- Supports Dry Run mode for testing without sending emails.

---

## Project Structure

```
Certificate-Email-Automation/
│
├── main.py
├── requirements.txt
├── data.xlsx
├── service_account.json
├── output/
├── email_log.txt
└── README.md
```

---

## Requirements

- Python 3.9+
- Google Service Account
- Google Drive API enabled
- Hostinger Email Account (SMTP & IMAP)

---

## Install

Clone the repository

```bash
git clone https://github.com/yourusername/Certificate-Email-Automation.git
cd Certificate-Email-Automation
```

Install dependencies

```bash
pip install -r requirements.txt
```

---

## Configuration

Update the following variables in `main.py`:

```python
EXCEL_PATH = "data.xlsx"
GOOGLE_DRIVE_FOLDER_ID = "YOUR_FOLDER_ID"
SERVICE_ACCOUNT_JSON = "service_account.json"

SENDER_EMAIL = "your_email@example.com"
PASSWORD = "your_app_password"

SMTP_HOST = "smtp.hostinger.com"
SMTP_PORT = 465
IMAP_HOST = "imap.hostinger.com"
```

---

## Excel Format

| Student Name | Email |
|---------------|--------------------|
| John Doe | john@gmail.com |
| Jane Smith | jane@gmail.com |

The first column should contain the student name.

The second column should contain the student's email address.

---

## Google Drive

Upload all certificate PDFs into a single Google Drive folder.

Certificate filenames should match student names.

Examples:

```
John Doe.pdf
Jane Smith.pdf
101_John Doe.pdf
25-Jane Smith.pdf
```

The program automatically removes numbering prefixes and performs fuzzy matching.

---

## Running the Program

```bash
python main.py
```

---

## Dry Run Mode

To test without sending emails:

```python
DRY_RUN = True
```

The program will perform all matching and downloading steps but will not send emails.

---

## Output

Downloaded certificates are saved in:

```
output/
```

Logs are saved in:

```
email_log.txt
```

---

## Technologies Used

- Python
- Pandas
- Google Drive API
- Google Service Account
- SMTP
- IMAP
- EmailMessage
- OpenPyXL

---

