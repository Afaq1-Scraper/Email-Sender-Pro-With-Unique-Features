# 📧 Email Sender Pro

A modern, feature-rich **Bulk Email Sender & Gmail Client** built with **FastAPI**, featuring dynamic email personalization, runtime CSV variable mapping, Gmail integration, inbox management, attachments, bulk sending, and a beautiful responsive interface.

---

# ✨ Features

## 📤 Send Emails

- Send emails to single or multiple recipients
- Bulk email mode
- Sequential email sending
- Professional email composition
- HTML email support
- Multiple attachments
- Drag & Drop attachment upload
- Maximum attachment size: **25 MB**

---

## 👤 Email Personalization

Personalize every email using CSV data.

Example:

```text
Hello {{f_name}}

Welcome to {{company_name}}.
```

CSV

| email | f_name | company_name |
|-------|---------|--------------|
| john@gmail.com | John | Google |

Generated Email

```text
Hello John

Welcome to Google.
```

Every recipient automatically receives a personalized email.

---

# 🔄 Dynamic Variable Detection

The application automatically scans the email template and detects every variable.

Example

```text
{{f_name}}
{{company_name}}
{{designation}}
{{website}}
```

No hardcoded variables required.

---

# 🧠 Runtime Variable Mapping

Professional mapping system similar to:

- Mailchimp
- Brevo
- Instantly
- Smartlead

Supports

- Automatic Mapping
- Manual Mapping
- Runtime Mapping
- Live Validation
- Duplicate Detection
- Unmapped Detection

Example

| Template Variable | CSV Column |
|-------------------|------------|
| {{f_name}} | first_name |
| {{company_name}} | company |
| {{designation}} | job_title |

---

# ⚡ Smart Auto Mapping

Automatically matches CSV columns using

- Exact Match
- Case-insensitive Match
- Ignore Spaces
- Ignore Underscores
- Ignore Hyphens

Example

```
Company Name
company_name
COMPANY-NAME
company name
```

Automatically maps them.

---

# ⏳ Random Email Sending Delay

Supports human-like email sending.

Configure

- Minimum Delay
- Maximum Delay

Supports

- Seconds
- Minutes

Example

Minimum

```
10 Seconds
```

Maximum

```
60 Seconds
```

Each email waits a random duration between the selected range before sending the next one.

Example

```
Email 1

↓

18 Seconds

↓

Email 2

↓

42 Seconds

↓

Email 3
```

---

# 📥 Gmail Integration

Secure Gmail authentication using

- Gmail Address
- Google App Password

Supports

- SMTP Sending
- IMAP Reading
- Folder Synchronization

---

# 📬 Real-Time Inbox

View emails directly inside the application.

Supports

- Inbox
- Sent
- Drafts
- Starred
- Important
- Archive
- Spam
- Trash

Features

- Auto Refresh
- Email Counts
- Read / Unread Status
- HTML Rendering
- Attachment Detection
- Email Preview

---

# 📂 CSV Import

Import recipients from

- CSV
- TXT
- PDF
- DOCX

Automatically

- Extracts Emails
- Removes Duplicates
- Ignores Invalid Data
- Populates Bulk Recipient List

---

# 📎 Attachment Support

Supports uploading

### Documents

- PDF
- DOCX
- DOC
- TXT
- CSV
- XLSX
- XLS
- PPT
- PPTX

### Images

- JPG
- PNG
- GIF
- SVG
- BMP
- WEBP

### Videos

- MP4
- AVI
- MOV
- MKV
- WEBM

### Audio

- MP3
- WAV
- AAC
- FLAC
- OGG

### Archives

- ZIP
- RAR
- 7Z
- TAR
- GZ

Maximum upload size:

**25 MB**

---

# 📊 Email History

Automatically logs every sent email.

Stores

- Timestamp
- Sender
- Recipient(s)
- Subject
- Attachments
- Status

Download history anytime.

---

# 🖥 Browser Preview Panel

Live sending simulation.

Displays

- Progress Percentage
- Current Recipient
- Remaining Emails
- Sent Count
- Failed Count
- Current Status
- URL Simulation

---

# 🎨 Modern UI

Features

- Dark Theme
- Glassmorphism
- Animated Background
- Responsive Design
- Smooth Animations
- Three-Column Dashboard
- Professional Cards
- Live Status Indicators

---

# 🔒 Security

- Gmail App Password Authentication
- Secure SMTP
- Secure IMAP
- Email Validation
- Duplicate Email Removal
- Runtime Validation

---

# 🛠 Tech Stack

## Backend

| Technology | Purpose |
|------------|---------|
| FastAPI | REST API Framework |
| SMTP | Email Sending |
| IMAP | Email Retrieval |
| PyPDF2 | PDF Parsing |
| python-docx | DOCX Parsing |
| CSV | Recipient Import |
| JSON | Configuration |

## Frontend

| Technology | Purpose |
|------------|---------|
| HTML5 | Structure |
| CSS3 | Styling |
| JavaScript | Dynamic UI |
| Font Awesome | Icons |

---

# 📂 Project Structure

```
Email-Sender-Pro/
│
├── main.py
├── frontend.html
├── result.html
├── email_history.csv
├── requirements.txt
├── README.md
│
├── uploads/
├── attachments/
└── static/
```

---

# 🚀 Installation

## Clone Repository

```bash
git clone https://github.com/Afaq1-Scraper/Email-sender-web-page.git
cd Email-sender-web-page
```

## Create Virtual Environment

```bash
python -m venv venv
```

### Windows

```bash
venv\Scripts\activate
```

### Linux / macOS

```bash
source venv/bin/activate
```

---

## Install Dependencies

```bash
pip install -r requirements.txt
```

or

```bash
pip install fastapi uvicorn python-multipart PyPDF2 python-docx
```

---

## Run

```bash
uvicorn main:app --reload
```

Open

```
http://127.0.0.1:8000
```

---

# 📖 Workflow

```
Connect Gmail
        │
        ▼
Upload CSV
        │
        ▼
Compose Email
        │
        ▼
Detect Variables
        │
        ▼
Auto / Manual Variable Mapping
        │
        ▼
Configure Random Delay
        │
        ▼
Send Personalized Emails
        │
        ▼
Save Email History
```

---

# ⭐ Highlights

- Modern Gmail-like Interface
- Bulk Email Sender
- Dynamic Variable Detection
- Runtime CSV Mapping
- Smart Auto Mapping
- Personalized Emails
- Random Sending Delay
- Gmail Inbox Viewer
- HTML Email Support
- Multiple Attachments
- Email History
- Responsive Design
- FastAPI Backend
- Production-Ready Architecture

---

# 📜 License

This project is released under the **MIT License**.

Feel free to use, modify, and distribute it in accordance with the license terms.

---

## 👨‍💻 Author

**Afaq Rajput**

GitHub: https://github.com/Afaq1-Scraper