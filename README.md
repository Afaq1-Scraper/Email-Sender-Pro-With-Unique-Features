# Email Sender Pro

A professional, full-featured email client web application built with FastAPI and modern web technologies. Send, receive, and manage emails with a Gmail-like interface.

---

##  Features

###  Send Emails
- Send to **single** or **multiple** recipients
- Attach files (images, PDFs, Word, videos, audio, archives)
- **Drag & drop** file upload
- **25MB** file size limit per file
- Bulk mode toggle

###  Real-time Inbox
- View emails in **real-time**
- Auto-refresh every **15 seconds**
- **Folder navigation**: Inbox, Sent, Drafts, Starred, Important, Archive, Spam, Trash
- **Unread/Read** status indicators
- **Email counts** for each folder
- **Full email detail** view with HTML rendering
- **Attachment indicators** (paperclip icon)

###  Bulk Email Management
- **Import email lists** from CSV, TXT, PDF, DOCX
- **Auto-extract** valid emails (ignores text, code, random data)
- **Remove duplicates** automatically
- Fill Bulk Recipients field automatically

###  Browser Preview Panel
- **Real-time automation** simulation
- **Progress tracking** with percentage
- **Step-by-step** status updates
- **Statistics**: Sent, Failed, Remaining, Current recipient
- **URL simulation** with address bar

###  Export & History
- **Auto-save** sent emails to CSV
- **Download history** with one click
- Tracks: Timestamp, Sender, Recipients, Subject, Attachments, Status

###  UI/UX
- **Dark theme** with vibrant gradient accents
- **Glass-morphism** card design
- **Animated particle** background
- **Fully responsive** for all screen sizes
- **Three-column** professional layout
- Smooth animations and transitions

---

##  Tech Stack

### Backend
| Technology | Purpose |
|------------|---------|
| **FastAPI** | Web framework for REST APIs |
| **SMTP** | Send emails via Gmail |
| **IMAP** | Fetch emails in real-time |
| **PyPDF2** | Read and parse PDF files |
| **python-docx** | Read and parse DOCX files |

### Frontend
| Technology | Purpose |
|------------|---------|
| **HTML** | Page structure |
| **CSS** | Styling & animations |
| **JavaScript** | Interactivity & API calls |
| **Font Awesome** | Icons |

---

##  Quick Start

### Prerequisites
- Python 3.8 or higher
- Gmail account with App Password enabled

### Installation

```bash
# 1. Clone the repository
git clone https://github.com/Afaq1-Scraper/Email-sender-web-page.git
cd Email-sender-web-page

# 2. Install dependencies
pip install fastapi uvicorn python-multipart PyPDF2 python-docx

# 3. Run the application
uvicorn main:app --reload