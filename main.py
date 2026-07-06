from fastapi import FastAPI, Request, Form, File, UploadFile
from fastapi.responses import HTMLResponse, FileResponse, JSONResponse
from fastapi.middleware.cors import CORSMiddleware
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from email.mime.base import MIMEBase
from email import encoders
import os
import csv
import re
from datetime import datetime
from typing import List, Optional
import io
import PyPDF2
from docx import Document
import imaplib
import email
from email.header import decode_header
import json
import time
import base64
from email.utils import parsedate_to_datetime

app = FastAPI()

# CORS middleware
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# Allowed file extensions
ALLOWED_EXTENSIONS = {
    '.jpg', '.jpeg', '.png', '.gif', '.webp', '.bmp', '.svg', '.ico',
    '.pdf', '.docx', '.doc', '.txt', '.xlsx', '.xls', '.pptx', '.ppt',
    '.odt', '.ods', '.odp', '.rtf', '.csv',
    '.mp4', '.mov', '.avi', '.mkv', '.wmv', '.flv', '.webm', '.m4v',
    '.mp3', '.wav', '.aac', '.flac', '.ogg', '.wma',
    '.zip', '.rar', '.7z', '.tar', '.gz',
    '.json', '.xml', '.yaml', '.yml', '.md', '.html', '.css', '.js'
}

MAX_FILE_SIZE = 25 * 1024 * 1024

# Store IMAP connections with caching
imap_connections = {}
email_cache = {}
cache_timestamps = {}
CACHE_DURATION = 30  # seconds

def decode_email_header(header):
    """Decode email header to readable text"""
    if header is None:
        return "No Subject"
    decoded_parts = []
    for part, encoding in decode_header(header):
        if isinstance(part, bytes):
            try:
                decoded_parts.append(part.decode(encoding or 'utf-8', errors='ignore'))
            except:
                decoded_parts.append(part.decode('utf-8', errors='ignore'))
        else:
            decoded_parts.append(str(part))
    return ''.join(decoded_parts)

def parse_email_body(msg):
    """Parse email body and return HTML content for display"""
    html_body = ""
    text_body = ""
    attachments = []
    
    if msg.is_multipart():
        for part in msg.walk():
            content_type = part.get_content_type()
            content_disposition = str(part.get("Content-Disposition"))
            
            if "attachment" in content_disposition:
                filename = part.get_filename()
                if filename:
                    filename = decode_email_header(filename)
                    attachments.append(filename)
                continue
            
            if content_type == "text/html":
                try:
                    payload = part.get_payload(decode=True)
                    html_body = payload.decode('utf-8', errors='ignore')
                except:
                    pass
            elif content_type == "text/plain" and not html_body:
                try:
                    payload = part.get_payload(decode=True)
                    text_body = payload.decode('utf-8', errors='ignore')
                except:
                    pass
    else:
        content_type = msg.get_content_type()
        if content_type == "text/html":
            try:
                payload = msg.get_payload(decode=True)
                html_body = payload.decode('utf-8', errors='ignore')
            except:
                pass
        else:
            try:
                payload = msg.get_payload(decode=True)
                text_body = payload.decode('utf-8', errors='ignore')
            except:
                pass
    
    if html_body:
        return html_body, attachments
    elif text_body:
        text_body = text_body.replace('\n', '<br>')
        return f"<div style='font-family: Arial, sans-serif;'>{text_body}</div>", attachments
    else:
        return "<p>No content available</p>", attachments

def get_email_preview(msg):
    """Get a plain text preview of the email"""
    html_body, attachments = parse_email_body(msg)
    if html_body:
        text = re.sub(r'<[^>]+>', ' ', html_body)
        text = ' '.join(text.split())
        return text[:200] + "..." if len(text) > 200 else text
    return "No preview available"

def connect_imap(email_address, app_password):
    """Connect to Gmail IMAP server"""
    try:
        imap = imaplib.IMAP4_SSL("imap.gmail.com")
        imap.login(email_address, app_password)
        return imap
    except Exception as e:
        print(f"IMAP connection error: {e}")
        return None

def select_folder(imap, folder_name):
    """
    Select a folder with proper quoting for special characters
    This handles Gmail folder names like [Gmail]/Sent Mail
    """
    # Try different quoting formats
    formats_to_try = [
        f'"{folder_name}"',  # Double quotes inside string
        folder_name,          # Raw name
        folder_name.replace('[', '\\[').replace(']', '\\]'),  # Escape brackets
    ]
    
    for fmt in formats_to_try:
        try:
            result = imap.select(fmt)
            if result[0] == 'OK':
                return fmt
        except Exception as e:
            print(f"Failed with format '{fmt}': {e}")
            continue
    
    return None

def get_all_folders_with_names(imap):
    """Get all folders with their proper names"""
    try:
        status, folder_list = imap.list()
        if status != 'OK':
            return {}
        
        folders = {}
        for folder_info in folder_list:
            folder_str = folder_info.decode('utf-8')
            print(f"Folder: {folder_str}")
            
            # Parse the folder name
            import re
            # Find the folder name in quotes at the end
            match = re.search(r'"([^"]+)"\s*$', folder_str)
            if match:
                folder_name = match.group(1)
                # Check flags
                has_sent = '\\Sent' in folder_str
                has_important = '\\Important' in folder_str
                has_drafts = '\\Drafts' in folder_str
                has_starred = '\\Flagged' in folder_str
                has_trash = '\\Trash' in folder_str
                has_spam = '\\Junk' in folder_str
                has_all = '\\All' in folder_str
                
                # Map flags to folder types
                if has_sent:
                    folders['Sent'] = folder_name
                elif has_drafts:
                    folders['Drafts'] = folder_name
                elif has_starred:
                    folders['Starred'] = folder_name
                elif has_important:
                    folders['Important'] = folder_name
                elif has_trash:
                    folders['Trash'] = folder_name
                elif has_spam:
                    folders['Spam'] = folder_name
                elif has_all and not has_sent:
                    folders['Archive'] = folder_name
        
        # If Sent not found by flag, try to find it by name
        if 'Sent' not in folders:
            for folder_name in folders.values():
                if 'sent' in folder_name.lower() and 'important' not in folder_name.lower():
                    folders['Sent'] = folder_name
                    break
        
        print(f"Folder mapping: {folders}")
        return folders
    except Exception as e:
        print(f"Error getting folders: {e}")
        return {}

def get_folder_counts(imap, folder_mapping):
    """Get email counts for all folders"""
    folders = {}
    
    # Get the folder names from the mapping
    sent_folder = folder_mapping.get('Sent', 'Sent Mail')
    drafts_folder = folder_mapping.get('Drafts', 'Drafts')
    starred_folder = folder_mapping.get('Starred', 'Starred')
    important_folder = folder_mapping.get('Important', 'Important')
    archive_folder = folder_mapping.get('Archive', 'All Mail')
    spam_folder = folder_mapping.get('Spam', 'Spam')
    trash_folder = folder_mapping.get('Trash', 'Trash')
    
    print(f"Sent folder from mapping: {sent_folder}")
    
    folder_names = {
        'INBOX': 'INBOX',
        'Sent': sent_folder,
        'Drafts': drafts_folder,
        'Starred': starred_folder,
        'Important': important_folder,
        'Archive': archive_folder,
        'Spam': spam_folder,
        'Trash': trash_folder
    }
    
    for display_name, folder_path in folder_names.items():
        try:
            if folder_path:
                # Use the select_folder function
                selected = select_folder(imap, folder_path)
                if selected:
                    status, messages = imap.search(None, "ALL")
                    if status == 'OK':
                        email_ids = messages[0].split()
                        folders[display_name] = len(email_ids)
                    else:
                        folders[display_name] = 0
                else:
                    folders[display_name] = 0
        except Exception as e:
            print(f"Error counting {display_name}: {e}")
            folders[display_name] = 0
    
    return folders

def fetch_emails_from_folder(imap, folder_path, limit=100):
    """Fetch emails from a specific folder path"""
    try:
        # Use the select_folder function
        selected = select_folder(imap, folder_path)
        if not selected:
            print(f"Failed to select folder: {folder_path}")
            return []
        
        # Search for all emails
        status, messages = imap.search(None, "ALL")
        
        if status != 'OK':
            return []
        
        email_ids = messages[0].split()
        if not email_ids:
            return []
        
        # Get emails
        if limit > 0 and len(email_ids) > limit:
            email_ids = email_ids[-limit:]
        email_ids.reverse()
        
        emails = []
        
        for email_id in email_ids:
            try:
                status, msg_data = imap.fetch(email_id, '(RFC822)')
                if status != 'OK':
                    continue
                
                for response_part in msg_data:
                    if isinstance(response_part, tuple):
                        msg = email.message_from_bytes(response_part[1])
                        
                        subject = decode_email_header(msg.get("Subject"))
                        from_ = decode_email_header(msg.get("From"))
                        to_ = decode_email_header(msg.get("To"))
                        date = msg.get("Date", "")
                        
                        # Parse date
                        try:
                            date_obj = parsedate_to_datetime(date)
                            date_formatted = date_obj.strftime("%b %d, %Y %I:%M %p")
                        except:
                            date_formatted = date
                        
                        # Check if read/unread
                        status, flags = imap.fetch(email_id, '(FLAGS)')
                        is_read = False
                        if status == 'OK':
                            flags_str = flags[0].decode('utf-8') if flags else ''
                            is_read = '\\Seen' in flags_str
                        
                        # Get email body as HTML
                        html_body, attachments = parse_email_body(msg)
                        preview = get_email_preview(msg)
                        
                        emails.append({
                            "id": email_id.decode('utf-8'),
                            "from": from_,
                            "to": to_,
                            "subject": subject,
                            "date": date,
                            "date_formatted": date_formatted,
                            "body": html_body,
                            "preview": preview,
                            "is_read": is_read,
                            "has_attachments": len(attachments) > 0,
                            "attachments": attachments,
                            "folder": folder_path
                        })
                        
                        if len(emails) >= limit:
                            break
            except Exception as e:
                print(f"Error fetching email {email_id}: {e}")
                continue
        
        return emails
    except Exception as e:
        print(f"Error fetching emails from {folder_path}: {e}")
        return []

def save_to_csv(sender, recipients, subject, attachments, status):
    """Save email details to CSV file"""
    csv_file = "email_history.csv"
    file_exists = os.path.isfile(csv_file)
    
    row = [
        datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        sender,
        ", ".join(recipients) if isinstance(recipients, list) else recipients,
        subject,
        ", ".join(attachments) if attachments else "None",
        status
    ]
    
    with open(csv_file, mode='a', newline='', encoding='utf-8') as file:
        writer = csv.writer(file)
        
        if not file_exists:
            writer.writerow([
                "Timestamp", 
                "Sender Email", 
                "Recipients", 
                "Subject", 
                "Attachments", 
                "Status"
            ])
        
        writer.writerow(row)

def extract_emails_from_text(text):
    """Extract valid email addresses from text using regex"""
    if not text or not text.strip():
        return []
    
    email_pattern = r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}'
    emails = re.findall(email_pattern, text)
    
    valid_emails = []
    seen = set()
    
    for email in emails:
        email = email.strip().lower()
        if (email and 
            email not in seen and 
            len(email) < 255 and
            '@' in email and
            '.' in email.split('@')[1] if '@' in email else False):
            valid_emails.append(email)
            seen.add(email)
    
    return valid_emails

def read_file_content(file_content, filename):
    """Read content from uploaded file based on extension"""
    ext = os.path.splitext(filename)[1].lower()
    
    try:
        if ext == '.txt':
            return file_content.decode('utf-8', errors='ignore')
        
        elif ext == '.csv':
            content = file_content.decode('utf-8', errors='ignore')
            try:
                csv_reader = csv.reader(io.StringIO(content))
                all_text = []
                for row in csv_reader:
                    all_text.extend([cell for cell in row if cell.strip()])
                return ' '.join(all_text)
            except:
                return content
        
        elif ext == '.pdf':
            try:
                pdf_reader = PyPDF2.PdfReader(io.BytesIO(file_content))
                text = ''
                for page in pdf_reader.pages:
                    text += page.extract_text() + ' '
                return text
            except Exception as e:
                print(f"PDF read error: {e}")
                return ''
        
        elif ext == '.docx':
            try:
                doc = Document(io.BytesIO(file_content))
                text = ''
                for para in doc.paragraphs:
                    text += para.text + ' '
                return text
            except Exception as e:
                print(f"DOCX read error: {e}")
                return ''
        
        else:
            return ''
    
    except Exception as e:
        print(f"File read error: {e}")
        return ''

@app.get("/", response_class=HTMLResponse)
async def get_home():
    with open("frontend.html", "r", encoding="utf-8") as file:
        return HTMLResponse(content=file.read())

@app.post("/connect-email")
async def connect_email(
    email_address: str = Form(...),
    app_password: str = Form(...)
):
    """Connect to email account with proper folder mapping"""
    try:
        imap = connect_imap(email_address, app_password)
        if imap:
            session_id = datetime.now().strftime("%Y%m%d%H%M%S%f")
            
            # Get folder mapping
            folder_mapping = get_all_folders_with_names(imap)
            
            imap_connections[session_id] = {
                "imap": imap,
                "email": email_address,
                "password": app_password,
                "folder_mapping": folder_mapping,
                "connected_at": datetime.now().isoformat()
            }
            
            # Clear old cache
            email_cache.clear()
            cache_timestamps.clear()
            
            # Get folder counts
            counts = get_folder_counts(imap, folder_mapping)
            print(f"Folder counts: {counts}")
            
            # Get initial emails from inbox
            inbox_emails = fetch_emails_from_folder(imap, "INBOX", 50)
            
            # Cache the emails
            cache_key = f"{session_id}_INBOX"
            email_cache[cache_key] = inbox_emails
            cache_timestamps[cache_key] = time.time()
            
            return {
                "success": True,
                "message": "Connected successfully",
                "session_id": session_id,
                "counts": counts,
                "emails": inbox_emails,
                "folder_mapping": folder_mapping
            }
        else:
            return {
                "success": False,
                "message": "Failed to connect. Please check your credentials."
            }
    except Exception as e:
        print(f"Connection error: {e}")
        return {
            "success": False,
            "message": f"Connection error: {str(e)}"
        }

@app.post("/fetch-emails")
async def fetch_emails_endpoint(
    session_id: str = Form(...),
    folder: str = Form("INBOX"),
    limit: int = Form(100),
    force_refresh: bool = Form(False)
):
    """Fetch emails with proper folder mapping"""
    try:
        if session_id not in imap_connections:
            return {
                "success": False,
                "message": "Session expired or not connected",
                "emails": [],
                "counts": {}
            }
        
        conn = imap_connections[session_id]
        imap = conn["imap"]
        folder_mapping = conn.get("folder_mapping", {})
        
        # Get the actual folder path
        if folder == "INBOX":
            folder_path = "INBOX"
        else:
            folder_path = folder_mapping.get(folder, folder)
        
        print(f"Fetching folder: {folder} -> path: {folder_path}")
        
        # Check if connection is still alive
        try:
            imap.noop()
        except:
            imap = connect_imap(conn["email"], conn["password"])
            if imap:
                conn["imap"] = imap
            else:
                return {
                    "success": False,
                    "message": "Connection lost. Please reconnect.",
                    "emails": [],
                    "counts": {}
                }
        
        # Check cache
        cache_key = f"{session_id}_{folder}"
        
        if not force_refresh and cache_key in email_cache and cache_key in cache_timestamps:
            elapsed = time.time() - cache_timestamps[cache_key]
            if elapsed < CACHE_DURATION:
                emails = email_cache[cache_key]
                counts = get_folder_counts(imap, folder_mapping)
                return {
                    "success": True,
                    "emails": emails,
                    "count": len(emails),
                    "counts": counts,
                    "folder": folder,
                    "folder_path": folder_path,
                    "from_cache": True
                }
        
        # Fetch fresh emails
        if folder == "Sent":
            emails = fetch_emails_from_folder(imap, folder_path, 500)
        else:
            emails = fetch_emails_from_folder(imap, folder_path, limit)
        
        counts = get_folder_counts(imap, folder_mapping)
        
        print(f"Fetched {len(emails)} emails from {folder}")
        
        # Update cache
        email_cache[cache_key] = emails
        cache_timestamps[cache_key] = time.time()
        
        return {
            "success": True,
            "emails": emails,
            "count": len(emails),
            "counts": counts,
            "folder": folder,
            "folder_path": folder_path,
            "from_cache": False
        }
    except Exception as e:
        print(f"Error in fetch-emails: {e}")
        return {
            "success": False,
            "message": f"Error fetching emails: {str(e)}",
            "emails": [],
            "counts": {}
        }

@app.post("/get-email-detail")
async def get_email_detail(
    session_id: str = Form(...),
    email_id: str = Form(...),
    folder: str = Form("INBOX")
):
    """Get full email details including body"""
    try:
        if session_id not in imap_connections:
            return {
                "success": False,
                "message": "Session expired or not connected"
            }
        
        conn = imap_connections[session_id]
        imap = conn["imap"]
        folder_mapping = conn.get("folder_mapping", {})
        
        # Get folder path
        if folder == "INBOX":
            folder_path = "INBOX"
        else:
            folder_path = folder_mapping.get(folder, folder)
        
        # Check connection
        try:
            imap.noop()
        except:
            imap = connect_imap(conn["email"], conn["password"])
            if imap:
                conn["imap"] = imap
            else:
                return {
                    "success": False,
                    "message": "Connection lost. Please reconnect."
                }
        
        # Select the folder
        selected = select_folder(imap, folder_path)
        if not selected:
            return {
                "success": False,
                "message": f"Failed to select folder"
            }
        
        # Fetch the specific email
        status, msg_data = imap.fetch(email_id.encode(), '(RFC822)')
        if status != 'OK':
            return {
                "success": False,
                "message": "Failed to fetch email"
            }
        
        for response_part in msg_data:
            if isinstance(response_part, tuple):
                msg = email.message_from_bytes(response_part[1])
                
                subject = decode_email_header(msg.get("Subject"))
                from_ = decode_email_header(msg.get("From"))
                to_ = decode_email_header(msg.get("To"))
                date = msg.get("Date", "")
                
                try:
                    date_obj = parsedate_to_datetime(date)
                    date_formatted = date_obj.strftime("%b %d, %Y %I:%M %p")
                except:
                    date_formatted = date
                
                html_body, attachments = parse_email_body(msg)
                
                return {
                    "success": True,
                    "email": {
                        "id": email_id,
                        "from": from_,
                        "to": to_,
                        "subject": subject,
                        "date": date,
                        "date_formatted": date_formatted,
                        "body": html_body,
                        "attachments": attachments,
                        "has_attachments": len(attachments) > 0
                    }
                }
        
        return {
            "success": False,
            "message": "Email not found"
        }
    except Exception as e:
        print(f"Error in get-email-detail: {e}")
        return {
            "success": False,
            "message": f"Error fetching email: {str(e)}"
        }

@app.post("/send-email", response_class=HTMLResponse)
async def send_email(
    senderEmail: str = Form(...),
    appPassword: str = Form(...),
    recipientEmails: str = Form(...),
    subject: str = Form(...),
    message: str = Form(...),
    bulkMode: bool = Form(False),
    bulkEmailList: str = Form(""),
    attachments: Optional[List[UploadFile]] = File(None)
):
    try:
        if bulkMode and bulkEmailList:
            recipients = [email.strip() for email in bulkEmailList.split(',') if email.strip()]
        else:
            recipients = [email.strip() for email in recipientEmails.split(',') if email.strip()]
        
        if not recipients:
            return HTMLResponse(content="""
            <html>
            <head><title>Error</title></head>
            <body style="font-family: Arial; text-align: center; padding: 50px; background: #302b63;">
                <div style="background: white; padding: 40px; border-radius: 20px; max-width: 500px; margin: auto;">
                    <h1 style="color: #fc8181;">Error</h1>
                    <p>No valid recipients provided</p>
                    <a href="/" style="display: inline-block; padding: 12px 30px; background: #667eea; color: white; text-decoration: none; border-radius: 10px;">Go Back</a>
                </div>
            </body>
            </html>
            """)
        
        msg = MIMEMultipart()
        msg['From'] = senderEmail
        msg['To'] = ", ".join(recipients)
        msg['Subject'] = subject
        msg.attach(MIMEText(message, 'plain'))
        
        attachment_names = []
        if attachments:
            for file in attachments:
                if file.filename and file.filename.strip():
                    content = await file.read()
                    if len(content) > MAX_FILE_SIZE:
                        return HTMLResponse(content=f"""
                        <!DOCTYPE html>
                        <html>
                        <head><title>File Too Large</title></head>
                        <body style="font-family: Arial; text-align: center; padding: 50px; background: #302b63;">
                            <div style="background: white; padding: 40px; border-radius: 20px; max-width: 500px; margin: auto;">
                                <h1 style="color: #fc8181;">File Too Large</h1>
                                <p>File "<strong>{file.filename}</strong>" exceeds the 25MB limit.</p>
                                <a href="/" style="display: inline-block; padding: 12px 30px; background: #667eea; color: white; text-decoration: none; border-radius: 10px;">Go Back</a>
                            </div>
                        </body>
                        </html>
                        """)
                    
                    ext = os.path.splitext(file.filename)[1].lower()
                    if ext and ext not in ALLOWED_EXTENSIONS:
                        return HTMLResponse(content=f"""
                        <!DOCTYPE html>
                        <html>
                        <head><title>Unsupported File Type</title></head>
                        <body style="font-family: Arial; text-align: center; padding: 50px; background: #302b63;">
                            <div style="background: white; padding: 40px; border-radius: 20px; max-width: 500px; margin: auto;">
                                <h1 style="color: #fc8181;">Unsupported File Type</h1>
                                <p>File "<strong>{file.filename}</strong>" has an unsupported extension.</p>
                                <p style="font-size: 14px; color: #666;">Allowed: {', '.join(sorted(ALLOWED_EXTENSIONS))}</p>
                                <a href="/" style="display: inline-block; padding: 12px 30px; background: #667eea; color: white; text-decoration: none; border-radius: 10px;">Go Back</a>
                            </div>
                        </body>
                        </html>
                        """)
                    
                    part = MIMEBase('application', 'octet-stream')
                    part.set_payload(content)
                    encoders.encode_base64(part)
                    part.add_header('Content-Disposition', f'attachment; filename="{file.filename}"')
                    msg.attach(part)
                    attachment_names.append(file.filename)
        
        with smtplib.SMTP("smtp.gmail.com", 587) as server:
            server.starttls()
            server.login(senderEmail, appPassword)
            server.send_message(msg)
        
        save_to_csv(senderEmail, recipients, subject, attachment_names, "Success")
        
        recipients_str = ", ".join(recipients)
        attachments_info = f"<div class='detail-row'><strong>Attachments:</strong> {', '.join(attachment_names) if attachment_names else 'None'}</div>"
        
        return HTMLResponse(content=f"""
        <!DOCTYPE html>
        <html>
        <head>
            <title>Email Sent</title>
            <style>
                body {{ font-family: Arial; display: flex; justify-content: center; align-items: center; height: 100vh; background: #302b63; margin: 0; }}
                .container {{ background: white; padding: 40px; border-radius: 20px; text-align: center; max-width: 500px; box-shadow: 0 10px 40px rgba(0,0,0,0.3); }}
                .success {{ color: #48bb78; }}
                .btn {{ display: inline-block; padding: 12px 30px; background: #667eea; color: white; text-decoration: none; border-radius: 10px; margin-top: 15px; }}
                .btn:hover {{ background: #5a67d8; }}
                .details {{ background: #f7fafc; padding: 15px; border-radius: 10px; margin: 15px 0; text-align: left; }}
                .detail-row {{ padding: 5px 0; border-bottom: 1px solid #e2e8f0; }}
                .detail-row:last-child {{ border-bottom: none; }}
            </style>
        </head>
        <body>
            <div class="container">
                <h1 class="success">Email Sent Successfully</h1>
                <p>Email sent to {len(recipients)} recipient(s)</p>
                <div class="details">
                    <div class="detail-row"><strong>From:</strong> {senderEmail}</div>
                    <div class="detail-row"><strong>Subject:</strong> {subject}</div>
                    <div class="detail-row"><strong>To:</strong> {recipients_str}</div>
                    {attachments_info}
                </div>
                <a href="/" class="btn">Send Another Email</a>
            </div>
        </body>
        </html>
        """)
        
    except Exception as e:
        try:
            recipients = [email.strip() for email in recipientEmails.split(',') if email.strip()] if not (bulkMode and bulkEmailList) else [email.strip() for email in bulkEmailList.split(',') if email.strip()]
            save_to_csv(senderEmail, recipients, subject, [], "Failed - " + str(e))
        except:
            pass
            
        return HTMLResponse(content=f"""
        <!DOCTYPE html>
        <html>
        <head>
            <title>Email Failed</title>
            <style>
                body {{ font-family: Arial; display: flex; justify-content: center; align-items: center; height: 100vh; background: #302b63; margin: 0; }}
                .container {{ background: white; padding: 40px; border-radius: 20px; text-align: center; max-width: 500px; box-shadow: 0 10px 40px rgba(0,0,0,0.3); }}
                .error {{ color: #fc8181; }}
                .btn {{ display: inline-block; padding: 12px 30px; background: #667eea; color: white; text-decoration: none; border-radius: 10px; margin-top: 15px; }}
                .btn:hover {{ background: #5a67d8; }}
            </style>
        </head>
        <body>
            <div class="container">
                <h1 class="error">Email Failed</h1>
                <p>Error: {str(e)}</p>
                <a href="/" class="btn">Try Again</a>
            </div>
        </body>
        </html>
        """)

@app.post("/extract-emails")
async def extract_emails_from_file(
    file: UploadFile = File(...)
):
    """Extract email addresses from uploaded file"""
    try:
        content = await file.read()
        if not content or len(content) == 0:
            return {
                "success": False,
                "message": "Uploaded file is empty. Please select a file containing email addresses.",
                "emails": []
            }
        
        filename = file.filename or "unknown"
        ext = os.path.splitext(filename)[1].lower()
        
        supported_extensions = ['.csv', '.txt', '.pdf', '.docx']
        if ext not in supported_extensions:
            return {
                "success": False,
                "message": f"Unable to process the uploaded file. Please upload a valid supported file. Supported: CSV, TXT, PDF, DOCX",
                "emails": []
            }
        
        text_content = read_file_content(content, filename)
        
        if not text_content or not text_content.strip():
            return {
                "success": False,
                "message": "Uploaded file is empty. Please select a file containing email addresses.",
                "emails": []
            }
        
        emails = extract_emails_from_text(text_content)
        
        if not emails:
            return {
                "success": False,
                "message": "No valid email addresses were found in the uploaded file.",
                "emails": []
            }
        
        return {
            "success": True,
            "message": f"File uploaded successfully. {len(emails)} email addresses extracted.",
            "emails": emails,
            "count": len(emails)
        }
        
    except Exception as e:
        return {
            "success": False,
            "message": f"Unable to process the uploaded file. Please upload a valid supported file.",
            "emails": []
        }

@app.get("/download-csv")
async def download_csv():
    """Download the email history CSV file"""
    csv_file = "email_history.csv"
    
    if not os.path.exists(csv_file):
        return HTMLResponse(content="""
        <!DOCTYPE html>
        <html>
        <head><title>No History</title></head>
        <body style="font-family: Arial; text-align: center; padding: 50px; background: #302b63;">
            <div style="background: white; padding: 40px; border-radius: 20px; max-width: 500px; margin: auto;">
                <h1 style="color: #fc8181;">No Email History Found</h1>
                <p>Send some emails first to generate history.</p>
                <a href="/" style="display: inline-block; padding: 12px 30px; background: #667eea; color: white; text-decoration: none; border-radius: 10px;">Go Back</a>
            </div>
        </body>
        </html>
        """)
    
    return FileResponse(
        csv_file,
        media_type="text/csv",
        filename=f"email_history_{datetime.now().strftime('%Y%m%d')}.csv"
    )