from fastapi import FastAPI, Request, Form, File, UploadFile
from fastapi.responses import HTMLResponse, FileResponse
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
    
    # Regex pattern for email validation
    email_pattern = r'[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}'
    emails = re.findall(email_pattern, text)
    
    # Clean and validate emails
    valid_emails = []
    seen = set()
    
    for email in emails:
        email = email.strip().lower()
        # Basic validation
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
            # Try different encodings for CSV
            content = file_content.decode('utf-8', errors='ignore')
            # Also try to read as CSV and extract from all cells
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
        # Check if file is empty
        content = await file.read()
        if not content or len(content) == 0:
            return {
                "success": False,
                "message": "Uploaded file is empty. Please select a file containing email addresses.",
                "emails": []
            }
        
        filename = file.filename or "unknown"
        ext = os.path.splitext(filename)[1].lower()
        
        # Check if file extension is supported for extraction
        supported_extensions = ['.csv', '.txt', '.pdf', '.docx']
        if ext not in supported_extensions:
            return {
                "success": False,
                "message": f"Unable to process the uploaded file. Please upload a valid supported file. Supported: CSV, TXT, PDF, DOCX",
                "emails": []
            }
        
        # Read file content
        text_content = read_file_content(content, filename)
        
        if not text_content or not text_content.strip():
            return {
                "success": False,
                "message": "Uploaded file is empty. Please select a file containing email addresses.",
                "emails": []
            }
        
        # Extract emails
        emails = extract_emails_from_text(text_content)
        
        if not emails:
            return {
                "success": False,
                "message": "No valid email addresses were found in the uploaded file.",
                "emails": []
            }
        
        # Return success with extracted emails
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