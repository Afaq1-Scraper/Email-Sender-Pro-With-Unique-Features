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
from typing import List, Optional, Dict, Any, Tuple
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
import pandas as pd
import openpyxl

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

# =============================================================================
# INTELLIGENT COLUMN ANALYZER
# =============================================================================

# Comprehensive alias dictionaries for all field types
ALIASES = {
    'email': {
        'email', 'e-mail', 'emailaddress', 'email_address', 'emailid', 'email_id',
        'mail', 'gmail', 'gmailaddress', 'primaryemail', 'secondaryemail',
        'workemail', 'personalemail', 'contactemail', 'officeemail', 'businessemail',
        'senderemail', 'recipientemail', 'to', 'from', 'replyto', 'loginemail',
        'useremail', 'registeredemail', 'customeremail', 'clientemail',
        'employeeemail', 'owneremail', 'mailaddress', 'mail_address',
        'email1', 'email2', 'email_primary', 'email_secondary', 'email_work',
        'email_personal', 'email_business', 'email_contact', 'email_customer',
        'email_client', 'email_employee', 'email_owner', 'email_sender',
        'email_recipient', 'email_account', 'accountemail', 'account_email'
    },
    'first_name': {
        'firstname', 'first_name', 'fname', 'givenname', 'given_name',
        'forename', 'namefirst', 'first', 'personfirstname', 'customerfirstname',
        'clientfirstname', 'employeefirstname', 'contactfirstname', 'first_name_1',
        'firstname1', 'f_name', 'given', 'given_name1', 'first_nm', 'f_nm',
        'emp_firstname', 'client_first', 'customer_first', 'user_firstname',
        'user_first', 'first_n', 'f_n', 'first_name_customer', 'first_name_client',
        'first_name_employee', 'first_name_contact', 'first_name_user',
        'firstname_user', 'firstname_client', 'firstname_customer'
    },
    'last_name': {
        'lastname', 'last_name', 'lname', 'surname', 'familyname', 'family_name',
        'secondname', 'last', 'personlastname', 'clientlastname', 'employeelastname',
        'contactlastname', 'last_name_1', 'lastname1', 'l_name', 'surname1',
        'family', 'family_nm', 'last_nm', 'l_nm', 'emp_lastname', 'client_last',
        'customer_last', 'user_lastname', 'user_last', 'last_n', 'l_n',
        'last_name_customer', 'last_name_client', 'last_name_employee',
        'last_name_contact', 'last_name_user', 'lastname_user', 'lastname_client',
        'lastname_customer'
    },
    'full_name': {
        'fullname', 'full_name', 'clientname', 'customername', 'personname',
        'contactname', 'displayname', 'name', 'username', 'recipientname',
        'ownername', 'full', 'full_nm', 'fullname1', 'name_full', 'complete_name',
        'full_name1', 'person_name', 'client_name', 'customer_name', 'user_name',
        'full_name_customer', 'full_name_client', 'full_name_contact',
        'full_name_user', 'fullname_customer', 'fullname_client',
        'full_name_employee', 'fullname_employee'
    },
    'company': {
        'company', 'companyname', 'organization', 'organisation', 'business',
        'businessname', 'firm', 'lawfirm', 'office', 'employer', 'agency',
        'vendor', 'supplier', 'startup', 'enterprise', 'corporation', 'corp',
        'clientcompany', 'company_name', 'firmname', 'lawfirmname', 'org',
        'org_name', 'business_name', 'company_nm', 'firm_nm', 'organization_name',
        'organisation_name', 'company_name1', 'client_company', 'customer_company',
        'user_company', 'company_user', 'company_client', 'company_customer',
        'company_employee', 'employee_company'
    },
    'subject': {
        'subject', 'emailsubject', 'mailtitle', 'title', 'headline', 'topic',
        'email_title', 'mail_subject', 'subject_line', 'subjectline', 'subj',
        'email_subject', 'msg_subject', 'message_subject', 'topic_name',
        'title_name', 'subject_name', 'email_title_name', 'mail_title',
        'email_topic', 'mail_topic'
    },
    'body': {
        'body', 'message', 'content', 'emailbody', 'mailbody', 'description',
        'details', 'text', 'html', 'mail_content', 'email_content',
        'message_body', 'msg_body', 'body_text', 'body_html', 'content_text',
        'email_message', 'mail_message', 'message_text', 'email_content_text',
        'mail_content_text', 'body_content', 'message_content'
    },
    'phone': {
        'phone', 'mobile', 'telephone', 'contact', 'contactnumber', 'contact_no',
        'cell', 'phonenumber', 'officephone', 'workphone', 'homephone', 'phone_no',
        'phone_number', 'mobile_no', 'mobile_number', 'telephone_no', 'tel',
        'phone_nm', 'contact_phone', 'business_phone', 'personal_phone',
        'home_phone', 'work_phone', 'office_phone', 'cell_phone', 'mobile_phone',
        'phone_work', 'phone_home', 'phone_mobile', 'phone_office'
    },
    'website': {
        'website', 'web', 'domain', 'companywebsite', 'homepage', 'url', 'site',
        'webaddress', 'portal', 'web_site', 'website_url', 'domain_name',
        'company_web', 'business_website', 'company_url', 'website_address',
        'web_address', 'home_page', 'company_site', 'business_site',
        'web_domain', 'site_url', 'url_website'
    },
    'client_name': {
        'client', 'clientname', 'customer', 'customername', 'fullname', 'name',
        'recipient', 'recipientname', 'client_name', 'customer_name',
        'recipient_name', 'client_fullname', 'customer_fullname',
        'recipient_fullname', 'person_name', 'contact_name', 'user_name',
        'client_full_name', 'customer_full_name', 'recipient_full_name'
    },
    'matter_name': {
        'matter', 'case', 'casename', 'mattername', 'legalmatter', 'issue',
        'subjectmatter', 'project', 'case_title', 'matter_title', 'case_name',
        'matter_name', 'legal_matter', 'case_number', 'matter_number',
        'project_name', 'case_description', 'matter_description'
    },
    'document_name': {
        'document', 'documentname', 'attachment', 'attachmentname', 'file',
        'filename', 'contract', 'agreement', 'document_title', 'doc_name',
        'document_name', 'file_name', 'attachment_name', 'contract_name',
        'agreement_name', 'document_description', 'file_description'
    },
    'due_date': {
        'duedate', 'deadline', 'expiry', 'expiration', 'targetdate',
        'submissiondate', 'lastdate', 'due_date', 'deadline_date',
        'expiry_date', 'expiration_date', 'target_date', 'submission_date',
        'last_date', 'completion_date', 'end_date', 'final_date'
    },
    'meeting_date': {
        'meetingdate', 'appointmentdate', 'scheduleddate', 'visitdate',
        'meeting_date', 'appointment_date', 'scheduled_date', 'visit_date',
        'meeting_day', 'appointment_day', 'schedule_date', 'meeting_schedule'
    },
    'meeting_time': {
        'meetingtime', 'appointmenttime', 'time', 'scheduledtime', 'meeting_time',
        'appointment_time', 'scheduled_time', 'meeting_hour', 'appointment_hour',
        'time_slot', 'meeting_slot'
    },
    'office_address': {
        'office', 'officeaddress', 'address', 'companyaddress', 'businessaddress',
        'firmaddress', 'location', 'branch', 'office_address', 'company_address',
        'business_address', 'firm_address', 'office_location', 'branch_address',
        'street_address', 'mailing_address', 'physical_address'
    },
    'law_firm': {
        'lawfirm', 'lawfirmname', 'firm', 'legaloffice', 'legalfirm',
        'law_firm', 'law_firm_name', 'firm_name', 'legal_office',
        'legal_firm', 'law_office', 'attorney_office'
    },
    'attorney': {
        'attorney', 'lawyer', 'lawyername', 'attorneyname', 'advocate',
        'solicitor', 'legaladvisor', 'attorney_name', 'lawyer_name',
        'attorney_fullname', 'lawyer_fullname', 'legal_counsel',
        'counsel', 'legal_rep'
    },
    'position': {
        'position', 'designation', 'title', 'jobtitle', 'role', 'occupation',
        'job_title', 'position_title', 'employee_position', 'role_name',
        'job_role', 'position_name', 'designation_name'
    }
}

# Known column aliases for quick lookup
ALL_ALIASES = set()
for field_type, aliases in ALIASES.items():
    ALL_ALIASES.update(aliases)

def normalize_column_name(name: str) -> str:
    """
    Normalize a column name by removing special characters, spaces, and converting to lowercase.
    """
    if not name:
        return ""
    # Convert to lowercase
    normalized = name.lower().strip()
    # Remove special characters but keep letters and numbers
    normalized = re.sub(r'[^a-z0-9]', '', normalized)
    return normalized

def normalize_email(email: str) -> str:
    """
    Normalize email address: strip whitespace, convert to lowercase.
    """
    if not email:
        return ""
    return email.strip().lower()

def is_valid_email(email: str) -> bool:
    """
    Validate email format using regex.
    """
    if not email:
        return False
    email_pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
    return bool(re.match(email_pattern, email.strip()))

def get_column_mapping(columns: List[str]) -> Dict[str, str]:
    """
    Intelligently map column names to field types.
    Returns a dictionary mapping field_type -> original_column_name.
    """
    mapping = {}
    used_columns = set()
    
    # Normalize all columns
    normalized_columns = {}
    for col in columns:
        normalized = normalize_column_name(col)
        if normalized:
            normalized_columns[normalized] = col
    
    # For each field type, find the best match
    for field_type, aliases in ALIASES.items():
        best_match = None
        best_score = 0
        
        for col, original in normalized_columns.items():
            if original in used_columns:
                continue
            
            # Check if column exactly matches an alias
            if col in aliases:
                score = 100  # Perfect match
            else:
                # Calculate similarity score
                score = get_similarity_score(col, aliases)
            
            if score > best_score and score > 30:  # Minimum threshold
                best_score = score
                best_match = original
        
        if best_match:
            mapping[field_type] = best_match
            used_columns.add(best_match)
    
    # Special handling: If full_name exists but first_name and last_name don't
    if 'full_name' in mapping and 'first_name' not in mapping and 'last_name' not in mapping:
        # We'll handle this during data processing
        pass
    
    return mapping

def get_similarity_score(column: str, aliases: set) -> int:
    """
    Calculate similarity score between a column name and a set of aliases.
    Uses string distance and partial matching.
    """
    best_score = 0
    
    for alias in aliases:
        # Check if column contains alias or vice versa
        if column in alias or alias in column:
            # Calculate how much they overlap
            overlap = min(len(column), len(alias))
            score = (overlap / max(len(column), len(alias))) * 100
            best_score = max(best_score, score)
        
        # Check if they share common prefixes (first 3 characters)
        if len(column) >= 3 and len(alias) >= 3:
            if column[:3] == alias[:3]:
                best_score = max(best_score, 60)
        
        # Check if they share common suffixes (last 3 characters)
        if len(column) >= 3 and len(alias) >= 3:
            if column[-3:] == alias[-3:]:
                best_score = max(best_score, 50)
    
    return best_score

def split_full_name(full_name: str) -> Tuple[str, str]:
    """
    Split a full name into first name and last name.
    Handles multi-word names intelligently.
    """
    if not full_name:
        return "", ""
    
    parts = full_name.strip().split()
    
    if not parts:
        return "", ""
    
    if len(parts) == 1:
        return parts[0], ""
    
    # First part is first name, rest is last name
    first_name = parts[0]
    last_name = " ".join(parts[1:])
    
    return first_name, last_name

def detect_file_type(file_content: bytes, filename: str) -> str:
    """
    Detect the file type from content and extension.
    """
    ext = os.path.splitext(filename)[1].lower()
    
    # Check extension first
    if ext == '.csv':
        return 'csv'
    elif ext in ['.xlsx', '.xls']:
        return 'excel'
    elif ext == '.tsv':
        return 'tsv'
    elif ext == '.txt':
        return 'txt'
    
    # Try to detect from content
    try:
        # Check if it's a CSV by looking for commas
        sample = file_content[:1024].decode('utf-8', errors='ignore')
        if ',' in sample and '\n' in sample:
            # Check if it's not a TSV
            if '\t' not in sample or sample.count(',') > sample.count('\t'):
                return 'csv'
        if '\t' in sample and '\n' in sample:
            return 'tsv'
    except:
        pass
    
    return 'unknown'

def read_file_content(file_content: bytes, filename: str) -> Tuple[List[Dict], Dict]:
    """
    Read file content and return data rows with column mapping.
    Returns: (data_rows, analysis_report)
    """
    file_type = detect_file_type(file_content, filename)
    data = []
    headers = []
    report = {
        'total_rows': 0,
        'valid_emails': 0,
        'invalid_emails': 0,
        'duplicates_removed': 0,
        'blank_rows': 0,
        'mapped_columns': {},
        'unmapped_columns': [],
        'extra_columns': [],
        'column_names': [],
        'has_full_name': False,
        'has_company': False
    }
    
    try:
        if file_type == 'csv':
            # Try to read CSV with different encodings
            encodings = ['utf-8', 'latin-1', 'cp1252', 'iso-8859-1']
            content = None
            for enc in encodings:
                try:
                    content = file_content.decode(enc)
                    break
                except:
                    continue
            
            if content is None:
                content = file_content.decode('utf-8', errors='ignore')
            
            # Read CSV
            csv_reader = csv.reader(io.StringIO(content))
            rows = list(csv_reader)
            
            if rows:
                headers = rows[0]
                data_rows = rows[1:] if len(rows) > 1 else []
                
                # Clean up headers
                headers = [h.strip() for h in headers]
                
                # Get column mapping
                mapping = get_column_mapping(headers)
                report['mapped_columns'] = mapping
                
                # Build data objects
                seen_emails = set()
                for row in data_rows:
                    if not row or all(not cell.strip() for cell in row):
                        report['blank_rows'] += 1
                        continue
                    
                    # Ensure row has all columns
                    while len(row) < len(headers):
                        row.append('')
                    
                    # Extract fields based on mapping
                    row_data = {}
                    for field_type, col_name in mapping.items():
                        try:
                            col_index = headers.index(col_name)
                            value = row[col_index].strip() if col_index < len(row) else ''
                            row_data[field_type] = value
                        except:
                            row_data[field_type] = ''
                    
                    # Handle special cases
                    # Check if email is valid
                    email = row_data.get('email', '')
                    if email:
                        email = normalize_email(email)
                        if is_valid_email(email):
                            if email not in seen_emails:
                                seen_emails.add(email)
                                row_data['email'] = email
                                report['valid_emails'] += 1
                                data.append(row_data)
                            else:
                                report['duplicates_removed'] += 1
                        else:
                            report['invalid_emails'] += 1
                    else:
                        report['invalid_emails'] += 1
                    
                    # If full_name exists and first_name/last_name don't, split it
                    if 'full_name' in row_data and row_data.get('full_name'):
                        if not row_data.get('first_name') and not row_data.get('last_name'):
                            first_name, last_name = split_full_name(row_data.get('full_name', ''))
                            row_data['first_name'] = first_name
                            row_data['last_name'] = last_name
                    
                    # Track if we have full_name and company
                    if 'full_name' in mapping:
                        report['has_full_name'] = True
                    if 'company' in mapping:
                        report['has_company'] = True
        
        elif file_type in ['excel', 'xlsx', 'xls']:
            # Read Excel file using pandas
            df = pd.read_excel(io.BytesIO(file_content), engine='openpyxl' if file_type == 'xlsx' else None)
            
            # Clean headers
            headers = [str(h).strip() for h in df.columns]
            
            # Get column mapping
            mapping = get_column_mapping(headers)
            report['mapped_columns'] = mapping
            
            # Process data
            seen_emails = set()
            for index, row in df.iterrows():
                # Check for blank row
                if row.isnull().all() or all(str(v).strip() == '' for v in row):
                    report['blank_rows'] += 1
                    continue
                
                # Extract fields based on mapping
                row_data = {}
                for field_type, col_name in mapping.items():
                    try:
                        value = str(row.get(col_name, '')).strip() if not pd.isna(row.get(col_name, '')) else ''
                        row_data[field_type] = value
                    except:
                        row_data[field_type] = ''
                
                # Handle email
                email = row_data.get('email', '')
                if email:
                    email = normalize_email(email)
                    if is_valid_email(email):
                        if email not in seen_emails:
                            seen_emails.add(email)
                            row_data['email'] = email
                            report['valid_emails'] += 1
                            data.append(row_data)
                        else:
                            report['duplicates_removed'] += 1
                    else:
                        report['invalid_emails'] += 1
                else:
                    report['invalid_emails'] += 1
                
                # Split full name if needed
                if 'full_name' in row_data and row_data.get('full_name'):
                    if not row_data.get('first_name') and not row_data.get('last_name'):
                        first_name, last_name = split_full_name(row_data.get('full_name', ''))
                        row_data['first_name'] = first_name
                        row_data['last_name'] = last_name
                
                if 'full_name' in mapping:
                    report['has_full_name'] = True
                if 'company' in mapping:
                    report['has_company'] = True
        
        else:
            # Try to parse as text
            content = file_content.decode('utf-8', errors='ignore')
            lines = content.split('\n')
            headers = []
            data_rows = []
            
            for line in lines:
                if line.strip():
                    # Try to detect delimiter
                    if '\t' in line:
                        parts = line.split('\t')
                    else:
                        parts = [p.strip() for p in line.split(',') if p.strip()]
                    
                    if not headers:
                        headers = [h.strip() for h in parts]
                    else:
                        data_rows.append(parts)
            
            if headers:
                # Get column mapping
                mapping = get_column_mapping(headers)
                report['mapped_columns'] = mapping
                
                # Process data
                seen_emails = set()
                for row in data_rows:
                    if not row or all(not cell.strip() for cell in row):
                        report['blank_rows'] += 1
                        continue
                    
                    row_data = {}
                    for field_type, col_name in mapping.items():
                        try:
                            col_index = headers.index(col_name)
                            value = row[col_index].strip() if col_index < len(row) else ''
                            row_data[field_type] = value
                        except:
                            row_data[field_type] = ''
                    
                    email = row_data.get('email', '')
                    if email:
                        email = normalize_email(email)
                        if is_valid_email(email):
                            if email not in seen_emails:
                                seen_emails.add(email)
                                row_data['email'] = email
                                report['valid_emails'] += 1
                                data.append(row_data)
                            else:
                                report['duplicates_removed'] += 1
                        else:
                            report['invalid_emails'] += 1
                    else:
                        report['invalid_emails'] += 1
                    
                    if 'full_name' in row_data and row_data.get('full_name'):
                        if not row_data.get('first_name') and not row_data.get('last_name'):
                            first_name, last_name = split_full_name(row_data.get('full_name', ''))
                            row_data['first_name'] = first_name
                            row_data['last_name'] = last_name
                    
                    if 'full_name' in mapping:
                        report['has_full_name'] = True
                    if 'company' in mapping:
                        report['has_company'] = True
    
    except Exception as e:
        print(f"Error reading file: {e}")
        # Return empty data with error info
        return [], {'error': str(e)}
    
    # Update report
    report['total_rows'] = report['valid_emails'] + report['invalid_emails'] + report['duplicates_removed']
    report['column_names'] = headers
    
    # Find unmapped columns
    mapped_cols = set(report['mapped_columns'].values())
    report['unmapped_columns'] = [col for col in headers if col and col not in mapped_cols]
    report['extra_columns'] = report['unmapped_columns']
    
    return data, report

# =============================================================================
# EXISTING FUNCTIONS (UNCHANGED)
# =============================================================================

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
    formats_to_try = [
        f'"{folder_name}"',
        folder_name,
        folder_name.replace('[', '\\[').replace(']', '\\]'),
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
            
            import re
            match = re.search(r'"([^"]+)"\s*$', folder_str)
            if match:
                folder_name = match.group(1)
                has_sent = '\\Sent' in folder_str
                has_important = '\\Important' in folder_str
                has_drafts = '\\Drafts' in folder_str
                has_starred = '\\Flagged' in folder_str
                has_trash = '\\Trash' in folder_str
                has_spam = '\\Junk' in folder_str
                has_all = '\\All' in folder_str
                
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
    
    sent_folder = folder_mapping.get('Sent', 'Sent Mail')
    drafts_folder = folder_mapping.get('Drafts', 'Drafts')
    starred_folder = folder_mapping.get('Starred', 'Starred')
    important_folder = folder_mapping.get('Important', 'Important')
    archive_folder = folder_mapping.get('Archive', 'All Mail')
    spam_folder = folder_mapping.get('Spam', 'Spam')
    trash_folder = folder_mapping.get('Trash', 'Trash')
    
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
        selected = select_folder(imap, folder_path)
        if not selected:
            print(f"Failed to select folder: {folder_path}")
            return []
        
        status, messages = imap.search(None, "ALL")
        
        if status != 'OK':
            return []
        
        email_ids = messages[0].split()
        if not email_ids:
            return []
        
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
                        
                        try:
                            date_obj = parsedate_to_datetime(date)
                            date_formatted = date_obj.strftime("%b %d, %Y %I:%M %p")
                        except:
                            date_formatted = date
                        
                        status, flags = imap.fetch(email_id, '(FLAGS)')
                        is_read = False
                        if status == 'OK':
                            flags_str = flags[0].decode('utf-8') if flags else ''
                            is_read = '\\Seen' in flags_str
                        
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

def read_file_content_simple(file_content, filename):
    """Read content from uploaded file based on extension (for email extraction)"""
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

# =============================================================================
# FASTAPI ENDPOINTS (EXISTING, UNCHANGED)
# =============================================================================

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
            
            folder_mapping = get_all_folders_with_names(imap)
            
            imap_connections[session_id] = {
                "imap": imap,
                "email": email_address,
                "password": app_password,
                "folder_mapping": folder_mapping,
                "connected_at": datetime.now().isoformat()
            }
            
            email_cache.clear()
            cache_timestamps.clear()
            
            counts = get_folder_counts(imap, folder_mapping)
            print(f"Folder counts: {counts}")
            
            inbox_emails = fetch_emails_from_folder(imap, "INBOX", 50)
            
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
        
        if folder == "INBOX":
            folder_path = "INBOX"
        else:
            folder_path = folder_mapping.get(folder, folder)
        
        print(f"Fetching folder: {folder} -> path: {folder_path}")
        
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
        
        if folder == "Sent":
            emails = fetch_emails_from_folder(imap, folder_path, 500)
        else:
            emails = fetch_emails_from_folder(imap, folder_path, limit)
        
        counts = get_folder_counts(imap, folder_mapping)
        
        print(f"Fetched {len(emails)} emails from {folder}")
        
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
        
        if folder == "INBOX":
            folder_path = "INBOX"
        else:
            folder_path = folder_mapping.get(folder, folder)
        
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
        
        selected = select_folder(imap, folder_path)
        if not selected:
            return {
                "success": False,
                "message": f"Failed to select folder"
            }
        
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
            <body style="font-family: Arial, sans-serif; display: flex; justify-content: center; align-items: center; height: 100vh; background: #302b63; margin: 0;">
                <div style="background: white; padding: 40px; border-radius: 20px; text-align: center; max-width: 500px; box-shadow: 0 10px 40px rgba(0,0,0,0.3);">
                    <h1 style="color: #fc8181;">Error</h1>
                    <p>No recipients provided.</p>
                    <a href="/" style="display: inline-block; padding: 12px 30px; background: #667eea; color: white; text-decoration: none; border-radius: 10px; margin-top: 15px;">Go Back</a>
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
                        <html>
                        <head><title>Error</title></head>
                        <body style="font-family: Arial, sans-serif; display: flex; justify-content: center; align-items: center; height: 100vh; background: #302b63; margin: 0;">
                            <div style="background: white; padding: 40px; border-radius: 20px; text-align: center; max-width: 500px; box-shadow: 0 10px 40px rgba(0,0,0,0.3);">
                                <h1 style="color: #fc8181;">Error</h1>
                                <p>File "{file.filename}" exceeds 25MB limit.</p>
                                <a href="/" style="display: inline-block; padding: 12px 30px; background: #667eea; color: white; text-decoration: none; border-radius: 10px; margin-top: 15px;">Go Back</a>
                            </div>
                        </body>
                        </html>
                        """)
                    
                    ext = os.path.splitext(file.filename)[1].lower()
                    if ext and ext not in ALLOWED_EXTENSIONS:
                        return HTMLResponse(content=f"""
                        <html>
                        <head><title>Error</title></head>
                        <body style="font-family: Arial, sans-serif; display: flex; justify-content: center; align-items: center; height: 100vh; background: #302b63; margin: 0;">
                            <div style="background: white; padding: 40px; border-radius: 20px; text-align: center; max-width: 500px; box-shadow: 0 10px 40px rgba(0,0,0,0.3);">
                                <h1 style="color: #fc8181;">Error</h1>
                                <p>File type "{ext}" is not supported.</p>
                                <a href="/" style="display: inline-block; padding: 12px 30px; background: #667eea; color: white; text-decoration: none; border-radius: 10px; margin-top: 15px;">Go Back</a>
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
        
        return HTMLResponse(content=f"""
        <html>
        <head>
            <title>Email Sent</title>
            <style>
                body {{ font-family: Arial, sans-serif; display: flex; justify-content: center; align-items: center; height: 100vh; background: #302b63; margin: 0; }}
                .container {{ background: white; padding: 40px; border-radius: 20px; text-align: center; max-width: 500px; box-shadow: 0 10px 40px rgba(0,0,0,0.3); }}
                .success {{ color: #48bb78; }}
                .details {{ background: #f7fafc; padding: 15px; border-radius: 10px; margin: 15px 0; text-align: left; }}
                .detail-row {{ padding: 5px 0; border-bottom: 1px solid #e2e8f0; }}
                .detail-row:last-child {{ border-bottom: none; }}
                .btn {{ display: inline-block; padding: 12px 30px; background: #667eea; color: white; text-decoration: none; border-radius: 10px; margin-top: 15px; }}
                .btn:hover {{ background: #5a67d8; }}
            </style>
        </head>
        <body>
            <div class="container">
                <h1 class="success">Email Sent Successfully!</h1>
                <div class="details">
                    <div class="detail-row"><strong>Status:</strong> Email delivered</div>
                    <div class="detail-row"><strong>To:</strong> {", ".join(recipients)}</div>
                    <div class="detail-row"><strong>Subject:</strong> {subject}</div>
                    <div class="detail-row"><strong>Attachments:</strong> {len(attachment_names)} file(s)</div>
                </div>
                <a href="/" class="btn">Send Another Email</a>
            </div>
        </body>
        </html>
        """)
        
    except Exception as e:
        return HTMLResponse(content=f"""
        <html>
        <head><title>Error</title></head>
        <body style="font-family: Arial, sans-serif; display: flex; justify-content: center; align-items: center; height: 100vh; background: #302b63; margin: 0;">
            <div style="background: white; padding: 40px; border-radius: 20px; text-align: center; max-width: 500px; box-shadow: 0 10px 40px rgba(0,0,0,0.3);">
                <h1 style="color: #fc8181;">Error</h1>
                <p>{str(e)}</p>
                <a href="/" style="display: inline-block; padding: 12px 30px; background: #667eea; color: white; text-decoration: none; border-radius: 10px; margin-top: 15px;">Go Back</a>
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
        
        text_content = read_file_content_simple(content, filename)
        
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
        <html>
        <head><title>No History</title></head>
        <body style="font-family: Arial, sans-serif; display: flex; justify-content: center; align-items: center; height: 100vh; background: #302b63; margin: 0;">
            <div style="background: white; padding: 40px; border-radius: 20px; text-align: center; max-width: 500px; box-shadow: 0 10px 40px rgba(0,0,0,0.3);">
                <h1 style="color: #fc8181;">No History Found</h1>
                <p>No email history available. Send some emails first!</p>
                <a href="/" style="display: inline-block; padding: 12px 30px; background: #667eea; color: white; text-decoration: none; border-radius: 10px; margin-top: 15px;">Go Back</a>
            </div>
        </body>
        </html>
        """)
    
    return FileResponse(
        csv_file,
        media_type="text/csv",
        filename=f"email_history_{datetime.now().strftime('%Y%m%d')}.csv"
    )

# =============================================================================
# UPDATED CSV VALIDATION ENDPOINT (WITH INTELLIGENT ANALYZER)
# =============================================================================

@app.post("/validate-csv")
async def validate_csv(file: UploadFile = File(...)):
    """
    Validate CSV/Excel file with intelligent column detection.
    Automatically detects and maps columns regardless of naming convention.
    """
    try:
        content = await file.read()
        if not content or len(content) == 0:
            return {
                "success": False,
                "message": "Uploaded file is empty. Please select a file containing data.",
                "total_rows": 0,
                "valid_count": 0,
                "invalid_count": 0,
                "valid_records": [],
                "invalid_records": [],
                "email_list": [],
                "analysis_report": {
                    "mapped_columns": {},
                    "unmapped_columns": [],
                    "extra_columns": [],
                    "column_names": [],
                    "has_full_name": False,
                    "has_company": False
                }
            }
        
        filename = file.filename or "unknown"
        
        # Use the intelligent analyzer
        data_rows, report = read_file_content(content, filename)
        
        if report.get('error'):
            return {
                "success": False,
                "message": f"Error reading file: {report['error']}",
                "total_rows": 0,
                "valid_count": 0,
                "invalid_count": 0,
                "valid_records": [],
                "invalid_records": [],
                "email_list": [],
                "analysis_report": report
            }
        
        # Process data for validation
        valid_records = []
        invalid_records = []
        email_list = []
        
        for row in data_rows:
            # Check if all required fields are present
            missing_fields = []
            
            email = row.get('email', '').strip()
            first_name = row.get('first_name', '').strip()
            last_name = row.get('last_name', '').strip()
            company = row.get('company', '').strip()
            
            # Validate required fields
            if not email:
                missing_fields.append('Email')
            elif not is_valid_email(email):
                missing_fields.append('Invalid Email Format')
            
            if not first_name:
                missing_fields.append('First Name')
            
            if not last_name:
                missing_fields.append('Last Name')
            
            if missing_fields:
                invalid_records.append({
                    'row_number': len(valid_records) + len(invalid_records) + 1,
                    'email': email,
                    'missing_fields': missing_fields,
                    'data': row
                })
            else:
                # Valid record
                record = {
                    'email': email,
                    'f_name': first_name,
                    'l_name': last_name,
                    'company_name': company
                }
                # Add any additional fields from the original data
                for key, value in row.items():
                    if key not in ['email', 'first_name', 'last_name', 'company']:
                        record[key] = value
                
                valid_records.append(record)
                email_list.append(email)
        
        valid_count = len(valid_records)
        invalid_count = len(invalid_records)
        
        # Generate summary message
        if valid_count == 0:
            message = "No valid records were found in the uploaded file."
        elif invalid_count > 0:
            message = f"Validation completed. {valid_count} valid records found. {invalid_count} invalid records skipped."
        else:
            message = "Validation completed successfully. All records are valid!"
        
        # Build response with detailed analysis report
        return {
            "success": True,
            "message": message,
            "total_rows": report.get('total_rows', 0),
            "valid_count": valid_count,
            "invalid_count": invalid_count,
            "valid_records": valid_records,
            "invalid_records": invalid_records,
            "email_list": email_list,
            "analysis_report": {
                "mapped_columns": report.get('mapped_columns', {}),
                "unmapped_columns": report.get('unmapped_columns', []),
                "extra_columns": report.get('extra_columns', []),
                "column_names": report.get('column_names', []),
                "has_full_name": report.get('has_full_name', False),
                "has_company": report.get('has_company', False),
                "duplicates_removed": report.get('duplicates_removed', 0),
                "blank_rows": report.get('blank_rows', 0),
                "valid_emails": report.get('valid_emails', 0),
                "invalid_emails": report.get('invalid_emails', 0),
                "total_rows_analyzed": len(data_rows) + invalid_count
            }
        }
        
    except Exception as e:
        print(f"CSV Validation error: {e}")
        import traceback
        traceback.print_exc()
        return {
            "success": False,
            "message": f"Error validating file: {str(e)}",
            "total_rows": 0,
            "valid_count": 0,
            "invalid_count": 0,
            "valid_records": [],
            "invalid_records": [],
            "email_list": [],
            "analysis_report": {}
        }

# =============================================================================
# SEND PERSONALIZED EMAILS (UNCHANGED)
# =============================================================================

@app.post("/send-personalized-v3")
async def send_personalized_emails_v3(request: Request):
    """
    Send personalized emails using validated CSV data with dynamic variable mapping
    Each email gets personalized subject and body using the provided mappings
    """
    try:
        data = await request.json()
        
        sender_email = data.get('sender_email', '')
        app_password = data.get('app_password', '')
        records = data.get('records', [])
        mappings = data.get('mappings', {})
        
        if not sender_email or not app_password:
            return {
                "success": False,
                "message": "Sender email and app password are required.",
                "sent_count": 0,
                "failed_count": 0,
                "total_valid": len(records)
            }
        
        if not records:
            return {
                "success": False,
                "message": "No valid records to send.",
                "sent_count": 0,
                "failed_count": 0,
                "total_valid": 0
            }
        
        sent_count = 0
        failed_count = 0
        failed_emails = []
        
        try:
            server = smtplib.SMTP("smtp.gmail.com", 587)
            server.starttls()
            server.login(sender_email, app_password)
        except Exception as e:
            return {
                "success": False,
                "message": f"Failed to authenticate: {str(e)}",
                "sent_count": 0,
                "failed_count": len(records),
                "total_valid": len(records)
            }
        
        for record in records:
            try:
                recipient_email = record.get('email', '')
                
                subject = record.get('personalized_subject', '')
                body = record.get('personalized_body', '')
                
                if not recipient_email:
                    failed_count += 1
                    failed_emails.append(recipient_email)
                    continue
                
                msg = MIMEMultipart()
                msg['From'] = sender_email
                msg['To'] = recipient_email
                msg['Subject'] = subject
                msg.attach(MIMEText(body, 'plain'))
                
                server.send_message(msg)
                sent_count += 1
                save_to_csv(sender_email, [recipient_email], subject, [], "Success (Personalized v3)")
                
            except Exception as e:
                failed_count += 1
                failed_emails.append(record.get('email', 'Unknown'))
                save_to_csv(sender_email, [record.get('email', 'Unknown')], subject, [], f"Failed (Personalized v3): {str(e)}")
                print(f"Error sending to {record.get('email')}: {e}")
        
        server.quit()
        
        return {
            "success": True,
            "message": f"Sent {sent_count} personalized emails. Failed: {failed_count}",
            "sent_count": sent_count,
            "failed_count": failed_count,
            "total_valid": len(records),
            "failed_emails": failed_emails
        }
        
    except Exception as e:
        print(f"Personalized send v3 error: {e}")
        return {
            "success": False,
            "message": f"Error sending personalized emails: {str(e)}",
            "sent_count": 0,
            "failed_count": 0,
            "total_valid": 0
        }

if __name__ == "__main__":
    import uvicorn
    uvicorn.run(app, host="0.0.0.0", port=8000)