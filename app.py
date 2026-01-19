from flask import Flask, render_template, request, redirect, flash, session, jsonify, send_from_directory, url_for, send_file, make_response
import sqlite3
import re
import tempfile
import os
import io
import json
from werkzeug.utils import secure_filename
import pymupdf
import docx
import google.generativeai as genai
from google.generativeai.types import HarmCategory, HarmBlockThreshold
from langchain.prompts import ChatPromptTemplate
from collections import defaultdict
from datetime import datetime, timedelta
import secrets
import smtplib
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
import csv
import zipfile
import fitz  # PyMuPDF
from docx import Document
import nltk
from nltk.tokenize import sent_tokenize
import pandas as pd
import hashlib
import openpyxl
import openpyxl.styles
import html
from openpyxl import Workbook
from io import BytesIO

app = Flask(__name__)
app.secret_key = 'your_secret_key' 
app.config['MAX_CONTENT_LENGTH'] = 50 * 1024 * 1024  # 50MB max upload
app.config['UPLOAD_FOLDER'] = 'static/uploads'

genai.configure(api_key="AIzaSyCihAeDbIs8b7_SLLg6DAuB4lPxiGfiJSc")

# Email configuration
app.config['MAIL_SERVER'] = 'smtp.office365.com'
app.config['MAIL_PORT'] = 587
app.config['MAIL_USERNAME'] = 'employeekra@woxsen.edu.in'
app.config['MAIL_PASSWORD'] = 'Hemakra@123'
app.config['MAIL_USE_TLS'] = True
app.config['MAIL_USE_SSL'] = False

# Dictionary to store rate limiting data
reset_attempts = {}

# Ensure upload directory exists
if not os.path.exists(app.config['UPLOAD_FOLDER']):
    os.makedirs(app.config['UPLOAD_FOLDER'])

ALLOWED_EXTENSIONS = {'pdf', 'png', 'jpg', 'jpeg', 'docx', 'xlsx', 'xls', 'csv'}

try:
    nltk.download('punkt', quiet=True)
except:
    pass

def get_gemini_model():
    return genai.GenerativeModel(
        model_name="gemini-2.5-flash",  # or "gemini-1.5-pro" for better quality
        generation_config={
            "temperature": 0,
            "top_p": 1,
            "top_k": 1,
            "max_output_tokens": 2048,
        },
        safety_settings={
            HarmCategory.HARM_CATEGORY_HARASSMENT: HarmBlockThreshold.BLOCK_MEDIUM_AND_ABOVE,
            HarmCategory.HARM_CATEGORY_HATE_SPEECH: HarmBlockThreshold.BLOCK_MEDIUM_AND_ABOVE,
            HarmCategory.HARM_CATEGORY_SEXUALLY_EXPLICIT: HarmBlockThreshold.BLOCK_MEDIUM_AND_ABOVE,
            HarmCategory.HARM_CATEGORY_DANGEROUS_CONTENT: HarmBlockThreshold.BLOCK_MEDIUM_AND_ABOVE,
        }
    )

# Function to call Gemini with proper error handling
def call_gemini(prompt):
    try:
        model = get_gemini_model()
        response = model.generate_content(prompt)
        return response.text
    except Exception as e:
        print(f"Gemini API error: {e}")
        return None

# Add SDG classification function
def prep_text(text):
    """Preprocess text for classification."""
    clean_sents = []
    sent_tokens = sent_tokenize(str(text))
    for sent_token in sent_tokens:
        word_tokens = [str(word_token).strip().lower() for word_token in sent_token.split()]
        clean_sents.append(' '.join(word_tokens))
    joined = ' '.join(clean_sents).strip(' ')
    joined = re.sub(r'`', "", joined)
    joined = re.sub(r'"', "", joined)
    return joined

def extract_text_from_pdf_for_sdg(pdf_file):
    """Extract text from PDF file for SDG classification."""
    try:
        # Reset file pointer to beginning
        pdf_file.seek(0)
        doc = fitz.open(stream=pdf_file.read(), filetype="pdf")
        text_parts = []
        
        # Extract text from first 3 pages for better relevance
        max_pages = min(3, len(doc))
        for page_num in range(max_pages):
            page = doc[page_num]
            page_text = page.get_text("text")
            if page_text.strip():
                text_parts.append(page_text)
        
        text = "\n".join(text_parts)
        doc.close()
        return text
    except Exception as e:
        print(f"Error extracting PDF text: {e}")
        return ""

def extract_text_from_docx_for_sdg(docx_file):
    """Extract text from DOCX file for SDG classification."""
    try:
        # Reset file pointer to beginning
        docx_file.seek(0)
        doc = Document(docx_file)
        text_parts = []
        
        # Extract first 30 paragraphs for better relevance
        for i, para in enumerate(doc.paragraphs):
            if i >= 30:  # Limit to first 30 paragraphs
                break
            if para.text.strip():
                text_parts.append(para.text.strip())
        
        text = "\n".join(text_parts)
        return text
    except Exception as e:
        print(f"Error extracting DOCX text: {e}")
        return ""

def classify_sdg_by_keywords(text):
    """Classify text using keyword matching as a fallback method."""
    # Enhanced SDG keywords with more comprehensive terms
    sdg_keywords = {
        'GOAL 1: No Poverty': [
            'poverty', 'poor', 'income', 'social protection', 'economic resources',
            'financial inclusion', 'microfinance', 'livelihood', 'economic empowerment',
            'basic services', 'vulnerable populations', 'poverty reduction'
        ],
        'GOAL 2: Zero Hunger': [
            'hunger', 'food security', 'nutrition', 'agriculture', 'malnutrition',
            'food production', 'farming', 'crop', 'agricultural', 'rural development',
            'food systems', 'sustainable agriculture'
        ],
        'GOAL 3: Good Health and Well-being': [
            'health', 'medical', 'disease', 'healthcare', 'clinical', 'patient',
            'treatment', 'therapy', 'diagnosis', 'medicine', 'hospital', 'wellness',
            'vaccination', 'epidemic', 'mental health', 'maternal health'
        ],
        'GOAL 4: Quality Education': [
            'education', 'learning', 'teaching', 'school', 'university', 'student',
            'curriculum', 'pedagogy', 'educational', 'academic', 'literacy',
            'higher education', 'vocational training'
        ],
        'GOAL 5: Gender Equality': [
            'gender', 'women', 'female', 'equality', 'empowerment', 'discrimination',
            'gender-based', 'feminist', 'women rights', 'gender gap', 'women empowerment'
        ],
        'GOAL 6: Clean Water and Sanitation': [
            'water', 'sanitation', 'hygiene', 'clean water', 'water quality',
            'water management', 'wastewater', 'drinking water', 'water treatment'
        ],
        'GOAL 7: Affordable and Clean Energy': [
            'energy', 'renewable', 'electricity', 'solar', 'wind', 'clean energy',
            'energy efficiency', 'sustainable energy', 'power', 'fossil fuels'
        ],
        'GOAL 8: Decent Work and Economic Growth': [
            'employment', 'economic growth', 'job', 'decent work', 'labor',
            'productivity', 'entrepreneurship', 'economic development', 'unemployment'
        ],
        'GOAL 9: Industry, Innovation and Infrastructure': [
            'industry', 'innovation', 'technology', 'infrastructure', 'manufacturing',
            'research and development', 'digitalization', 'connectivity', 'ICT'
        ],
        'GOAL 10: Reduced Inequality': [
            'inequality', 'social inequality', 'discrimination', 'income inequality',
            'social inclusion', 'marginalized groups', 'equal opportunities'
        ],
        'GOAL 11: Sustainable Cities and Communities': [
            'urban', 'sustainable', 'housing', 'cities', 'urbanization',
            'urban planning', 'smart cities', 'transportation', 'urban development'
        ],
        'GOAL 12: Responsible Consumption and Production': [
            'consumption', 'production', 'waste', 'sustainable consumption',
            'circular economy', 'resource efficiency', 'waste management', 'recycling'
        ],
        'GOAL 13: Climate Action': [
            'climate', 'global warming', 'carbon', 'climate change', 'greenhouse gas',
            'carbon footprint', 'climate adaptation', 'emissions', 'environmental'
        ],
        'GOAL 14: Life Below Water': [
            'ocean', 'marine', 'sea', 'aquatic', 'marine ecosystem',
            'ocean conservation', 'marine biodiversity', 'fishing', 'coastal'
        ],
        'GOAL 15: Life on Land': [
            'forest', 'biodiversity', 'wildlife', 'terrestrial', 'ecosystem',
            'deforestation', 'land degradation', 'species conservation', 'habitat'
        ],
        'GOAL 16: Peace, Justice and Strong Institutions': [
            'peace', 'justice', 'governance', 'institutions', 'rule of law',
            'human rights', 'corruption', 'transparency', 'accountability'
        ],
        'GOAL 17: Partnerships for the Goals': [
            'partnerships', 'collaboration', 'international cooperation',
            'global partnership', 'development cooperation', 'capacity building'
        ]
    }
    
    text_lower = text.lower()
    goal_scores = {}
    
    # Count keyword matches for each SDG
    for goal, keywords in sdg_keywords.items():
        score = 0
        for keyword in keywords:
            # Count occurrences of each keyword
            score += text_lower.count(keyword.lower())
        
        if score > 0:
            goal_scores[goal] = score
    
    # Return the SDG with highest score
    if goal_scores:
        best_goal = max(goal_scores, key=goal_scores.get)
        print(f"Keyword matching scores: {goal_scores}")
        print(f"Best match: {best_goal}")
        return best_goal
    
    return "GOAL 17: Partnerships for the Goals"

def classify_sdg(text):
    """Classify text into SDG categories using Gemini with fallback to keyword matching."""
    try:
        print(f"Classifying text of length: {len(text)}")
        print(f"Text preview: {text[:300]}...")
        
        # First try keyword-based classification for faster and more reliable results
        keyword_result = classify_sdg_by_keywords(text)
        
        # If keyword matching gives a result other than default, use it
        if keyword_result != "GOAL 17: Partnerships for the Goals":
            print(f"Using keyword-based result: {keyword_result}")
            return keyword_result
        
        # Limit text length to avoid token limits
        processed_text = prep_text(text)
        if len(processed_text) > 1500:
            processed_text = processed_text[:1500] + "..."
        
        # Create prompt for Gemini
        prompt = f"""You are an expert in classifying academic research papers according to the UN Sustainable Development Goals (SDGs).

Analyze this research text and determine which SDG it primarily addresses:

Text: {processed_text}

The 17 SDGs are:
1. No Poverty
2. Zero Hunger  
3. Good Health and Well-being
4. Quality Education
5. Gender Equality
6. Clean Water and Sanitation
7. Affordable and Clean Energy
8. Decent Work and Economic Growth
9. Industry, Innovation and Infrastructure
10. Reduced Inequality
11. Sustainable Cities and Communities
12. Responsible Consumption and Production
13. Climate Action
14. Life Below Water
15. Life on Land
16. Peace, Justice and Strong Institutions
17. Partnerships for the Goals

Respond with ONLY the goal number and title in this exact format: "GOAL X: Title"
"""
        
        response = call_gemini(prompt)
        
        if response:
            print(f"Gemini Response: {response}")
            
            # Extract goal from response
            predicted_sdg = response.strip().replace('*', '').replace('\n', ' ')
            
            # Use regex to extract goal
            import re
            goal_pattern = r'GOAL\s+(\d+):\s*([^.\n]+)'
            match = re.search(goal_pattern, predicted_sdg, re.IGNORECASE)
            
            if match:
                goal_num = match.group(1)
                goal_title = match.group(2).strip()
                result = f"GOAL {goal_num}: {goal_title}"
                print(f"Extracted from Gemini: {result}")
                return result
        
        # Fallback to keyword result
        print(f"Gemini extraction failed, using keyword result: {keyword_result}")
        return keyword_result
        
    except Exception as e:
        print(f"Error in SDG classification: {e}")
        # Fallback to keyword matching
        try:
            return classify_sdg_by_keywords(text)
        except:
            return "GOAL 17: Partnerships for the Goals"

def sanitize_email(email):
    return email.replace('@', '_at_').replace('.', '_dot_')

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def init_db():
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    # Table for employees
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS employees (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            email TEXT NOT NULL UNIQUE,
            password TEXT NOT NULL,
            date_of_joining TEXT NOT NULL,
            employee_id TEXT NOT NULL,
            school TEXT NOT NULL,
            category TEXT NOT NULL,
            name TEXT NOT NULL,
            reviewer_status TEXT DEFAULT 'Not a reviewer'
        )
    ''')
    
    # Table for deans
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS deans (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            email TEXT NOT NULL,
            password TEXT NOT NULL,
            date_of_joining TEXT NOT NULL,
            employee_id TEXT NOT NULL,
            dean_type TEXT NOT NULL,
            school TEXT NOT NULL,
            ADname TEXT NOT NULL,
            reviewer_status TEXT DEFAULT 'Not a reviewer'
        )
    ''')

    cursor.execute('''
        CREATE TABLE IF NOT EXISTS activity_notifications (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            sender_email TEXT NOT NULL,
            sender_school TEXT NOT NULL,
            User_type TEXT NOT NULL,
            activity_id INTEGER,
            activity_title TEXT,
            activity_submit_date TEXT,
            message TEXT,
            points INTEGER,
            is_read BOOLEAN DEFAULT 0,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP
        );
    ''')
    
    # Create password_reset table if it doesn't exist
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS password_reset (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            email TEXT NOT NULL,
            token TEXT NOT NULL,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP
        )
    ''')

    cursor.execute('''
        CREATE TABLE IF NOT EXISTS teaching_subjects (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            email TEXT NOT NULL,
            school TEXT NOT NULL,
            name TEXT NOT NULL,
            employee_id TEXT NOT NULL,
            position TEXT NOT NULL,
            subject_name TEXT NOT NULL,
            subject_code TEXT NOT NULL,
            start_date TEXT NOT NULL,
            end_date TEXT NOT NULL,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
        )
    ''')

    cursor.execute('''
        CREATE TABLE IF NOT EXISTS deleted_teaching_subjects (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            original_id INTEGER,
            email TEXT,
            school TEXT,
            name TEXT,
            employee_id TEXT,
            position TEXT,
            subject_name TEXT,
            subject_code TEXT,
            start_date TEXT,
            end_date TEXT,
            deleted_at DATETIME DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    
    conn.commit()
    conn.close()

init_db()

def cleanup_expired_tokens():
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    # Delete tokens older than 30 minutes
    cursor.execute('''
        DELETE FROM password_reset 
        WHERE datetime(created_at, '+30 minutes') < datetime('now')
    ''')
    
    conn.commit()
    conn.close()

def send_password_reset_email(email, reset_token):
    sender_email = app.config['MAIL_USERNAME']
    sender_password = app.config['MAIL_PASSWORD']
    
    message = MIMEMultipart()
    message['From'] = sender_email
    message['To'] = email
    message['Subject'] = 'Password Reset Request - Woxsen KRA System'
    
    # Create the reset link
    reset_link = request.host_url + f'reset_password/{reset_token}'
    
    # Email body
    body = f'''
    Hello,
    
    You have requested to reset your password for the Woxsen KRA System.
    
    Please click on the following link to reset your password:
    {reset_link}
    
    If you did not request this password reset, please ignore this email.
    
    This link will expire in 30 minutes.
    
    Regards,
    Woxsen KRA System
    '''
    
    message.attach(MIMEText(body, 'plain'))
    
    try:
        # Connect to Gmail SMTP server
        server = smtplib.SMTP(app.config['MAIL_SERVER'], app.config['MAIL_PORT'])
        server.starttls()
        server.login(sender_email, sender_password)
        
        # Send email
        text = message.as_string()
        server.sendmail(sender_email, email, text)
        server.quit()
        return True
    except Exception as e:
        print(f"Error sending email: {e}")
        # Log the error for debugging
        with open('email_errors.log', 'a') as f:
            f.write(f"{datetime.now()}: Error sending email to {email}: {str(e)}\n")
        return False
    
def send_activity_notification_email(sender_email, school, activity_title, category, points, submit_date):
    """
    Send an email notification when an activity is submitted
    """
    # Get dean's email for the school
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute('SELECT email FROM deans WHERE school = ? AND dean_type = "Dean"', (school,))
    dean = cursor.fetchone()
    
    if not dean:
        # If no dean found, try to find associate dean
        cursor.execute('SELECT email FROM deans WHERE school = ? AND dean_type = "Vice Dean"', (school,))
        dean = cursor.fetchone()
    
    conn.close()
    
    if not dean:
        # Log error if no dean found
        with open('email_errors.log', 'a') as f:
            f.write(f"{datetime.now()}: No dean found for school {school} to send notification\n")
        return False
    
    recipient_email = dean[0]
    mail_username = app.config['MAIL_USERNAME']
    mail_password = app.config['MAIL_PASSWORD']
    
    message = MIMEMultipart()
    message['From'] = mail_username
    message['To'] = recipient_email
    message['Subject'] = f'New KRA Activity Submission - {activity_title}'
    
    # Email body - using the actual email of the submitter
    body = f'''
    Hello,
    
    A new activity has been submitted in the Woxsen KRA System.
    
    Details:
    - Submitted By: {sender_email}
    - School: {school}
    - Activity Title: {activity_title}
    - Category: {category}
    - Points: {points}
    - Submission Date: {submit_date}
    
    Please log in to the KRA system to review this submission.
    
    Regards,
    Woxsen KRA System
    '''
    
    message.attach(MIMEText(body, 'plain'))
    
    try:
        # Connect to SMTP server
        server = smtplib.SMTP(app.config['MAIL_SERVER'], app.config['MAIL_PORT'])
        server.starttls()
        server.login(mail_username, mail_password)
        
        # Send email
        text = message.as_string()
        server.sendmail(mail_username, recipient_email, text)
        server.quit()
        return True
    except Exception as e:
        print(f"Error sending activity notification email: {e}")
        # Log the error for debugging
        with open('email_errors.log', 'a') as f:
            f.write(f"{datetime.now()}: Error sending activity notification email to {recipient_email}: {str(e)}\n")
        return False
    
def send_activity_status_email(employee_email, activity_title, status, comments, points=0):
    """
    Send an email notification when an activity status changes (approved, rejected, or changes requested)
    """
    mail_username = app.config['MAIL_USERNAME']
    mail_password = app.config['MAIL_PASSWORD']
    
    message = MIMEMultipart()
    message['From'] = mail_username
    message['To'] = employee_email
    
    # Set subject based on status
    if status == "Approved":
        message['Subject'] = f'KRA Activity Approved - {activity_title}'
        status_text = "approved"
    elif status == "Rejected":
        message['Subject'] = f'KRA Activity Rejected - {activity_title}'
        status_text = "rejected"
    else:  # Request Changes
        message['Subject'] = f'Changes Requested for KRA Activity - {activity_title}'
        status_text = "returned for changes"
    
    # Email body
    body = f'''
    Hello,
    
    Your KRA activity submission has been {status_text}.
    
    Details:
    - Activity Title: {activity_title}
    - Status: {status}
    - Points Awarded: {points if status == "Approved" else "N/A"}
    
    Feedback/Comments:
    {comments if comments else "No comments provided."}
    
    Please log in to the KRA system to view more details.
    
    Regards,
    Woxsen KRA System
    '''
    
    message.attach(MIMEText(body, 'plain'))
    
    try:
        # Connect to SMTP server
        server = smtplib.SMTP(app.config['MAIL_SERVER'], app.config['MAIL_PORT'])
        server.starttls()
        server.login(mail_username, mail_password)
        
        # Send email
        text = message.as_string()
        server.sendmail(mail_username, employee_email, text)
        server.quit()
        return True
    except Exception as e:
        print(f"Error sending activity status email: {e}")
        # Log the error for debugging
        with open('email_errors.log', 'a') as f:
            f.write(f"{datetime.now()}: Error sending activity status email to {employee_email}: {str(e)}\n")
        return False

def create_notification(sender_email, sender_school, User_type, activity_title, activity_submit_date, message, points=0):
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute("""
        INSERT INTO activity_notifications (sender_email, sender_school, User_type, activity_title, activity_submit_date, message, points)
        VALUES (?, ?, ?, ?, ?, ?, ?)
    """, (sender_email, sender_school, User_type, activity_title, activity_submit_date, message, points))
    conn.commit()
    conn.close()

def get_current_academic_year():
    """Get current academic year based on July-June cycle, minimum 2025-2026"""
    now = datetime.now()
    
    if now.month >= 7:  # July onwards is new academic year
        academic_start_year = now.year
    else:  # January to June is previous academic year
        academic_start_year = now.year - 1
    
    # Ensure minimum is 2025-2026
    academic_start_year = max(academic_start_year, 2025)
    
    return f"{academic_start_year}-{academic_start_year + 1}"

def generate_academic_years_list():
    """Generate list of academic years starting from 2025-2026"""
    current_academic_year = get_current_academic_year()
    current_start_year = int(current_academic_year.split('-')[0])
    
    # Generate from current academic year down to 2025-2026
    academic_years = []
    for year in range(current_start_year, 2024, -1):  # Down to 2025
        academic_years.append(f"{year}-{year + 1}")
    
    return academic_years

def get_available_academic_years_noParams():
    """Get list of available academic years starting from 2025-2026, only up to current academic year"""
    current_date = datetime.now()
    current_year = current_date.year
    current_month = current_date.month
    
    # Base year starts from 2026
    base_start_year = 2025
    
    # Determine the current academic year start
    if current_month >= 7:
        current_academic_start_year = current_year
    else:
        current_academic_start_year = current_year - 1
    
    # Ensure we don't go below 2025
    current_academic_start_year = max(current_academic_start_year, base_start_year)
    
    # Generate academic years from 2025-2026 to current academic year only
    # Don't include future years until July arrives
    academic_years = []
    
    for year in range(base_start_year, current_academic_start_year + 1):
        academic_years.append(f"{year}-{year + 1}")
    
    return academic_years

def get_available_academic_years(email, school):
    """Get list of available academic years starting from 2025-2026, only up to current academic year"""
    current_date = datetime.now()
    current_year = current_date.year
    current_month = current_date.month
    
    # Base year starts from 2025
    base_start_year = 2025
    
    # Determine the current academic year start
    if current_month >= 7:
        current_academic_start_year = current_year
    else:
        current_academic_start_year = current_year - 1
    
    # Ensure we don't go below 2025
    current_academic_start_year = max(current_academic_start_year, base_start_year)
    
    # Generate academic years from 2025-2026 to current academic year only
    # Don't include future years until July arrives
    academic_years = []
    
    for year in range(base_start_year, current_academic_start_year + 1):
        academic_years.append(f"{year}-{year + 1}")
    
    return academic_years

def get_available_academic_years_for_user(email, school):
    """Get available academic years for a specific user with data, minimum 2025-2026, only up to current"""
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT DISTINCT academic_Year FROM {table_name} WHERE email = ? ORDER BY academic_Year DESC', (email,))
        years_with_data = [row[0] for row in cursor.fetchall()]
        
        # Filter out years before 2025-2026
        years_with_data = [year for year in years_with_data if year and year >= "2025-2026"]
        
        # Get all possible academic years (starting from 2025-2026, up to current only)
        all_years = get_available_academic_years_noParams()
        
        # Combine and sort (prioritize years with data)
        combined_years = []
        
        # Add years with data first
        for year in years_with_data:
            if year not in combined_years and year in all_years:  # Only include if it's in the allowed range
                combined_years.append(year)
        
        # Add remaining standard years
        for year in all_years:
            if year not in combined_years:
                combined_years.append(year)
        
        return combined_years
    except sqlite3.OperationalError:
        # Table might not exist yet, return standard years from 2025-2026
        return get_available_academic_years_noParams()
    finally:
        conn.close()

@app.route('/forgot_password', methods=['GET', 'POST'])
def forgot_password():
    # Clean up expired tokens
    cleanup_expired_tokens()
    
    if request.method == 'POST':
        email = request.form['email']
        
        if not is_valid_email(email):
            flash('Email must end with @woxsen.edu.in', 'error')
            return redirect('/forgot_password')
        
        # Rate limiting check
        client_ip = request.remote_addr
        current_time = datetime.now()
        
        if client_ip in reset_attempts:
            last_attempt_time, count = reset_attempts[client_ip]
            time_diff = (current_time - last_attempt_time).total_seconds()
            
            # If less than 5 minutes since last attempt and already tried 3 times
            if time_diff < 300 and count >= 3:
                flash('Too many password reset attempts. Please try again later.', 'error')
                return redirect('/forgot_password')
            
            # Reset count if more than 5 minutes have passed
            if time_diff >= 300:
                reset_attempts[client_ip] = (current_time, 1)
            else:
                reset_attempts[client_ip] = (last_attempt_time, count + 1)
        else:
            reset_attempts[client_ip] = (current_time, 1)
        
        # Check if email exists in the database
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        
        # Check in employees table
        cursor.execute('SELECT * FROM employees WHERE email = ?', (email,))
        user = cursor.fetchone()
        
        if not user:
            # Check in deans table
            cursor.execute('SELECT * FROM deans WHERE email = ?', (email,))
            user = cursor.fetchone()
        
        conn.close()
        
        if user:
            # Generate a reset token
            reset_token = secrets.token_urlsafe(32)
            
            # Store the token in the database with an expiration time
            conn = sqlite3.connect('database.db')
            cursor = conn.cursor()
            
            # Delete any existing tokens for this email
            cursor.execute('DELETE FROM password_reset WHERE email = ?', (email,))
            
            # Insert the new token
            cursor.execute('INSERT INTO password_reset (email, token) VALUES (?, ?)', 
                          (email, reset_token))
            
            conn.commit()
            conn.close()
            
            # Send the reset email
            if send_password_reset_email(email, reset_token):
                flash('Password reset instructions have been sent to your email.', 'success')
            else:
                flash('Failed to send reset email. Please try again later.', 'error')
        else:
            # Don't reveal that the email doesn't exist for security reasons
            flash('If your email exists in our system, you will receive password reset instructions.', 'info')
        
        return redirect('/login')
    
    return render_template('forgot_password.html')

@app.route('/reset_password/<token>', methods=['GET', 'POST'])
def reset_password(token):
    # Clean up expired tokens
    cleanup_expired_tokens()
    
    # Verify the token
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    # Check if token exists and is not expired (30 minutes)
    cursor.execute('''
        SELECT email FROM password_reset 
        WHERE token = ? AND datetime(created_at, '+30 minutes') > datetime('now')
    ''', (token,))
    
    result = cursor.fetchone()
    
    if not result:
        conn.close()
        flash('Invalid or expired password reset link. Please request a new one.', 'error')
        return redirect('/forgot_password')
    
    email = result[0]
    
    if request.method == 'POST':
        new_password = request.form['password']
        confirm_password = request.form['confirm_password']
        
        if new_password != confirm_password:
            flash('Passwords do not match.', 'error')
            return render_template('reset_password.html', token=token)
        
        if len(new_password) < 6:
            flash('Password must be at least 6 characters long.', 'error')
            return render_template('reset_password.html', token=token)
        
        try:
            # Update password in employees table
            cursor.execute('UPDATE employees SET password = ? WHERE email = ?', 
                          (new_password, email))
            employee_updated = cursor.rowcount
            
            # Update password in deans table
            cursor.execute('UPDATE deans SET password = ? WHERE email = ?', 
                          (new_password, email))
            dean_updated = cursor.rowcount
            
            # Delete the used token
            cursor.execute('DELETE FROM password_reset WHERE token = ?', (token,))
            
            conn.commit()
            
            if employee_updated > 0 or dean_updated > 0:
                flash('Your password has been reset successfully. You can now log in with your new password.', 'success')
                conn.close()
                return redirect('/login')
            else:
                flash('No account found with this email address.', 'error')
                conn.close()
                return render_template('reset_password.html', token=token)
                
        except Exception as e:
            conn.rollback()
            flash(f'An error occurred: {str(e)}', 'error')
            conn.close()
            return render_template('reset_password.html', token=token)
    
    conn.close()
    return render_template('reset_password.html', token=token)

init_db()

ADMIN_EMAIL = "admin@woxsen.edu.in"
ADMIN_PASSWORD = "admin1234"

def is_valid_email(email):
    return email.endswith('@woxsen.edu.in')

@app.route('/')
def home():
    return render_template('home.html')

@app.route('/signup')
def signup_choice():
    return render_template('signup_choice.html')

@app.route('/admin_login', methods=['GET', 'POST'])
def admin_login():
    if request.method == 'POST':
        email = request.form['email']
        password = request.form['password']

        if email == ADMIN_EMAIL and password == ADMIN_PASSWORD:
            flash('Admin login successful!', 'success')
            session['email'] = email  # Set session variables
            session['school'] = 'Admin_School'
            session['dean_type'] = 'Admin'
            return redirect('/admin_dashboard')  # Redirect to the dashboard

        else:
            flash('Invalid admin credentials, please try again.', 'error')
            return redirect('/admin_login')  # Keep the user on the login page

    return render_template('Admin_Login.html')

def get_student_feedback_data():
    conn = sqlite3.connect('StudentFeedback.db')
    cursor = conn.cursor()
    # Find all student feedback tables
    cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'student_feedback_%'")
    tables = [row[0] for row in cursor.fetchall()]
    feedback = {}
    for table in tables:
        try:
            cursor.execute(f'''
                SELECT faculty_email, school, subject_name, subject_code,
                    (COALESCE(q1,0)+COALESCE(q2,0)+COALESCE(q3,0)+COALESCE(q4,0)+COALESCE(q5,0)+
                     COALESCE(q6,0)+COALESCE(q7,0)+COALESCE(q8,0)+COALESCE(q9,0)+COALESCE(q10,0))/10.0 as avg_rating
                FROM {table}
            ''')
            for row in cursor.fetchall():
                key = (row[0], row[1], row[2], row[3])
                if key not in feedback:
                    feedback[key] = {'faculty_email': row[0], 'school': row[1], 'subject_name': row[2], 'subject_code': row[3], 'total_rating': 0, 'count': 0}
                feedback[key]['total_rating'] += float(row[4])
                feedback[key]['count'] += 1
        except Exception:
            continue
    # Prepare data for dashboard
    data = []
    for v in feedback.values():
        avg_rating = v['total_rating'] / v['count'] if v['count'] else 0
        data.append({
            'faculty_email': v['faculty_email'],
            'school': v['school'],
            'subject_name': v['subject_name'],
            'subject_code': v['subject_code'],
            'avg_rating': avg_rating,
            'count': v['count']
        })
    conn.close()
    return data

@app.route('/admin_dashboard')
def admin_dashboard():
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/admin_login')

    # Get academic year from query parameter
    selected_academic_year = request.args.get('academic_year', get_current_academic_year())
    selected_school = request.args.get('school', 'All')

    # Get reviewer dashboard parameters
    reviewer_academic_year = request.args.get('reviewer_academic_year', get_current_academic_year())
    reviewer_school = request.args.get('reviewer_school', 'All')
    
    # Get reviewed users dashboard parameters
    reviewed_users_academic_year = request.args.get('reviewed_users_academic_year', get_current_academic_year())
    reviewed_users_school = request.args.get('reviewed_users_school', 'All')
    academic_year_self = request.args.get('academic_year', None)
    school_self = request.args.get('school', 'All')
    print(f"Academic Year Self: {academic_year_self}, School Self: {school_self}")
    self_assessment_stats = get_self_assessment_stats(academic_year_self, school_self) 

    gtrmp_faculty_data = get_gtrmp_faculty_data(selected_academic_year, selected_school)
    
    student_feedback_data = get_student_feedback_data()

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    # Fetch all deans
    cursor.execute('SELECT * FROM deans')
    deans = cursor.fetchall()

    # Fetch all employees
    cursor.execute('SELECT * FROM employees')
    employees = cursor.fetchall()

    # Get available academic years
    available_years = get_available_academic_years_noParams()
    current_year = get_current_academic_year()

    # Get reviewer data
    reviewer_data = get_reviewer_dashboard_data()
    reviewer_stats = calculate_reviewer_stats(reviewer_data)
    
    # Get reviewed users data
    reviewed_users_data = get_reviewed_users_dashboard_data()
    reviewed_user_stats = calculate_reviewed_user_stats(reviewed_users_data)

    # Calculate GTRMP data for dashboard
    # gtrmp_faculty_data = []
    
    
    # Process a sample of employees for GTRMP display (limit to 10 for performance)
    sample_employees = employees[:5] if len(employees) > 5 else employees
    sample_deans = deans[:5] if len(deans) > 5 else deans
    
    for employee in sample_employees:
        email = employee[1]
        name = employee[7]
        department = employee[5]  # school
        position = employee[6].title()  # category
        
        scores = calculate_gtrmp_scores(email, department, employee[6])
        
        # Get GTRMP scores for this employee
        gtrmp_scores = get_user_gtrmp_scores(email, department, current_year)
        
        gtrmp_faculty_data.append({
            'name': name,
            'email': email,
            'department': department,
            'position': position,
            'overall_score': gtrmp_scores['overall_score'],
            'teaching_score': gtrmp_scores['teaching_score'],
            'research_score': gtrmp_scores['research_score'],
            'grants_score': gtrmp_scores['grants_score'],
            'media_score': gtrmp_scores['media_score'],
            'policy_score': gtrmp_scores['policy_score'],
            'trgmp_scores': f"{gtrmp_scores['teaching_score']:.1f}-{gtrmp_scores['research_score']:.1f}-{gtrmp_scores['grants_score']:.1f}-{gtrmp_scores['media_score']:.1f}-{gtrmp_scores['policy_score']:.1f}",
            'status': get_gtrmp_status(gtrmp_scores['overall_score'])
            })
    
    for dean in sample_deans:
        email = dean[1]
        name = dean[7]
        department = dean[6]  # school
        position = dean[5]  # dean_type
        
        scores = calculate_gtrmp_scores(email, department, dean[5])
        
        # Get GTRMP scores for this dean
        gtrmp_scores = get_user_gtrmp_scores(email, department, current_year)
        
        gtrmp_faculty_data.append({
            'name': name,
            'email': email,
            'department': department,
            'position': position,
            'overall_score': gtrmp_scores['overall_score'],
            'teaching_score': gtrmp_scores['teaching_score'],
            'research_score': gtrmp_scores['research_score'],
            'grants_score': gtrmp_scores['grants_score'],
            'media_score': gtrmp_scores['media_score'],
            'policy_score': gtrmp_scores['policy_score'],
            'trgmp_scores': f"{gtrmp_scores['teaching_score']:.1f}-{gtrmp_scores['research_score']:.1f}-{gtrmp_scores['grants_score']:.1f}-{gtrmp_scores['media_score']:.1f}-{gtrmp_scores['policy_score']:.1f}",
            'status': get_gtrmp_status(gtrmp_scores['overall_score'])
            })

    conn.close()

    return render_template('Admin_Dashboard.html', deans = deans, 
                                                   employees = employees, 
                                                   gtrmp_faculty_data=gtrmp_faculty_data,
                                                   total_faculty=len(gtrmp_faculty_data),
                                                    current_academic_year=current_year,
                                                    reviewer_data=reviewer_data,
                                                    reviewer_stats=reviewer_stats,
                                                    reviewed_users_data=reviewed_users_data,
                                                    reviewed_user_stats=reviewed_user_stats,
                                                    selected_academic_year=selected_academic_year,
                                                    selected_school=selected_school,
                                                    reviewer_academic_year=reviewer_academic_year,
                                                    reviewer_school=reviewer_school,
                                                    reviewed_users_academic_year=reviewed_users_academic_year,
                                                    reviewed_users_school=reviewed_users_school,
                                                    student_feedback_data=student_feedback_data,
                                                    self_assessment_stats=self_assessment_stats,
                                                    available_academic_years=get_available_academic_years_noParams()
                                                    )


def get_self_assessment_stats(academic_year=None,school=None, month=None):
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'Self_assessment_form%'")
    tables = [row[0] for row in cursor.fetchall()]
    all_forms = []
    for table in tables:
        try:
            cursor.execute(f"SELECT faculty_id, faculty_name, department, course_name, reviewer_email, week_number, year, overall_score, created_at, reviewer_email FROM {table}")
            rows = cursor.fetchall()
            for row in rows:
                # Academic year filter
                if academic_year:
                    start_year, end_year = map(int, academic_year.split('-'))
                    dt = pd.to_datetime(row[8][:10]) if row[8] else None
                    if not dt or not ((dt >= pd.Timestamp(f"{start_year}-07-01")) and (dt <= pd.Timestamp(f"{end_year}-06-30"))):
                        continue
                # Month filter
                if month:
                    dt = pd.to_datetime(row[8][:10]) if row[8] else None
                    if not dt or dt.strftime('%B %Y') != month:
                        continue
                all_forms.append({
                    'faculty_id': row[0],
                    'faculty_name': row[1],
                    'school': row[2],
                    'subject_name': row[3],
                    'academic_year': f"{row[6]-1}-{row[6]}" if row[6] else "",
                    'overall_score': row[7],
                    'created_at': row[8][:10] if row[8] else "",
                    'reviewer_email': row[9],
                })
        except Exception:
            continue
    conn.close()

    # Calculate stats
    total_users = len(set(f['reviewer_email'] for f in all_forms if f.get('reviewer_email')))
    avg_score = round(sum(f['overall_score'] for f in all_forms if f.get('overall_score')) / len(all_forms), 1) if all_forms else 0
    high_performers = sum(1 for f in all_forms if f.get('overall_score', 0) >= 8.0)
    # Monthly breakdown
    monthly_data = {}
    months = set()
    for f in all_forms:
        if f['created_at']:
            month_str = pd.to_datetime(f['created_at']).strftime('%B %Y')
            months.add(month_str)
            monthly_data.setdefault(month_str, []).append(f)
    months = sorted(months, key=lambda x: pd.to_datetime(x))
    return {
        'total_users': total_users,
        'avg_score': avg_score,
        'high_performers': high_performers,
        'monthly_data': monthly_data,
        'months': months,
        'all_forms': all_forms
    }

# def get_all_self_assessment_data():
#     """Collect all self-assessment dashboard data for admin view."""
#     import pandas as pd
#     import sqlite3
#     from datetime import datetime, timedelta

#     conn = sqlite3.connect('reviewer.db')
#     cursor = conn.cursor()
    
#     # Find all self-assessment tables
#     cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'Self_assessment_form%'")
#     tables = [row[0] for row in cursor.fetchall()]
#     data = []
#     for table in tables:
#         try:
#             cursor.execute(f"SELECT faculty_id, faculty_name, department, course_name, reviewer_email, week_number, year, overall_score, created_at FROM {table}")
#             rows = cursor.fetchall()
#             if rows:
#                 df = pd.DataFrame(rows, columns=[
#                     'faculty_id', 'faculty_name', 'department', 'course_name', 'reviewer_email',
#                     'week_number', 'year', 'overall_score', 'created_at'
#                 ])
#                 df['created_at'] = pd.to_datetime(df['created_at'])
#                 # Monthly average (last 30 days)
#                 last_month = df[df['created_at'] >= pd.Timestamp.now() - pd.Timedelta(days=30)]
#                 monthly_avg_score = round(last_month['overall_score'].mean(), 1) if not last_month.empty else '--'
#                 forms_submitted = len(df)
#                 for row in rows:
#                     data.append({
#                         'faculty_id': row[0],
#                         'faculty_name': row[1],
#                         'school': row[2],
#                         'subject_name': row[3],
#                         'academic_year': f"{row[6]-1}-{row[6]}" if row[6] else "",
#                         'weekly_avg_score': row[7],
#                         'monthly_avg_score': monthly_avg_score,
#                         'forms_submitted': forms_submitted,
#                     })
#         except Exception:
#             continue
#     conn.close()
#     return data  

@app.route('/faculty_feedback/<faculty_email>/<school>')
def view_faculty_feedback(faculty_email, school):
    subject_name = request.args.get('subject_name', '')
    subject_code = request.args.get('subject_code', '')
    academic_year = request.args.get('academic_year', get_current_academic_year())
    selected_month = request.args.get('month', '')

    conn = sqlite3.connect('StudentFeedback.db')
    cursor = conn.cursor()
    cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'student_feedback_%'")
    tables = [row[0] for row in cursor.fetchall()]
    feedback_rows = []
    subject_set = set()
    code_set = set()
    month_set = set()
    for table in tables:
        try:
            cursor.execute(f'''
                SELECT * FROM {table} WHERE faculty_email = ? AND school = ?
            ''', (faculty_email, school))
            columns = [desc[0] for desc in cursor.description]
            for row in cursor.fetchall():
                row_dict = dict(zip(columns, row))
                # Collect unique months for dropdown
                if 'month' in row_dict and row_dict['month']:
                    month_set.add(row_dict['month'])
                # Academic year filter (as before)
                if 'month' in row_dict and academic_year:
                    year = int(row_dict['month'].split('-')[0])
                    start_year = int(academic_year.split('-')[0])
                    end_year = int(academic_year.split('-')[1])
                    month_num = int(row_dict['month'].split('-')[1])
                    in_academic_year = (
                        (year == start_year and month_num >= 7) or
                        (year == end_year and month_num <= 6)
                    )
                    if not in_academic_year:
                        continue
                # Month filter
                if selected_month and row_dict.get('month', '') != selected_month:
                    continue
                subject_set.add(row_dict.get('subject_name', ''))
                code_set.add(row_dict.get('subject_code', ''))
                if (not subject_name or row_dict.get('subject_name', '') == subject_name) and \
                   (not subject_code or row_dict.get('subject_code', '') == subject_code):
                    feedback_rows.append(row_dict)
        except Exception:
            continue
    conn.close()

    available_years = get_available_academic_years_noParams()
    month_list = sorted(month_set)  # e.g., ['2025-07', '2025-08', ...]

    return render_template(
        'faculty_feedback_detail.html',
        faculty_email=faculty_email,
        school=school,
        feedback_rows=feedback_rows,
        subject_list=sorted(subject_set),
        code_list=sorted(code_set),
        selected_subject=subject_name,
        selected_code=subject_code,
        selected_academic_year=academic_year,
        available_academic_years=available_years,
        month_list=month_list,
        selected_month=selected_month
    )

def get_gtrmp_faculty_data(academic_year=None, school=None):
    """Get GTRMP faculty data filtered by academic year and optionally by school.
    Deduplicate by email to avoid duplicate rows (employee + dean)."""
    if not academic_year:
        academic_year = get_current_academic_year()

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    # Fetch employees (optionally filtered by school)
    if school and school != 'All':
        cursor.execute('SELECT * FROM employees WHERE school = ?', (school,))
    else:
        cursor.execute('SELECT * FROM employees')
    employees = cursor.fetchall()

    # Fetch deans (optionally filtered by school)
    if school and school != 'All':
        cursor.execute('SELECT * FROM deans WHERE school = ?', (school,))
    else:
        cursor.execute('SELECT * FROM deans')
    deans = cursor.fetchall()

    # Use a dict keyed by normalized email to prevent duplicates
    faculty_map = {}

    def _build_faculty_entry(email, name, department, position):
        if not email:
            return None
        # Ensure we use the requested academic_year when fetching stored scores
        gtrmp_scores = get_user_gtrmp_scores(email, department, academic_year) if email else {
            'overall_score': 0.0, 'teaching_score': 0.0, 'research_score': 0.0,
            'grants_score': 0.0, 'media_score': 0.0, 'policy_score': 0.0
        }
        return {
            'name': name or email,
            'email': email,
            'department': department or '',
            'position': position or '',
            'overall_score': gtrmp_scores.get('overall_score', 0.0),
            'teaching_score': gtrmp_scores.get('teaching_score', 0.0),
            'research_score': gtrmp_scores.get('research_score', 0.0),
            'grants_score': gtrmp_scores.get('grants_score', 0.0),
            'media_score': gtrmp_scores.get('media_score', 0.0),
            'policy_score': gtrmp_scores.get('policy_score', 0.0),
            'trgmp_scores': "{:.1f}-{:.1f}-{:.1f}-{:.1f}-{:.1f}".format(
                gtrmp_scores.get('teaching_score', 0.0),
                gtrmp_scores.get('research_score', 0.0),
                gtrmp_scores.get('grants_score', 0.0),
                gtrmp_scores.get('media_score', 0.0),
                gtrmp_scores.get('policy_score', 0.0)
            ),
            'status': get_gtrmp_status(gtrmp_scores.get('overall_score', 0.0))
        }

    # Process employees first (prefer these if same email exists in deans)
    for employee in employees:
        email = employee[1] if len(employee) > 1 else ''
        if not email:
            continue
        key = email.strip().lower()
        name = employee[7] if len(employee) > 7 and employee[7] else email
        department = employee[5] if len(employee) > 5 else ''
        position = (employee[6].title() if len(employee) > 6 and employee[6] else '')
        entry = _build_faculty_entry(email, name, department, position)
        if entry:
            faculty_map[key] = entry

    # Process deans, but skip if email already present (avoid duplicate)
    for dean in deans:
        email = dean[1] if len(dean) > 1 else ''
        if not email:
            continue
        key = email.strip().lower()
        if key in faculty_map:
            # already added from employees -- skip or merge if you want to combine info
            continue
        name = dean[7] if len(dean) > 7 and dean[7] else email
        department = dean[6] if len(dean) > 6 else ''
        position = dean[5] if len(dean) > 5 else ''
        entry = _build_faculty_entry(email, name, department, position)
        if entry:
            faculty_map[key] = entry

    conn.close()
    # Return deterministic order (e.g., sorted by name)
    faculty_list = sorted(faculty_map.values(), key=lambda x: (x.get('department',''), x.get('name','')))
    print(f"Total unique faculty for GTRMP data: {len(faculty_list)}")
    return faculty_list

def get_reviewer_dashboard_data(academic_year=None, school_filter='All'):
    """Get data for reviewer dashboard filtered by academic year and school"""
    if not academic_year or academic_year == 'All':
        academic_year = None
    
    reviewer_data = []
    
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    # Get all reviewers from both employees and deans tables
    if school_filter == 'All':
        cursor.execute("SELECT email, name, school, category FROM employees WHERE reviewer_status = 'Reviewer'")
        employee_reviewers = cursor.fetchall()
        
        cursor.execute("SELECT email, ADname, school, dean_type FROM deans WHERE reviewer_status = 'Reviewer'")
        dean_reviewers = cursor.fetchall()
    else:
        cursor.execute("SELECT email, name, school, category FROM employees WHERE reviewer_status = 'Reviewer' AND school = ?", (school_filter,))
        employee_reviewers = cursor.fetchall()
        
        cursor.execute("SELECT email, ADname, school, dean_type FROM deans WHERE reviewer_status = 'Reviewer' AND school = ?", (school_filter,))
        dean_reviewers = cursor.fetchall()
    
    conn.close()
    
    # Parse academic year to get date range if provided
    start_date = None
    end_date = None
    if academic_year and academic_year != 'All':
        try:
            start_year, end_year = academic_year.split('-')
            start_date = f"{start_year}-07-01"  # July 1st
            end_date = f"{end_year}-06-30"     # June 30th
        except:
            pass
    
    # Process employee reviewers
    for reviewer in employee_reviewers:
        email, name, school, category = reviewer
        
        # Filter by academic year if specified
        if academic_year and academic_year != 'All':
            if not is_date_in_academic_year(end_date,academic_year):
                continue
        
        assessment_counts = get_reviewer_assessment_counts(email, school, academic_year)
        faculty_count = get_reviewer_faculty_count(email, school)
        
        reviewer_data.append({
            'name': name,
            'email': email,
            'department': school,
            'position': category.title(),
            'weekly_assessments_count': assessment_counts['weekly'],
            'faculty_count': faculty_count
        })
    
    # Process dean reviewers
    for reviewer in dean_reviewers:
        email, name, school, dean_type = reviewer
        
        # Filter by academic year if specified
        if academic_year and academic_year != 'All':
            if not is_date_in_academic_year(end_date, academic_year):
                continue
        
        assessment_counts = get_reviewer_assessment_counts(email, school, academic_year)
        faculty_count = get_reviewer_faculty_count(email, school)
        
        reviewer_data.append({
            'name': name,
            'email': email,
            'department': school,
            'position': dean_type,
            'weekly_assessments_count': assessment_counts['weekly'],
            'faculty_count': faculty_count
        })
    
    return reviewer_data

# Update the reviewed users dashboard data function
def get_reviewed_users_dashboard_data(academic_year=None, school_filter='All'):
    """Get data for reviewed users dashboard filtered by academic year and school"""
    if not academic_year or academic_year == 'All':
        academic_year = None

    reviewed_users_data = []

    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()

    # Get all reviewer tables
    cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'reviewers_review_%'")
    reviewer_tables = cursor.fetchall()

    # Dictionary to group faculty by email
    faculty_dict = {}

    for table_row in reviewer_tables:
        table_name = table_row[0]
        try:
            cursor.execute(f"SELECT DISTINCT faculty_email, name, school, position, employee_id, created_at FROM {table_name}")
            reviewed_faculty = cursor.fetchall()

            # Extract reviewer info from table name
            reviewer_email = extract_reviewer_email_from_table(table_name)
            reviewer_name = get_reviewer_name(reviewer_email)

            for faculty in reviewed_faculty:
                faculty_email, name, school, position, employee_id, created_at = faculty

                if not faculty_email:
                    continue

                if school_filter != 'All' and school != school_filter:
                    continue

                if academic_year and academic_year != 'All':
                    if not is_date_in_academic_year(created_at, academic_year):
                        continue

                # If faculty already exists in dictionary, add reviewer to existing entry
                if faculty_email in faculty_dict:
                    existing_reviewer_emails = [r['reviewer_email'] for r in faculty_dict[faculty_email]['reviewers']]
                    if reviewer_email not in existing_reviewer_emails:
                        faculty_dict[faculty_email]['reviewers'].append({
                            'reviewer_name': reviewer_name,
                            'reviewer_email': reviewer_email
                        })
                else:
                    faculty_dict[faculty_email] = {
                        'name': name,
                        'email': faculty_email,
                        'department': school,
                        'position': position,
                        'employee_id': employee_id,
                        'reviewers': [{
                            'reviewer_name': reviewer_name,
                            'reviewer_email': reviewer_email
                        }]
                    }

        except sqlite3.OperationalError:
            continue

    # Now, for each faculty, calculate weekly/monthly avg scores and counts
    for faculty_email, faculty_info in faculty_dict.items():
        # Default values
        weekly_scores = []
        monthly_scores = []
        weekly_count = 0
        monthly_count = 0

        # For each reviewer, try to get their review tables for this faculty
        for reviewer in faculty_info['reviewers']:
            reviewer_email = reviewer['reviewer_email']
            reviewer_school = faculty_info['department']

            # Weekly assessments
            weekly_table = f'reviewer_reviewed_form_{reviewer_email.replace("@", "_").replace(".", "_")}_{school.replace(" ", "_")}'
            try:
                if academic_year and academic_year != 'All':
                    # Filter by academic year using created_at
                    cursor.execute(f"SELECT overall_score, created_at FROM {weekly_table} WHERE employee_id = ?",
                                   (faculty_info['employee_id'],))
                    for row in cursor.fetchall():
                        score, created_at = row
                        if is_date_in_academic_year(created_at, academic_year):
                            if score is not None:
                                weekly_scores.append(score)
                                weekly_count += 1
                else:
                    cursor.execute(f"SELECT overall_score FROM {weekly_table} WHERE employee_id = ?", (faculty_info['employee_id'],))
                    for row in cursor.fetchall():
                        score = row[0]
                        if score is not None:
                            weekly_scores.append(score)
                            weekly_count += 1
            except Exception:
                pass

        # Calculate averages
        faculty_info['weekly_avg_score'] = round(sum(weekly_scores) / weekly_count, 1) if weekly_count else 0.0
        faculty_info['weekly_assessments_count'] = weekly_count

    reviewed_users_data = list(faculty_dict.values())

    conn.close()
    return reviewed_users_data


# Add helper function to check if date is in academic year
def is_date_in_academic_year(date_string, academic_year):
    """Check if a date falls within the specified academic year"""
    if not date_string or not academic_year or academic_year == 'All':
        return True
    
    try:
        from datetime import datetime
        date = datetime.strptime(date_string, '%Y-%m-%d %H:%M:%S')
        start_year, end_year = academic_year.split('-')
        
        # Academic year runs from July 1st to June 30th
        academic_start = datetime.strptime(f"{start_year}-07-01", '%Y-%m-%d')
        academic_end = datetime.strptime(f"{end_year}-06-30", '%Y-%m-%d')
        
        return academic_start <= date <= academic_end
    except:
        return True  # Show the row if there's an error parsing


def extract_reviewer_email_from_table(table_name):
    """Extract reviewer email from table name pattern"""
    try:
        # Table name pattern: reviewers_review_{email}_{school}
        parts = table_name.split('_')
        if len(parts) >= 3 and parts[0] == 'reviewers' and parts[1] == 'review':
            # Find the email part (everything after 'reviewers_review_' until the last underscore)
            email_parts = parts[2:-1]  # Exclude 'reviewers', 'review', and school
            email = '_'.join(email_parts)
            # Convert back to email format
            email = email.replace('_at_', '@').replace('_dot_', '.')
            return email
    except Exception as e:
        print(f"Error extracting reviewer email from table name: {e}")
    return None

def get_reviewer_name(reviewer_email):
    """Get reviewer name from database"""
    if not reviewer_email:
        return "Unknown Reviewer"
    
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    try:
        # Check employees table first
        cursor.execute('SELECT name FROM employees WHERE email = ?', (reviewer_email,))
        employee = cursor.fetchone()
        
        if employee:
            return employee[0]
        
        # Check deans table
        cursor.execute('SELECT ADname FROM deans WHERE email = ?', (reviewer_email,))
        dean = cursor.fetchone()
        
        if dean:
            return dean[0]
        
        # Fallback to email prefix
        return reviewer_email.split('@')[0].title()
        
    except Exception as e:
        print(f"Error getting reviewer name: {e}")
        return "Unknown Reviewer"
    finally:
        conn.close()

def get_reviewer_assessment_counts(email, school, academic_year=None):
    """Get assessment counts for a reviewer filtered by academic year"""
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    weekly_table = f'reviewer_reviewed_form_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    weekly_count = 0
    
    # Parse academic year to get date range
    start_date = None
    end_date = None
    if academic_year and academic_year != 'All':
        try:
            start_year, end_year = academic_year.split('-')
            start_date = f"{start_year}-07-01"  # July 1st
            end_date = f"{end_year}-06-30"     # June 30th
        except:
            pass
    
    try:
        if start_date and end_date:
            cursor.execute(f"SELECT COUNT(*) FROM {weekly_table} WHERE created_at BETWEEN ? AND ?", (start_date, end_date))
        else:
            cursor.execute(f"SELECT COUNT(*) FROM {weekly_table}")
        weekly_count = cursor.fetchone()[0]
    except sqlite3.OperationalError:
        pass
    
    conn.close()
    return {'weekly': weekly_count}

def get_reviewer_faculty_count(email, school):
    """Get number of faculty members under review by a reviewer"""
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    table_name = f'reviewers_review_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f"SELECT COUNT(DISTINCT faculty_email) FROM {table_name}")
        count = cursor.fetchone()[0]
    except sqlite3.OperationalError:
        count = 0
    
    conn.close()
    return count

def calculate_reviewer_stats(reviewer_data):
    """Calculate statistics for reviewer dashboard"""
    if not reviewer_data:
        return {
            'total_reviewers': 0,
            'total_weekly_assessments': 0,
            'total_faculty_under_review': 0
        }
    
    return {
        'total_reviewers': len(reviewer_data),
        'total_weekly_assessments': sum(r['weekly_assessments_count'] for r in reviewer_data),
        'total_faculty_under_review': sum(r['faculty_count'] for r in reviewer_data)
    }

def calculate_reviewed_user_stats(reviewed_users_data):
    """Calculate statistics for reviewed users dashboard"""
    if not reviewed_users_data:
        return {
            'total_reviewed_users': 0,
            'avg_weekly_score': 0,
            'high_performers': 0
        }
    
    weekly_scores = [u['weekly_avg_score'] for u in reviewed_users_data if u['weekly_avg_score'] > 0]
    
    high_performers = sum(1 for u in reviewed_users_data 
                         if (u['weekly_avg_score']) / 2 >= 8.0)
    
    return {
        'total_reviewed_users': len(reviewed_users_data),
        'avg_weekly_score': sum(weekly_scores) / len(weekly_scores) if weekly_scores else 0,
        'high_performers': high_performers
    }

def get_user_gtrmp_scores(email, school, academic_year):
    """Get GTRMP scores for a specific user and academic year.
    Falls back to live calculation from approved activities when stored scores are missing."""
    table_name = f'gtrmp_scores_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    try:
        cursor.execute(f'''
            SELECT overall_score, grants_score, teaching_score, research_score, 
                   media_score, policy_score
            FROM {table_name} 
            WHERE email = ? AND school = ? AND academic_year = ?
            ORDER BY updated_at DESC 
            LIMIT 1
        ''', (email, school, academic_year))
        
        result = cursor.fetchone()
        
        if result:
            return {
                'overall_score': result[0] or 0.0,
                'grants_score': result[1] or 0.0,
                'teaching_score': result[2] or 0.0,
                'research_score': result[3] or 0.0,
                'media_score': result[4] or 0.0,
                'policy_score': result[5] or 0.0
            }
        else:
            # No saved row for this academic year — compute on-the-fly from approved activities
            print(f"No saved GTRMP row for {email} / {school} / {academic_year} — computing live fallback.")
            live_scores = calculate_gtrmp_scores(email, school, None)
            # calculate_gtrmp_scores returns keys: teaching, research, grants, media, policy, overall
            return {
                'overall_score': live_scores.get('overall', 0.0),
                'grants_score': live_scores.get('grants', 0.0),
                'teaching_score': live_scores.get('teaching', 0.0),
                'research_score': live_scores.get('research', 0.0),
                'media_score': live_scores.get('media', 0.0),
                'policy_score': live_scores.get('policy', 0.0)
            }
    except sqlite3.OperationalError:
        # Table doesn't exist or other DB error — fallback to live calculation
        print(f"GTRMP table {table_name} missing or DB error — computing live fallback for {email} / {school}.")
        live_scores = calculate_gtrmp_scores(email, school, None)
        return {
            'overall_score': live_scores.get('overall', 0.0),
            'grants_score': live_scores.get('grants', 0.0),
            'teaching_score': live_scores.get('teaching', 0.0),
            'research_score': live_scores.get('research', 0.0),
            'media_score': live_scores.get('media', 0.0),
            'policy_score': live_scores.get('policy', 0.0)
        }
    finally:
        conn.close()

def get_gtrmp_status(overall_score):
    """Get status based on overall GTRMP score"""
    if overall_score >= 8.5:
        return "Exceptional Leader"
    elif overall_score >= 7.5:
        return "Distinguished Scholar"
    elif overall_score >= 6.0:
        return "Proficient Academic"
    elif overall_score >= 4.0:
        return "Developing Excellence"
    else:
        return "Emerging Scholar"

@app.route('/admin/download_gtrmp_reports/<school>')
def download_gtrmp_reports(school):
    """Download GTRMP reports for a specific school or all schools"""
    try:
        import pandas as pd
        import io
        from flask import send_file

        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()

        # Fetch all deans
        cursor.execute('SELECT * FROM deans')
        deans = cursor.fetchall()

        # Fetch all employees
        cursor.execute('SELECT * FROM employees')
        employees = cursor.fetchall()
        # Calculate GTRMP data for dashboard
        gtrmp_faculty_data = []
        
        # Process a sample of employees for GTRMP display (limit to 10 for performance)
        sample_employees = employees[:5] if len(employees) > 5 else employees
        sample_deans = deans[:5] if len(deans) > 5 else deans
        
        for employee in sample_employees:
            email = employee[1]
            name = employee[7]
            department = employee[5]  # school
            position = employee[6].title()  # category
            
            scores = calculate_gtrmp_scores(email, department, employee[6])
            
            gtrmp_faculty_data.append({
                'name': name,
                'email': email,
                'department': department,
                'position': position,
                'overall_score': scores['overall'],
                'trgmp_scores': f"{scores['teaching']}-{scores['research']}-{scores['grants']}-{scores['media']}-{scores['policy']}",
                'status': 'Excellent' if scores['overall'] >= 7.0 else 'Good' if scores['overall'] >= 5.0 else 'Needs Improvement'
            })
        
        for dean in sample_deans:
            email = dean[1]
            name = dean[7]
            department = dean[6]  # school
            position = dean[5]  # dean_type
            
            scores = calculate_gtrmp_scores(email, department, dean[5])
            
            gtrmp_faculty_data.append({
                'name': name,
                'email': email,
                'department': department,
                'position': position,
                'overall_score': scores['overall'],
                'trgmp_scores': f"{scores['teaching']}-{scores['research']}-{scores['grants']}-{scores['media']}-{scores['policy']}",
                'status': 'Excellent' if scores['overall'] >= 7.0 else 'Good' if scores['overall'] >= 5.0 else 'Needs Improvement'
            })
        
        # Filter faculty data based on school
        if school == 'All':
            filtered_data = gtrmp_faculty_data  # Use your existing data
            filename = 'All_Schools_GTRMP_Report.xlsx'
        else:
            filtered_data = [faculty for faculty in gtrmp_faculty_data if faculty.get('department') == school]
            filename = f'{school}_GTRMP_Report.xlsx'
        
        # Create DataFrame
        df_data = []
        for faculty in filtered_data:
            df_data.append({
                'Name': faculty.get('name', ''),
                'Email': faculty.get('email', ''),
                'Department': faculty.get('department', ''),
                'Position': faculty.get('position', ''),
                'Overall Score': faculty.get('overall_score', 0),
                'T-R-G-M-P Scores': faculty.get('trgmp_scores', ''),
                'Status': faculty.get('status', ''),
                'Teaching Score': faculty.get('teaching_score', 0),
                'Research Score': faculty.get('research_score', 0),
                'Governance Score': faculty.get('governance_score', 0),
                'Management Score': faculty.get('management_score', 0),
                'Professional Score': faculty.get('professional_score', 0)
            })
        
        df = pd.DataFrame(df_data)
        
        # Create Excel file in memory
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='GTRMP Report', index=False)
            
            # Add summary sheet
            summary_data = {
                'Metric': ['Total Faculty', 'Average Score', 'High Performers (≥7.0)', 'Need Support (<4.0)'],
                'Value': [
                    len(filtered_data),
                    round(sum(f.get('overall_score', 0) for f in filtered_data) / len(filtered_data), 2) if filtered_data else 0,
                    len([f for f in filtered_data if f.get('overall_score', 0) >= 7.0]),
                    len([f for f in filtered_data if f.get('overall_score', 0) < 4.0])
                ]
            }
            summary_df = pd.DataFrame(summary_data)
            summary_df.to_excel(writer, sheet_name='Summary', index=False)
        
        output.seek(0)
        conn.close()
        return send_file(
            output,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
            as_attachment=True,
            download_name=filename
        )
        
    except Exception as e:
        flash(f'Error generating GTRMP report: {str(e)}', 'error')
        return redirect(url_for('admin_dashboard'))


def check_weekly_assessment_completed(reviewer_email, reviewer_school, faculty_id):
    """Check if weekly assessment is completed for a faculty member"""
    try:
        conn = sqlite3.connect('reviewer.db')
        cursor = conn.cursor()
        table_name = f'reviewer_reviewed_form_{reviewer_email.replace("@", "_").replace(".", "_")}_{reviewer_school}'
        cursor.execute(f'''
            SELECT COUNT(*) FROM {table_name} 
        ''')
        count = cursor.fetchone()[0]
        conn.close()
        return count > 0
    except:
        return False

def check_monthly_assessment_completed(reviewer_email, reviewer_school, faculty_id):
    """Check if monthly assessment is completed for a faculty member"""
    try:
        conn = sqlite3.connect('reviewer.db')
        cursor = conn.cursor()
        table_name = f'monthly_assessments_reviewer_{reviewer_email.replace("@", "_").replace(".", "_")}_{reviewer_school}'
        cursor.execute(f'''
            SELECT COUNT(*) FROM {table_name} 
            WHERE reviewer_email = ? AND reviewer_school = ? AND faculty_id = ?
        ''', (reviewer_email, reviewer_school, faculty_id))
        
        count = cursor.fetchone()[0]
        conn.close()
        return count > 0
    except:
        return False
    
def calculate_gtrmp_scores(email, school, category):
    """Calculate GTRMP scores for a faculty member"""
    try:
        # Get approved activities
        conn = sqlite3.connect('Activitystatus.db')
        cursor = conn.cursor()
        
        table_name_approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        try:
            cursor.execute(f'SELECT * FROM {table_name_approved} WHERE email = ?', (email,))
            approved = cursor.fetchall()
        except sqlite3.OperationalError:
            approved = []
        
        conn.close()
        
        # Calculate scores for each GTRMP component
        teaching_score = 0
        research_score = 0
        grants_score = 0
        media_score = 0
        policy_score = 0
        
        for activity in approved:
            category_name = activity[5] if len(activity) > 5 else ''
            points = activity[6] if len(activity) > 6 and activity[6] else 0
            
            # Teaching
            if category_name == 'Teaching':
                teaching_score += points
            
            # Research
            elif category_name == 'Research':
                research_score += points
            
            # Grants (from Government Funding or similar)
            elif 'funding' in category_name.lower() or 'grant' in category_name.lower():
                grants_score += points
            
            # Media (if you have media activities)
            elif 'media' in category_name.lower():
                media_score += points
            
            # Policy (if you have policy activities)
            elif 'policy' in category_name.lower():
                policy_score += points
        
        # Normalize scores to 0-10 scale
        def normalize_score(score, max_expected=1000):
            return min(10.0, round((score / max_expected) * 10, 1))
        
        teaching_normalized = normalize_score(teaching_score)
        research_normalized = normalize_score(research_score)
        grants_normalized = normalize_score(grants_score)
        media_normalized = normalize_score(media_score)
        policy_normalized = normalize_score(policy_score)
        
        overall_score = round((teaching_normalized + research_normalized + grants_normalized + media_normalized + policy_normalized) / 5, 1)
        
        return {
            'teaching': teaching_normalized,
            'research': research_normalized,
            'grants': grants_normalized,
            'media': media_normalized,
            'policy': policy_normalized,
            'overall': overall_score
        }
        
    except Exception as e:
        print(f"Error calculating GTRMP scores: {e}")
        return {
            'teaching': 0,
            'research': 0,
            'grants': 0,
            'media': 0,
            'policy': 0,
            'overall': 0
        }

@app.route('/download_individual_excel/<email>/<school>/<category>/<academic_year>')
def download_individual_excel(email, school, category, academic_year):
    try:
        import csv
        from io import StringIO
        if academic_year < "2025-2026":
            flash('Academic year data is only available from 2025-2026 onwards.', 'error')
            return redirect(url_for('admin_dashboard'))
        
        available_years = get_available_academic_years_noParams()
        if academic_year not in available_years:
            flash('Academic year is not yet available. Data is only available up to the current academic year.', 'error')
            return redirect(url_for('admin_dashboard'))
        # Get user details
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        
        if category in ['Dean', 'Vice Dean']:
            cursor.execute("SELECT * FROM deans WHERE email = ? AND school = ?", (email, school))
            user_data = cursor.fetchone()
            user_name = user_data[7] if user_data else "Unknown"  # ADname field
            user_id = user_data[4] if user_data else "Unknown"  # employee_id
            date_of_joining = user_data[3] if user_data else "Unknown"
        else:
            cursor.execute("SELECT * FROM employees WHERE email = ? AND school = ?", (email, school))
            user_data = cursor.fetchone()
            user_name = user_data[7] if user_data else "Unknown"  # name field
            user_id = user_data[4] if user_data else "Unknown"  # employee_id
            date_of_joining = user_data[3] if user_data else "Unknown"
        
        # Get current academic year
        # current_year = get_current_academic_year()
        
        # Get activities for current academic year
        table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        try:
            cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? AND academic_Year = ? ORDER BY submit_date DESC',
                          (email, academic_year))
            activities = cursor.fetchall()
        except sqlite3.OperationalError:
            activities = []
        
        conn.close()
        
        # Get activity IDs
        activity_ids = [str(activity[0]) for activity in activities]
        
        # Get approved activities
        conn = sqlite3.connect('Activitystatus.db')
        cursor = conn.cursor()
        
        table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        approved = []
        if activity_ids:
            placeholders = ','.join(['?'] * len(activity_ids))
            try:
                cursor.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ? AND activity_id IN ({placeholders})',
                              [email] + activity_ids)
                approved = cursor.fetchall()
            except sqlite3.OperationalError:
                pass
        
        conn.close()
        
        # Calculate total points
        total_points = sum(row[6] for row in approved if row[6] is not None)
        
        # Create CSV content
        output = StringIO()
        writer = csv.writer(output)
        
        # Write header (same format as school reports)
        writer.writerow(['Woxsen University - KRA Points Report'])
        writer.writerow(['Email', email])
        writer.writerow(['Name', user_name])
        writer.writerow(['Employee ID', user_id])
        writer.writerow(['School', school])
        writer.writerow(['Category/Role', category])
        writer.writerow(['Date of Joining', date_of_joining])
        writer.writerow(['Generated On', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
        writer.writerow([])
        
        # Write summary (same format as school reports)
        writer.writerow(['Academic Year', academic_year])
        writer.writerow(['Total Activities', len(activities)])
        writer.writerow(['Approved Activities', len(approved)])
        writer.writerow(['Total Points', total_points])
        writer.writerow([])
        
        # Calculate points by category based on employee type (same logic as school reports)
        if category.lower() == 'teaching' or category in ['Dean', 'Vice Dean']:
            # Calculate points by category for teaching staff/deans
            teaching_points = sum(a[6] for a in approved if a[5] == 'Teaching' and a[6] is not None)
            research_points = sum(a[6] for a in approved if a[5] == 'Research' and a[6] is not None)
            admin_points = sum(a[6] for a in approved if a[5] == 'Administration' and a[6] is not None)
            executive_points = sum(a[6] for a in approved if a[5] == 'Executive Education & Consulting' and a[6] is not None)
            ers_points = sum(a[6] for a in approved if a[5] == 'ERS' and a[6] is not None)
            
            # Write KRA summary (same format as school reports)
            writer.writerow(['KRA Points Summary'])
            writer.writerow(['Teaching', teaching_points])
            writer.writerow(['Research', research_points])
            writer.writerow(['Administration', admin_points])
            writer.writerow(['Executive Education & Consulting', executive_points])
            writer.writerow(['ERS', ers_points])
            writer.writerow([])  # Empty row for spacing
            writer.writerow(['Total Points', total_points])
            writer.writerow([])
        else:  # non-teaching
            # Calculate points by category for non-teaching staff
            projects_points = sum(a[6] for a in approved if a[5] == 'Projects' and a[6] is not None)
            patents_points = sum(a[6] for a in approved if a[5] == 'Patents' and a[6] is not None)
            admin_points = sum(a[6] for a in approved if a[5] == 'Administration (AI Research Centre)' and a[6] is not None)
            
            # Write KRA summary (same format as school reports)
            writer.writerow(['KRA Points Summary'])
            writer.writerow(['Projects', projects_points])
            writer.writerow(['Patents', patents_points])
            writer.writerow(['Administration (AI Research Centre)', admin_points])
            writer.writerow([])  # Empty row for spacing
            writer.writerow(['Total Points', total_points])
            writer.writerow([])
        
        # Group activities by month (same logic as school reports)
        activities_by_month = {}
        for activity in activities:
            submit_date = activity[17]  # submit_date field
            if submit_date:
                try:
                    # Parse the date string to a datetime object
                    date_obj = datetime.strptime(submit_date, '%Y-%m-%d')
                    month_year = date_obj.strftime('%B %Y')  # Format: "January 2023"
                    
                    if month_year not in activities_by_month:
                        activities_by_month[month_year] = []
                    
                    activities_by_month[month_year].append(activity)
                except (ValueError, TypeError):
                    # If date parsing fails, add to "Unknown Date" category
                    if "Unknown Date" not in activities_by_month:
                        activities_by_month["Unknown Date"] = []
                    activities_by_month["Unknown Date"].append(activity)
            else:
                # If no submission date, add to "Unknown Date" category
                if "Unknown Date" not in activities_by_month:
                    activities_by_month["Unknown Date"] = []
                activities_by_month["Unknown Date"].append(activity)
        
        # Sort months chronologically (same logic as school reports)
        sorted_months = sorted(
            [m for m in activities_by_month.keys() if m != "Unknown Date"],
            key=lambda x: datetime.strptime(x, '%B %Y'),
            reverse=True  # Most recent first
        )
        
        # Add "Unknown Date" at the end if it exists
        if "Unknown Date" in activities_by_month:
            sorted_months.append("Unknown Date")
        
        # Write activity details by month (same format as school reports)
        writer.writerow(['Activity Details'])
        
        for month in sorted_months:
            writer.writerow([f'Month: {month}'])
            writer.writerow(['ID', 'Title', 'Category', 'Subcategory', 'Points', 'Status', 'Submission Date'])
            
            for activity in activities_by_month[month]:
                activity_id = activity[0]
                title = activity[10]  # title field
                category_name = activity[5]  # category field
                subcategory = activity[6] if activity[6] else 'N/A'  # subcategory field
                
                # Find approval status and points (same logic as school reports)
                status = 'Submitted'
                points = activity[15]  # Default points
                
                for approval in approved:
                    if approval[2] == activity_id:  # activity_id field in approved table
                        status = 'Approved'
                        points = approval[6]  # approved points
                        break
                
                submit_date = activity[17] if activity[17] else 'N/A'  # submit_date field
                
                writer.writerow([activity_id, title, category_name, subcategory, points, status, submit_date])
            
            writer.writerow([])  # Empty row for spacing between months
        
        # Create response
        output.seek(0)
        safe_name = user_name.replace(' ', '').replace('@', '_').replace('.', '_')
        filename = f'KRA_Individual_Report_{safe_name}{school}{category.replace(" ", "_")}.csv'
        
        response = make_response(output.getvalue())
        response.headers['Content-Type'] = 'text/csv'
        response.headers['Content-Disposition'] = f'attachment; filename={filename}'
        
        return response
        
    except Exception as e:
        flash(f'Error generating individual report: {str(e)}', 'error')
        return redirect(url_for('admin_dashboard'))

# Add this new route to your Flask application
@app.route('/admin/download_school_reports/<school>/<academic_year>')
def download_school_reports(school, academic_year):
    if 'email' not in session or session.get('dean_type') != 'Admin':
        flash('You must be logged in as an admin to access this feature.', 'error')
        return redirect('/admin_login')

    # Validate academic year
    if academic_year < "2025-2026":
        flash('Academic year data is only available from 2025-2026 onwards.', 'error')
        return redirect(url_for('admin_dashboard'))
    
    # Create an in-memory file to store the ZIP
    memory_file = io.BytesIO()
    
    # Create a ZIP file
    with zipfile.ZipFile(memory_file, 'w', zipfile.ZIP_DEFLATED) as zf:
        # Get all employees and deans from the specified school
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        
        if school == "All":
            cursor.execute('SELECT * FROM employees')
            employees = cursor.fetchall()
            cursor.execute('SELECT * FROM deans')
            deans = cursor.fetchall()
        else:
            cursor.execute('SELECT * FROM employees WHERE school = ?', (school,))
            employees = cursor.fetchall()
            cursor.execute('SELECT * FROM deans WHERE school = ?', (school,))
            deans = cursor.fetchall()
        
        conn.close()
        
        # Process employees
        for employee in employees:
            email = employee[1]
            category = employee[6]  # teaching or non-teaching
            
            # Generate report for each employee for the specified academic year
            report_content = generate_employee_report(email, school, category, academic_year)
            
            # Add report to ZIP file
            safe_email = email.replace('@', 'at').replace('.', 'dot')
            filename = f"{safe_email}{category}_report{academic_year}.csv"
            zf.writestr(filename, report_content)
        
        # Process deans
        for dean in deans:
            email = dean[1]
            dean_type = dean[5]  # Dean or Vice Dean
            
            # Generate report for each dean for the specified academic year
            report_content = generate_dean_report(email, school, dean_type, academic_year)
            
            # Add report to ZIP file
            safe_email = email.replace('@', 'at').replace('.', 'dot')
            filename = f"{safe_email}{dean_type.replace(' ', '')}report{academic_year}.csv"
            zf.writestr(filename, report_content)
    
    # Reset file pointer
    memory_file.seek(0)
    
    # Create timestamp for filename
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    
    # Return the ZIP file as a download
    return send_file(
        memory_file,
        as_attachment=True,
        download_name=f"{school}reports{academic_year}_{timestamp}.zip",
        mimetype='application/zip'
    )

def generate_employee_report(email, school, category, academic_year):
    """Generate a CSV report for an employee"""
    output = io.StringIO()
    
    # Create CSV writer
    writer = csv.writer(output)
    
    # Write header
    writer.writerow(['Woxsen University - KRA Points Report'])
    writer.writerow(['Email', email])
    writer.writerow(['School', school])
    writer.writerow(['Category', category])
    writer.writerow(['Academic Year', academic_year])
    writer.writerow(['Generated On', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
    writer.writerow([])
    
    # Get current academic year
    # current_year = academic_year()
    
    # Get activities
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    print(f"Fetching activities from table: {table_name}")
    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? AND academic_Year = ? ORDER BY submit_date DESC',
                      (email, academic_year))
        activities = cursor.fetchall()
    except sqlite3.OperationalError:
        activities = []
    
    conn.close()
    
    # Get activity IDs
    activity_ids = [str(activity[0]) for activity in activities]
    
    # Get approved activities
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    print(f"Fetching approved activities from table: {table_name_Approved}")
    approved = []
    if activity_ids:
        placeholders = ','.join(['?'] * len(activity_ids))
        try:
            cursor.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ? AND activity_id IN ({placeholders})',
                          [email] + activity_ids)
            approved = cursor.fetchall()
        except sqlite3.OperationalError:
            pass
    
    conn.close()
    
    # Calculate total points
    total_points = sum(row[6] for row in approved if row[6] is not None)
    
    # Write summary
    writer.writerow(['Academic Year', academic_year])
    writer.writerow(['Total Activities', len(activities)])
    writer.writerow(['Approved Activities', len(approved)])
    writer.writerow(['Total Points', total_points])
    writer.writerow([])
    
    # Calculate points by category based on employee type
    if category.lower() == 'teaching':
        # Calculate points by category for teaching staff
        teaching_points = sum(a[6] for a in approved if a[5] == 'Teaching' and a[6] is not None)
        research_points = sum(a[6] for a in approved if a[5] == 'Research' and a[6] is not None)
        admin_points = sum(a[6] for a in approved if a[5] == 'Administration' and a[6] is not None)
        executive_points = sum(a[6] for a in approved if a[5] == 'Executive Education & Consulting' and a[6] is not None)
        ers_points = sum(a[6] for a in approved if a[5] == 'ERS' and a[6] is not None)
        
        # Write KRA summary
        writer.writerow(['KRA Points Summary'])
        writer.writerow(['Teaching', teaching_points])
        writer.writerow(['Research', research_points])
        writer.writerow(['Administration', admin_points])
        writer.writerow(['Executive Education & Consulting', executive_points])
        writer.writerow(['ERS', ers_points])
        writer.writerow([])  # Empty row for spacing
        writer.writerow(['Total Points', total_points])
        writer.writerow([])
    else:  # non-teaching
        # Calculate points by category for non-teaching staff
        projects_points = sum(a[6] for a in approved if a[5] == 'Projects' and a[6] is not None)
        patents_points = sum(a[6] for a in approved if a[5] == 'Patents' and a[6] is not None)
        admin_points = sum(a[6] for a in approved if a[5] == 'Administration (AI Research Centre)' and a[6] is not None)
        
        # Write KRA summary
        writer.writerow(['KRA Points Summary'])
        writer.writerow(['Projects', projects_points])
        writer.writerow(['Patents', patents_points])
        writer.writerow(['Administration (AI Research Centre)', admin_points])
        writer.writerow([])  # Empty row for spacing
        writer.writerow(['Total Points', total_points])
        writer.writerow([])
    
    # Group activities by month
    activities_by_month = {}
    for activity in activities:
        submit_date = activity[17]
        if submit_date:
            try:
                # Parse the date string to a datetime object
                date_obj = datetime.strptime(submit_date, '%Y-%m-%d')
                month_year = date_obj.strftime('%B %Y')  # Format: "January 2023"
                
                if month_year not in activities_by_month:
                    activities_by_month[month_year] = []
                
                activities_by_month[month_year].append(activity)
            except (ValueError, TypeError):
                # If date parsing fails, add to "Unknown Date" category
                if "Unknown Date" not in activities_by_month:
                    activities_by_month["Unknown Date"] = []
                activities_by_month["Unknown Date"].append(activity)
        else:
            # If no submission date, add to "Unknown Date" category
            if "Unknown Date" not in activities_by_month:
                activities_by_month["Unknown Date"] = []
            activities_by_month["Unknown Date"].append(activity)
    
    # Sort months chronologically
    sorted_months = sorted(
        [m for m in activities_by_month.keys() if m != "Unknown Date"],
        key=lambda x: datetime.strptime(x, '%B %Y'),
        reverse=True  # Most recent first
    )
    
    # Add "Unknown Date" at the end if it exists
    if "Unknown Date" in activities_by_month:
        sorted_months.append("Unknown Date")
    
    # Write activity details by month
    writer.writerow(['Activity Details'])
    
    for month in sorted_months:
        writer.writerow([f'Month: {month}'])
        writer.writerow(['ID', 'Title', 'Category', 'Subcategory', 'Points', 'Status', 'Submission Date'])
        
        for activity in activities_by_month[month]:
            activity_id = activity[0]
            title = activity[10]
            category = activity[5]
            subcategory = activity[6] if activity[6] else 'N/A'
            
            # Find approval status and points
            status = 'Submitted'
            points = activity[15]  # Default points
            
            for approval in approved:
                if approval[2] == activity_id:
                    status = 'Approved'
                    points = approval[6]
                    break
            
            submit_date = activity[17] if activity[17] else 'N/A'
            
            writer.writerow([activity_id, title, category, subcategory, points, status, submit_date])
        
        writer.writerow([])  # Empty row for spacing between months
    
    return output.getvalue()

def generate_dean_report(email, school, dean_type, academic_year):
    """Generate a CSV report for a dean or associate dean"""
    output = io.StringIO()
    
    # Create CSV writer
    writer = csv.writer(output)
    
    # Write header
    writer.writerow(['Woxsen University - KRA Points Report'])
    writer.writerow(['Email', email])
    writer.writerow(['School', school])
    writer.writerow(['Role', dean_type])
    writer.writerow(['Academic Year', academic_year])
    writer.writerow(['Generated On', datetime.now().strftime('%Y-%m-%d %H:%M:%S')])
    writer.writerow([])
    
    # Get current academic year
    # current_year = academic_year()
    
    # Get activities
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? AND academic_Year = ? ORDER BY submit_date DESC',
                      (email, academic_year))
        activities = cursor.fetchall()
    except sqlite3.OperationalError:
        activities = []
    
    conn.close()
    
    # Get activity IDs
    activity_ids = [str(activity[0]) for activity in activities]
    
    # Get approved activities
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    approved = []
    if activity_ids:
        placeholders = ','.join(['?'] * len(activity_ids))
        try:
            cursor.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ? AND activity_id IN ({placeholders})',
                          [email] + activity_ids)
            approved = cursor.fetchall()
        except sqlite3.OperationalError:
            pass
    
    conn.close()
    
    # Calculate total points
    total_points = sum(row[6] for row in approved if row[6] is not None)
    
    # Write summary
    writer.writerow(['Academic Year', academic_year])
    writer.writerow(['Total Activities', len(activities)])
    writer.writerow(['Approved Activities', len(approved)])
    writer.writerow(['Total Points', total_points])
    writer.writerow([])
    
    # Calculate points by category for deans (assuming they follow teaching categories)
    teaching_points = sum(a[6] for a in approved if a[5] == 'Teaching' and a[6] is not None)
    research_points = sum(a[6] for a in approved if a[5] == 'Research' and a[6] is not None)
    admin_points = sum(a[6] for a in approved if a[5] == 'Administration' and a[6] is not None)
    executive_points = sum(a[6] for a in approved if a[5] == 'Executive Education & Consulting' and a[6] is not None)
    ers_points = sum(a[6] for a in approved if a[5] == 'ERS' and a[6] is not None)
    
    # Write KRA summary
    writer.writerow(['KRA Points Summary'])
    writer.writerow(['Teaching', teaching_points])
    writer.writerow(['Research', research_points])
    writer.writerow(['Administration', admin_points])
    writer.writerow(['Executive Education & Consulting', executive_points])
    writer.writerow(['ERS', ers_points])
    writer.writerow([])  # Empty row for spacing
    writer.writerow(['Total Points', total_points])
    writer.writerow([])
    
    # Group activities by month
    activities_by_month = {}
    for activity in activities:
        submit_date = activity[17]
        if submit_date:
            try:
                # Parse the date string to a datetime object
                date_obj = datetime.strptime(submit_date, '%Y-%m-%d')
                month_year = date_obj.strftime('%B %Y')  # Format: "January 2023"
                
                if month_year not in activities_by_month:
                    activities_by_month[month_year] = []
                
                activities_by_month[month_year].append(activity)
            except (ValueError, TypeError):
                # If date parsing fails, add to "Unknown Date" category
                if "Unknown Date" not in activities_by_month:
                    activities_by_month["Unknown Date"] = []
                activities_by_month["Unknown Date"].append(activity)
        else:
            # If no submission date, add to "Unknown Date" category
            if "Unknown Date" not in activities_by_month:
                activities_by_month["Unknown Date"] = []
            activities_by_month["Unknown Date"].append(activity)
    
    # Sort months chronologically
    sorted_months = sorted(
        [m for m in activities_by_month.keys() if m != "Unknown Date"],
        key=lambda x: datetime.strptime(x, '%B %Y'),
        reverse=True  # Most recent first
    )
    
    # Add "Unknown Date" at the end if it exists
    if "Unknown Date" in activities_by_month:
        sorted_months.append("Unknown Date")
    
    # Write activity details by month
    writer.writerow(['Activity Details'])
    
    for month in sorted_months:
        writer.writerow([f'Month: {month}'])
        writer.writerow(['ID', 'Title', 'Category', 'Subcategory', 'Points', 'Status', 'Submission Date'])
        
        for activity in activities_by_month[month]:
            activity_id = activity[0]
            title = activity[10]
            category = activity[5]
            subcategory = activity[6] if activity[6] else 'N/A'
            
            # Find approval status and points
            status = 'Submitted'
            points = activity[15]  # Default points
            
            for approval in approved:
                if approval[2] == activity_id:
                    status = 'Approved'
                    points = approval[6]
                    break
            
            submit_date = activity[17] if activity[17] else 'N/A'
            
            writer.writerow([activity_id, title, category, subcategory, points, status, submit_date])
        
        writer.writerow([])  # Empty row for spacing between months
    
    return output.getvalue()


@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        email = request.form['email']
        password = request.form['password']
        school = request.form['school']
        
        if not is_valid_email(email):
            flash('Email must end with @woxsen.edu.in', 'error')
            return redirect('/login')

        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        
        # Check if user exists by email only (in deans or employees)
        cursor.execute('SELECT * FROM deans WHERE email = ?', (email,))
        dean_user = cursor.fetchone()
        cursor.execute('SELECT * FROM employees WHERE email = ?', (email,))
        employee_user = cursor.fetchone()
        
        # Now check for full matching credentials
        cursor.execute('SELECT * FROM deans WHERE email = ? AND password = ? AND school = ?', 
                      (email, password, school))
        dean = cursor.fetchone()
        
        cursor.execute('SELECT * FROM employees WHERE email = ? AND password = ? AND school = ?', 
                      (email, password, school))
        employee = cursor.fetchone()
        
        conn.close()
        
        if not dean_user and not employee_user:
            flash('You need to sign up first before logging in.', 'error')
            return redirect('/login')
        
        if dean:
            dean_type = dean[5] 
            session['email'] = email  
            session['school'] = dean[6]  
            session['dean_type'] = dean_type  
            flash('Login successful!', 'success')
            if dean_type == 'Dean':
                return redirect('/dashboard/dean') 
            else:
                return redirect('/dashboard/associate_dean') 
        elif employee:
            session['email'] = email  
            session['school'] = employee[5] 
            session['category'] = employee[6] 
            flash('Login successful!', 'success')
            return redirect('/dashboard/employee') 
        else:
            flash('Invalid credentials or school. Please try again.', 'error')
            return redirect('/login')

    return render_template('login.html')

@app.route('/signup/employee', methods=['GET', 'POST'])
def employee_signup():
    if request.method == 'POST':
        name = request.form['name']
        email = request.form['email']
        password = request.form['password']
        date_of_joining = request.form['date_of_joining']
        employee_id = request.form['employee_id']
        school = request.form['school']
        category = request.form['category']

        if not is_valid_email(email):
            flash('Email must end with @woxsen.edu.in', 'error')
            return redirect('/signup/employee')

        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        try:
            cursor.execute("SELECT * FROM employees WHERE email = ? AND password = ? AND employee_id = ? AND school = ? AND date_of_joining = ? AND category = ?", (email, password, employee_id, school, date_of_joining, category))
            existing_user = cursor.fetchone()

            if existing_user:
                flash("This user already exists. Please try again.", "error")
                return redirect('/signup/employee')

            cursor.execute('''
                INSERT INTO employees (email, password,date_of_joining, employee_id, school, category, name)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            ''', (email, password, date_of_joining, employee_id, school, category, name))
            conn.commit()
            flash('Employee signup successful!', 'success')
        except sqlite3.IntegrityError:
            flash('Email already exists. Please use a different email.', 'error')
        finally:
            conn.close()

        table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        # Table for activity submissions
        cursor.execute(f'''
            CREATE TABLE IF NOT EXISTS {table_name} (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email TEXT NOT NULL,
                schoolname TEXT NOT NULL,
                CategoryType TEXT NOT NULL,
                academic_Year TEXT NOT NULL,
                category TEXT NOT NULL,
                subcategory TEXT, 
                admin_research_type TEXT,
                deep_option TEXT,
                activity_date TEXT NOT NULL,
                title TEXT NOT NULL,
                description TEXT NOT NULL,
                current_stage TEXT NOT NULL,
                file_path TEXT,
                status TEXT NOT NULL,
                points INTEGER NOT NULL,
                author_position TEXT,
                submit_date TEXT,
                journal_id TEXT,
                author_name TEXT,
                ProjectPerCount INTEGER,
                original_points INTEGER,
                zero_point_reason TEXT,
                Goal_name TEXT,
                Paper_name TEXT,
                subject_name TEXT,
                subject_code TEXT
            )
        ''')

        conn.commit()
        conn.close()

        conn = sqlite3.connect('Activitystatus.db')
        cursor1 = conn.cursor()
        table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        cursor1.execute(f'''
            CREATE TABLE IF NOT EXISTS {table_name_Approved} (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            email TEXT NOT NULL,
            activity_id INTEGER NOT NULL,
            schoolname TEXT NOT NULL,
            title TEXT NOT NULL,
            Category TEXT NOT NULL,
            points INTEGER NOT NULL,
            report_status TEXT,
            comments TEXT,
            Report_date TEXT,
            rating REAL
            )
        ''')
        cursor1.execute(f'''
            CREATE TABLE IF NOT EXISTS {table_name_Pending} (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email TEXT NOT NULL,
                activity_id INTEGER NOT NULL,
                schoolname TEXT NOT NULL,
                title TEXT NOT NULL,
                Category TEXT NOT NULL,
                points INTEGER NOT NULL,
                report_status TEXT,
                comments TEXT,
                Report_date TEXT,
                rating REAL
            )
        ''')

        cursor1.execute(f'''
            CREATE TABLE IF NOT EXISTS {table_name_Rejected} (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email TEXT NOT NULL,
                activity_id INTEGER NOT NULL,
                schoolname TEXT NOT NULL,
                title TEXT NOT NULL,
                Category TEXT NOT NULL,
                points INTEGER NOT NULL,
                report_status TEXT,
                comments TEXT,
                Report_date TEXT,
                rating REAL
            )
        ''')
        conn.commit()
        conn.close()
        return redirect('/signup/employee')
    
    return render_template('employee_signup.html')

@app.route('/signup/dean', methods=['GET', 'POST'])
def dean_signup():
    if request.method == 'POST':
        ADname = request.form['Dname']
        email = request.form['email']
        password = request.form['password']
        date_of_joining = request.form['date_of_joining']
        employee_id = request.form['employee_id']
        dean_type = request.form['dean_type']
        school = request.form['school']

        if not is_valid_email(email):
            flash('Email must end with @woxsen.edu.in', 'error')
            return redirect('/signup/dean')

        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        try:
            cursor.execute("SELECT * FROM deans WHERE email = ? AND password = ? AND employee_id = ? AND school = ? AND date_of_joining = ? AND dean_type = ?", (email, password, employee_id, school, date_of_joining, dean_type))
            existing_user = cursor.fetchone()

            if existing_user:
                flash("This user already exists. Please try again.", "error")
                return redirect('/signup/dean')

            cursor.execute('SELECT * FROM deans WHERE email = ? AND school = ?', (email, school))
            existing_dean = cursor.fetchone()
            
            if existing_dean:
                flash('This email is already registered for the selected school. Please Log in.', 'error')
                return redirect('/signup/dean')

            # If not, proceed to insert the new dean
            cursor.execute('''
                INSERT INTO deans (email, password,date_of_joining, employee_id, dean_type, school, ADname)
                VALUES (?, ?, ?, ?, ?, ?, ?)
            ''', (email, password,date_of_joining, employee_id, dean_type, school, ADname))
            conn.commit()
            flash('Dean signup successful!', 'success')
        except sqlite3.IntegrityError:
            flash('Email already exists. Please use a different email.', 'error')
        finally:
            conn.close()

        table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'

        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        # Table for activity submissions
        cursor.execute(f'''
            CREATE TABLE IF NOT EXISTS {table_name}  (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email TEXT NOT NULL,
                schoolname TEXT NOT NULL,
                deanType TEXT NOT NULL,
                academic_Year TEXT NOT NULL,
                category TEXT NOT NULL,
                subcategory TEXT, 
                admin_research_type TEXT,
                deep_option TEXT,
                activity_date TEXT NOT NULL,
                title TEXT NOT NULL,
                description TEXT NOT NULL,
                current_stage TEXT NOT NULL,
                file_path TEXT,
                status TEXT NOT NULL,
                points INTEGER NOT NULL,
                author_position TEXT,
                submit_date TEXT,
                journal_id TEXT,
                author_name TEXT,
                ProjectPerCount INTEGER,
                original_points INTEGER,
                zero_point_reason TEXT,
                Goal_name TEXT,
                Paper_name TEXT,
                subject_name TEXT,
                subject_code TEXT
            )
        ''')
        conn.commit()
        conn.close()

        conn = sqlite3.connect('Activitystatus.db')
        cursor1 = conn.cursor()
        table_name_ADApproved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        table_name_ADPending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        table_name_ADRejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        cursor1.execute(f'''
            CREATE TABLE IF NOT EXISTS {table_name_ADApproved} (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            email TEXT NOT NULL,
            activity_id INTEGER NOT NULL,
            schoolname TEXT NOT NULL,
            title TEXT NOT NULL,
            Category TEXT NOT NULL,
            points INTEGER NOT NULL,
            report_status TEXT,
            comments TEXT,
            Report_date TEXT,
            rating REAL
            )
        ''')
        cursor1.execute(f'''
            CREATE TABLE IF NOT EXISTS {table_name_ADPending} (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email TEXT NOT NULL,
                activity_id INTEGER NOT NULL,
                schoolname TEXT NOT NULL,
                title TEXT NOT NULL,
                Category TEXT NOT NULL,
                points INTEGER NOT NULL,
                report_status TEXT,
                comments TEXT,
                Report_date TEXT,
                rating REAL
            )
        ''')

        cursor1.execute(f'''
            CREATE TABLE IF NOT EXISTS {table_name_ADRejected} (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email TEXT NOT NULL,
                activity_id INTEGER NOT NULL,
                schoolname TEXT NOT NULL,
                title TEXT NOT NULL,
                Category TEXT NOT NULL,
                points INTEGER NOT NULL,
                report_status TEXT,
                comments TEXT,
                Report_date TEXT,
                rating REAL
            )
        ''')
        conn.commit()
        conn.close()

        return redirect('/signup/dean')
    
    return render_template('dean_signup.html')

@app.route('/edit_kra_form')
def edit_kra_form():
    if 'email' not in session:
        return redirect('/login')
    
    email = session['email']
    school = session['school']
    category = session.get('category') or session.get('dean_type')
    activity_id = request.args.get('activity_id')
    activity = None
    activity_data = {}
    file_paths = []
    
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    # Get employee info - first try employees table
    cursor.execute('SELECT * FROM employees WHERE email = ? AND school = ? AND category = ?', 
                   (email, school, category))
    employee_user = cursor.fetchone()
    reviewer_status = employee_user[8] if employee_user else None
    
    # If not found in employees table, try deans table
    if not employee_user:
        cursor.execute('SELECT * FROM deans WHERE email = ? AND school = ? AND dean_type = ?', 
                       (email, school, category))
        dean_user = cursor.fetchone()
        reviewer_status = dean_user[8] if dean_user and len(dean_user) > 8 else None
    
    # Get employee_id - try employees table first
    cursor.execute('SELECT employee_id FROM employees WHERE email = ? AND school = ?', 
                   (email, school))
    result = cursor.fetchone()
    employee_id = result[0] if result else None
    
    # If not found in employees table, try deans table
    if not employee_id:
        cursor.execute('SELECT employee_id FROM deans WHERE email = ? AND school = ?', 
                       (email, school))
        result = cursor.fetchone()
        employee_id = result[0] if result else None
    
    # If activity_id is provided, fetch the activity for editing
    if activity_id:
        table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        try:
            cursor.execute(f'SELECT * FROM {table_name} WHERE id = ? AND email = ?', (activity_id, email))
            activity = cursor.fetchone()
            
            if activity:
                # Process file paths to include user directory
                file_path_str = activity[13] if activity and len(activity) > 13 else ''
                
                if file_path_str:
                    for path in file_path_str.split(','):
                        if path.strip():
                            # Keep the full path including the user directory
                            sanitized_email = sanitize_email(email)
                            file_paths.append(os.path.join(sanitized_email, os.path.basename(path.strip())))
                            
                activity_data = {
                    'id': activity[0],
                    'academic_year': activity[4],
                    'category': activity[5],
                    'subcategory': activity[6] if activity[6] else '',
                    'admin_research_type': activity[7] if activity[7] else '',
                    'criticality_detail': activity[8] if activity[8] else '',
                    'activity_date': activity[9],
                    'title': activity[10],
                    'description': activity[11],
                    'current_stage': activity[12],
                    'path_file': activity[13] if activity[13] else '',
                    'author_position': activity[16] if len(activity) > 16 and activity[16] else '',
                    'journal_ISSN_id': activity[18] if len(activity) > 18 and activity[18] else '',
                    'author_name': activity[19] if len(activity) > 19 and activity[19] else '',
                    'Goal_name': activity[23] if len(activity) > 23 and activity[23] else '',
                    'Paper_name': activity[24] if len(activity) > 24 and activity[24] else '',
                    'subject_name': activity[25] if len(activity) > 25 and activity[25] else '',
                    'subject_code': activity[26] if len(activity) > 26 and activity[26] else '',
                    'others_point': activity[15] if len(activity) > 15 and activity[15] else ''
                }
        except sqlite3.OperationalError:
            activity = None
    
    conn.close()

    return render_template('Edit_KRA_Form.html', 
                           email=email, 
                           category=category, 
                           school=school,
                           activity=activity,
                           activity_data=activity_data,
                           reviewer_status=reviewer_status,
                           employee_id=employee_id,
                           file_paths=file_paths)

@app.route('/dashboard/employee')
def employee_dashboard():
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
    email=session['email']
    school=session['school']
    activity_id = request.args.get('activity_id')
    activity = None
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    activities = []
    all_activities = []
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE schoolname = ?', (session['school'],))
        employee_activities = cursor.fetchall()
        activities.extend(employee_activities)
        cursor.execute(f'SELECT id FROM {table_name} WHERE schoolname = ?', (session['school'],))
        all_activities = set(row[0] for row in cursor.fetchall())
    except sqlite3.OperationalError:
        # Table might not exist yet
        pass

    emailids=session['email']
    cursor.execute('SELECT * FROM employees WHERE email = ? AND school = ? AND category = ?', (emailids,session['school'],session['category']))
    employee_user = cursor.fetchone()
    reviewer_status = employee_user[8] if employee_user else None

    if activity_id:
        email_id=session['email']
        schoolname_id=session['school']
        table_name = f'activities_{email_id.replace("@", "_").replace(".", "_")}_{schoolname_id}'

        cursor.execute(f"SELECT * FROM {table_name} WHERE id = ?", (activity_id,))
        activity = cursor.fetchone()
    conn.close()
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute('SELECT employee_id FROM employees where email = ? AND school = ?', (session['email'], session['school']))
    result = cursor.fetchone()
    employee_id = result[0] if result else None
    conn.close()

    return render_template('employee_dashboard.html', 
                           email=email, 
                           category=session['category'], 
                           school=session['school'],
                           activity=activity,
                           reviewer_status=reviewer_status,
                           employee_id=employee_id,)

def calculate_employee_kra_points(email, school):
    """Calculate total KRA points for an employee from approved activities"""
    try:
        conn_status = sqlite3.connect('Activitystatus.db')
        cursor = conn_status.cursor()
        
        safe_email = email.replace("@", "_").replace(".", "_")
        table_name_approved = f'approved_activities_{safe_email}_{school}'
        
        try:
            # Sum all points from approved activities (points is at index 6)
            cursor.execute(f'SELECT SUM(points) FROM {table_name_approved} WHERE email = ?', (email,))
            result = cursor.fetchone()
            total_points = result[0] if result and result[0] is not None else 0
        except sqlite3.OperationalError:
            total_points = 0
        
        conn_status.close()
        return int(total_points)
    except Exception as e:
        print(f"Error calculating KRA points for {email}: {e}")
        return 0


def calculate_employee_monthly_kra_points(email, school):
    """Calculate monthly KRA points for an employee from approved activities for current month"""
    try:
        conn_status = sqlite3.connect('Activitystatus.db')
        cursor = conn_status.cursor()
        
        safe_email = email.replace("@", "_").replace(".", "_")
        table_name_approved = f'approved_activities_{safe_email}_{school}'
        
        # Get current year and month
        current_date = datetime.now()
        current_year = current_date.year
        current_month = current_date.month
        
        try:
            # Get all approved activities with their approval dates
            cursor.execute(f'SELECT activity_id, points, approval_date FROM {table_name_approved} WHERE email = ?', (email,))
            approved_activities = cursor.fetchall()
            
            monthly_points = 0
            for activity in approved_activities:
                activity_id = activity[0]
                points = activity[1]
                approval_date = activity[2] if len(activity) > 2 else None
                
                # Check if approval_date is in current month
                if approval_date:
                    try:
                        # Parse the approval date and check if it's in current month
                        date_obj = datetime.strptime(approval_date, '%Y-%m-%d')
                        if date_obj.year == current_year and date_obj.month == current_month:
                            monthly_points += points if points else 0
                    except ValueError:
                        # Try alternative date format if the first one fails
                        try:
                            date_obj = datetime.strptime(approval_date, '%Y-%m-%d %H:%M:%S')
                            if date_obj.year == current_year and date_obj.month == current_month:
                                monthly_points += points if points else 0
                        except ValueError:
                            pass
            
            total_points = monthly_points
        except sqlite3.OperationalError:
            total_points = 0
        
        conn_status.close()
        return int(total_points)
    except Exception as e:
        print(f"Error calculating monthly KRA points for {email}: {e}")
        return 0

@app.route('/dashboard/dean')
def dean_dashboard():
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')

    email = session['email']
    school = session['school']

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    # Notifications for activities from Vice Deans
    cursor.execute("""
        SELECT * 
        FROM activity_notifications 
        WHERE sender_school = ? AND User_type IN ('Vice Dean')
        ORDER BY created_at DESC
    """, (school,))
    notifications = cursor.fetchall()

    cursor.execute("""
        SELECT COUNT(*) 
        FROM activity_notifications 
        WHERE sender_school = ? AND User_type IN ('Vice Dean') AND is_read=0
    """, (school,))
    unread_count = cursor.fetchone()[0]

    # Get all employees AND Vice deans in the same school
    # First get regular employees
    cursor.execute('SELECT * FROM employees WHERE school = ?', (school,))
    regular_employees = cursor.fetchall()

    # Then get associate deans (exclude the current dean if they are a dean)
    cursor.execute("""
        SELECT * 
        FROM deans 
        WHERE school = ? AND dean_type = 'Vice Dean' AND email != ?
    """, (school, email))
    associate_deans = cursor.fetchall()

    # Combine both lists - but we need to standardize the format
    employees = []
    
    # Add regular employees (format: id, email, password, date_of_joining, employee_id, school, category, name, reviewer_status)
    for emp in regular_employees:
        employees.append(emp)
    
    # Add associate deans with adapted format to match employee structure
    # Dean format: id, email, password, date_of_joining, employee_id, dean_type, school, ADname, reviewer_status
    for dean in associate_deans:
        # Adapt dean format to match employee format for template consistency
        adapted_dean = (
            dean[0],  # id
            dean[1],  # email
            dean[2],  # password
            dean[3],  # date_of_joining
            dean[4],  # employee_id
            dean[6],  # school (index 6 for deans)
            dean[5],  # dean_type (use as category)
            dean[7],  # ADname (use as name)
            dean[8] if len(dean) > 8 else None  # reviewer_status
        )
        employees.append(adapted_dean)

    employees = sorted(employees, key=lambda x: x[7].lower())  # Sort by name

    emailids = session['email']
    cursor.execute('SELECT * FROM deans WHERE email = ? AND school = ? AND dean_type = ?', 
                   (emailids, session['school'], session['dean_type']))
    dean_user = cursor.fetchone()
    reviewer_status = dean_user[8] if dean_user and len(dean_user) > 8 else None

    activities = []
    employee_pending_counts = {}

    conn_status = sqlite3.connect('Activitystatus.db')
    cursor1 = conn_status.cursor()

    for emp in employees:
        emp_email = emp[1]
        # For regular employees, school is at index 5, for adapted associate deans, it's at index 5 too
        emp_school = emp[5] if len(emp) > 5 else school
        safe_email = emp_email.replace("@", "_").replace(".", "_")
        
        # Check if this is an associate dean (adapted format has dean_type at index 6)
        is_associate_dean = (len(emp) > 6 and emp[6] == 'Vice Dean')
        
        if is_associate_dean:
            # For associate deans, use the dean's school which is at index 6 in original format
            # But in our adapted format, school is at index 5
            activity_table = f'activities_{safe_email}_{emp_school}'
        else:
            # For regular employees
            activity_table = f'activities_{safe_email}_{emp_school}'

        try:
            # Count pending activities for this employee/associate dean
            conn_main = sqlite3.connect('database.db')
            cursor_main = conn_main.cursor()
            
            try:
                cursor_main.execute(f'SELECT COUNT(*) FROM {activity_table} WHERE email = ?', (emp_email,))
                total_activities = cursor_main.fetchone()[0]
            except sqlite3.OperationalError:
                total_activities = 0
            
            conn_main.close()
            
            # Count approved activities
            table_name_approved = f'approved_activities_{safe_email}_{emp_school}'
            try:
                cursor1.execute(f'SELECT COUNT(*) FROM {table_name_approved} WHERE email = ?', (emp_email,))
                approved_count = cursor1.fetchone()[0]
            except sqlite3.OperationalError:
                approved_count = 0
            
            # Count rejected activities
            table_name_rejected = f'rejected_activities_{safe_email}_{emp_school}'
            try:
                cursor1.execute(f'SELECT COUNT(*) FROM {table_name_rejected} WHERE email = ?', (emp_email,))
                rejected_count = cursor1.fetchone()[0]
            except sqlite3.OperationalError:
                rejected_count = 0
            
            # Pending = Total - Approved - Rejected
            pending_count = total_activities - approved_count - rejected_count
            employee_pending_counts[emp_email] = max(0, pending_count)

        except sqlite3.OperationalError:
            employee_pending_counts[emp_email] = 0


    conn.close()
    conn_status.close()
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute('SELECT employee_id FROM deans where email = ? AND school = ?', (session['email'], session['school']))
    result = cursor.fetchone()
    employee_id = result[0] if result else None
    conn.close()

    # Calculate KRA points for each employee (both overall and monthly)
    employee_kra_points = {}
    employee_monthly_kra_points = {}
    leaderboard_overall_data = []
    leaderboard_monthly_data = []
    
    for emp in employees:
        emp_email = emp[1]
        emp_school = emp[5]
        emp_name = emp[7] if emp[7] else emp_email
        emp_category = emp[6]  # Get employee category
        
        # Calculate overall KRA points
        kra_points = calculate_employee_kra_points(emp_email, emp_school)
        employee_kra_points[emp_email] = kra_points
        
        # Calculate monthly KRA points
        monthly_kra_points = calculate_employee_monthly_kra_points(emp_email, emp_school)
        employee_monthly_kra_points[emp_email] = monthly_kra_points
        
        # Add to leaderboard data only if teaching faculty
        if emp_category == 'teaching' or emp_category == 'Vice Dean':
            leaderboard_overall_data.append({
                'name': emp_name,
                'email': emp_email,
                'points': kra_points
            })
            
            leaderboard_monthly_data.append({
                'name': emp_name,
                'email': emp_email,
                'points': monthly_kra_points
            })
    
    # Sort leaderboards by points (highest to lowest)
    leaderboard_overall = sorted(leaderboard_overall_data, key=lambda x: x['points'], reverse=True)
    leaderboard_monthly = sorted(leaderboard_monthly_data, key=lambda x: x['points'], reverse=True)

    return render_template('dean_dashboard.html',
                           email=email,
                           dean_type=session['dean_type'],
                           school=school,
                           activities=activities,
                           employees=employees,
                           notifications=notifications,
                           notifications_unread_count=unread_count,
                           employee_pending_counts=employee_pending_counts,
                           reviewer_status=reviewer_status,
                           employee_id=employee_id,
                           employee_kra_points=employee_kra_points,
                           employee_monthly_kra_points=employee_monthly_kra_points,
                           leaderboard_overall=leaderboard_overall,
                           leaderboard_monthly=leaderboard_monthly)


@app.route('/dashboard/associate_dean')
def associate_dean_dashboard():
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')

    activity_id = request.args.get('activity_id')
    current_year = datetime.now().year
    activity = None

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    # Fetch notifications
    cursor.execute("""
        SELECT * 
        FROM activity_notifications 
        WHERE sender_school=? AND User_type IN ('teaching', 'non-teaching')
        ORDER BY created_at DESC
    """, (session['school'],))
    notifications = cursor.fetchall()

    cursor.execute("""
        SELECT COUNT(*) 
        FROM activity_notifications 
        WHERE sender_school=? AND User_type IN ('teaching', 'non-teaching') AND is_read=0
    """, (session['school'],))
    unread_count = cursor.fetchone()[0]

    # Get employees
    cursor.execute('SELECT * FROM employees WHERE school = ?', (session['school'],))
    employees = cursor.fetchall()
    employees = sorted(employees, key=lambda x: x[7].lower())  # Sort by name
    emailids=session['email']
    cursor.execute('SELECT * FROM deans WHERE email = ? AND school = ? AND dean_type = ?', (emailids,session['school'],session['dean_type']))
    associate_dean_user = cursor.fetchone()
    reviewer_status = associate_dean_user[8] if associate_dean_user else None

    activities = []
    employee_pending_counts = {}
    if activity_id:
        email_id=session['email']
        schoolname_id=session['school']
        table_name = f'activities_{email_id.replace("@", "_").replace(".", "_")}_{schoolname_id}'

        cursor.execute(f"SELECT * FROM {table_name} WHERE id = ?", (activity_id,))
        activity = cursor.fetchone()
    # Open status database
    status_conn = sqlite3.connect('Activitystatus.db')
    cursor1 = status_conn.cursor()

    for employee in employees:
        email = employee[1]
        school = employee[5]
        safe_email = email.replace("@", "_").replace(".", "_")
        table_name = f'activities_{safe_email}_{school}'

        try:
            # Fetch all activities for this employee
            cursor.execute(f'SELECT * FROM {table_name} WHERE schoolname = ?', (school,))
            employee_activities = cursor.fetchall()
            activities.extend(employee_activities)

            cursor.execute(f'SELECT id FROM {table_name} WHERE schoolname = ?', (school,))
            all_activities = set(row[0] for row in cursor.fetchall())

            # Check status tables
            table_name_Approved = f'approved_activities_{safe_email}_{school}'
            table_name_Pending = f'pending_activities_{safe_email}_{school}'
            table_name_Rejected = f'rejected_activities_{safe_email}_{school}'

            cursor1.execute(f'SELECT activity_id FROM {table_name_Approved} WHERE email = ? AND schoolname = ?', (email, school))
            approved_ids = set(row[0] for row in cursor1.fetchall())

            cursor1.execute(f'SELECT activity_id FROM {table_name_Pending} WHERE email = ? AND schoolname = ?', (email, school))
            pending_ids = set(row[0] for row in cursor1.fetchall())

            cursor1.execute(f'SELECT activity_id FROM {table_name_Rejected} WHERE email = ? AND schoolname = ?', (email, school))
            rejected_ids = set(row[0] for row in cursor1.fetchall())

            processed_ids = approved_ids | pending_ids | rejected_ids
            unprocessed_activities = all_activities - processed_ids
            employee_pending_counts[email] = len(unprocessed_activities)

        except sqlite3.OperationalError:
            employee_pending_counts[email] = 0
            continue

    conn.close()
    status_conn.close()
    # Fetch list of all schools
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute('SELECT DISTINCT school FROM employees UNION SELECT DISTINCT school FROM deans')
    schools = [row[0] for row in cursor.fetchall()]
    cursor.execute('SELECT employee_id FROM deans where email = ? AND school = ?', (session['email'], session['school']))
    result = cursor.fetchone()
    employee_id = result[0] if result else None
    conn.close()

    # Calculate KRA points for each employee (both overall and monthly)
    employee_kra_points = {}
    employee_monthly_kra_points = {}
    leaderboard_overall_data = []
    leaderboard_monthly_data = []
    
    for emp in employees:
        emp_email = emp[1]
        emp_school = emp[5]
        emp_name = emp[7] if emp[7] else emp_email
        emp_category = emp[6]  # Get employee category
        
        # Calculate overall KRA points
        kra_points = calculate_employee_kra_points(emp_email, emp_school)
        employee_kra_points[emp_email] = kra_points
        
        # Calculate monthly KRA points
        monthly_kra_points = calculate_employee_monthly_kra_points(emp_email, emp_school)
        employee_monthly_kra_points[emp_email] = monthly_kra_points
        
        # Add to leaderboard data only if teaching faculty
        if emp_category == 'teaching':
            leaderboard_overall_data.append({
                'name': emp_name,
                'email': emp_email,
                'points': kra_points
            })
            
            leaderboard_monthly_data.append({
                'name': emp_name,
                'email': emp_email,
                'points': monthly_kra_points
            })
    
    # Sort leaderboards by points (highest to lowest)
    leaderboard_overall = sorted(leaderboard_overall_data, key=lambda x: x['points'], reverse=True)
    leaderboard_monthly = sorted(leaderboard_monthly_data, key=lambda x: x['points'], reverse=True)

    return render_template('associate_dean_dashboard.html',
                           email=session['email'],
                           dean_type=session['dean_type'],
                           school=session['school'],
                           activities=activities,
                           activity=activity,
                           employees=employees,
                           notifications=notifications,
                           notifications_unread_count=unread_count,
                           employee_pending_counts=employee_pending_counts,
                           schools=schools,
                           current_year=current_year,
                           reviewer_status=reviewer_status,
                           employee_id=employee_id,
                           employee_kra_points=employee_kra_points,
                           employee_monthly_kra_points=employee_monthly_kra_points,
                           leaderboard_overall=leaderboard_overall,
                           leaderboard_monthly=leaderboard_monthly)

@app.route('/logout')
def logout():
    session.clear()
    flash('You have been logged out.', 'success')
    return redirect('/')

@app.route('/submit_activity', methods=['POST'])
def submit_activity():
    activity_id = request.form.get('activity_id')
    email = request.form['email']
    schoolname = request.form['schoolname']
    categoryType = request.form['CategoryType']
    academic_Year = request.form['academic_year']
    category = request.form['category']
    subcategory = request.form.get('subcategory')
    
    try:
        personCount = int(request.form.get('personCount'))
    except (TypeError, ValueError):
        personCount = None
    
    admin_research_type = request.form.get('admin_research_type')
    deep_option = request.form.get('criticality_detail')
    activity_date = request.form['activity_date']
    title = request.form['title']
    description = request.form['description']
    current_stage = request.form['current_stage']
    status = request.form['status']
    author_position = request.form.get('author_position')
    submit_date = request.form.get('submit_date')
    others_project_stage = request.form.get('others_project_stage')
    others_point = request.form.get('others_point')
    
    if not submit_date or submit_date == "None":
        submit_date = datetime.now().strftime('%Y-%m-%d')

    # Handle journal_ISSN_id with proper validation - only for Research Journal Articles
    journal_ISSN_id = request.form.get('journal_ISSN_id')
    if journal_ISSN_id:
        # Ensure it's treated as string and strip any whitespace
        journal_ISSN_id = str(journal_ISSN_id).strip().upper()
        if not re.match(r'^[0-9\-X]+$', journal_ISSN_id):
            flash('Journal ISSN ID can only contain numbers, hyphens, and the letter X', 'error')
            return redirect(request.url)
    
    # Only validate journal_ISSN_id for Research Journal Articles
    if (category == 'Research' and 
        subcategory and 
        'Journal Articles' in subcategory and 
        categoryType == 'teaching'):
        # For teaching employees doing research journal articles, journal ID is required
        if not journal_ISSN_id:
            flash('Journal ISSN ID is required for Journal Articles.', 'error')
            return redirect('/dashboard/employee')
    
    author_name = request.form.get('author_name')
    Goal_name = request.form.get('Goal_name')
    Paper_name = request.form.get('Paper_name')
    subject_code = request.form.get('subject_code')
    subject_name = request.form.get('subject_name')

    author_multiplier = {
        'One Author only': 1.0,
        'First Author': 1.5,
        'Second Author': 1.0,
        'Rest any other positions': 0.75
    }

    author_multiplier_Teaching = {
        'One Author only': 1.0,
        'First Author': 0.75,
        'Second Author': 0.5,
        'Rest any other positions (up to 6 positions) ': 0.3
    }

    # Define points for each category and subcategory
    points_dict = {
        'Projects': {
            'Design stage': 100,
            'Development phase': 200,
            'Project – Beta testing': 600,
            'Handed over to Manager/ Client or Deployed': 900,
            'Project Technical Documentation': 250
        },
        'Patents': {
            'Patent Drafting and filing': 200,
            'Patent Published': 550,
            'Patent Granted': 800
        },
        'Administration (AI Research Centre)': {
            'Internships monitoring – per candidate': 150,
            'Faculty Development Programs support': 250,
            'Research Grant / funded project support in drafting': 400,
            'Guiding students in projects development – per student project': 100,
            'Interviews for Engineers recruitment – per candidate': 100,
            'Certificate courses – Revenue generation above 20,000': 350,
            'Research / Publication – Mentioned Below': {
                'Research admin load to mentor students': 150,
                'Whitepaper (only 2 in academic year)': 500,
                'Journal Articles (refer criticality calculation for point distribution)': {
                    'SCOPUS Q4, UGC CARE (School of Business, Technology, Sciences, Liberal Arts and Humanities)': 300,
                    'UGC CARE (School of Design, Law, Architecture and Planning)': 650,
                    'SCOPUS Q4 (School of Design, Law, Architecture and Planning)': 650,
                    'ABDC C, IF 0 – 1 (SCI/SSCI/SCI-E)': 900,
                    'ABDC B, IF 1.01-4 (SCI/SSCI/SCI-E), SCOPUS Q3, Q2': 1200,
                    'ABDC A, IF 4.01(SCI/SSCI/SCI-E) and above, SCOPUS Q1': 1700,
                    'FT 50, ADBC A* , TRANSACTIONS, Journal with H-index above 800 (SJR)': 2500
                },
                'CASE Writings (refer criticality calculation for point distribution)': {
                    'CASE (HBR/ IVEY/ DARDEN/ ECCH- European Case Clearing House/Emerald)': 1200,
                    'Other Case Centres': 600
                },
                'Conference Proceeding': {
                    'Conference Proceeding (UGC Care)': 250,
                    'Conference Proceeding (SCOPUS)': 400,
                    'Conference listed by the School': 800
                }
            }
        }
    }

    # Get the points based on the selected category and subcategory
    points = 0
    base_points = 0
    if category:
        if category in points_dict:
            category_data = points_dict[category]
            if subcategory == "Others":
                base_points = others_point
                deep_option = others_project_stage
            else:
                if isinstance(category_data, dict) and subcategory in category_data:
                    subcat_data = category_data[subcategory]
                    if isinstance(subcat_data, dict):
                        # For 'Research / Publication'
                        if admin_research_type in subcat_data:
                            admin_data = subcat_data[admin_research_type]
                            if isinstance(admin_data, dict):
                                if deep_option in admin_data:
                                    base_points = admin_data[deep_option]
                            else:
                                base_points = admin_data
                    else:
                        base_points = subcat_data

    zero_point_reason = ""
    if category == 'Teaching' and current_stage != 'Completed':
        points = 0
        zero_point_reason = f"Current Stage is '{current_stage}', points only awarded when 'Completed'."
    elif category == 'Teaching' and subcategory == '60/75 Hours per subject/lab/studio module' and current_stage == 'Completed':
        # Check if user has already submitted this type in the academic year and its status
        conn_check = sqlite3.connect('database.db')
        cursor_check = conn_check.cursor()
        table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        
        try:
            # First, get all activities with same subject code and completed status
            cursor_check.execute(f'''
                SELECT id FROM {table_name_check} 
                WHERE category = ? AND subcategory = ? AND current_stage = ? AND academic_Year = ? 
                AND subject_code = ?
            ''', ('Teaching', '60/75 Hours per subject/lab/studio module', 'Completed', academic_Year, subject_code))
            
            existing_activities = cursor_check.fetchall()
            
            if existing_activities:
                # Check the status of these activities in the status database
                conn_status_check = sqlite3.connect('Activitystatus.db')
                cursor_status_check = conn_status_check.cursor()
                
                table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                
                has_approved_or_pending = False
                
                for activity in existing_activities:
                    activity_id = activity[0]
                    
                    # Check if this activity is approved
                    try:
                        cursor_status_check.execute(f'SELECT id FROM {table_name_Approved} WHERE activity_id = ?', (activity_id,))
                        if cursor_status_check.fetchone():
                            has_approved_or_pending = True
                            break
                    except sqlite3.OperationalError:
                        pass  # Table doesn't exist
                    
                    # Check if this activity is pending
                    try:
                        cursor_status_check.execute(f'SELECT id FROM {table_name_Pending} WHERE activity_id = ?', (activity_id,))
                        if cursor_status_check.fetchone():
                            has_approved_or_pending = True
                            break
                    except sqlite3.OperationalError:
                        pass  # Table doesn't exist
                
                conn_status_check.close()
                
                if has_approved_or_pending:
                    points = 0
                    zero_point_reason = f"You have already submitted '{subject_code} for {subject_name}' with 'Completed' status in this academic year and it is either approved or pending review. You can only resubmit if the previous submission was rejected."
                    flash(f'You have already submitted "{subject_code} for {subject_name}" with completed status in this academic year and it is either approved or pending review. You can only resubmit if the previous submission was rejected.', 'error')
                    conn_check.close()
                    return redirect('/dashboard/employee')  # or appropriate redirect
                else:
                    # All existing activities are rejected, allow normal point calculation
                    if author_position:
                        multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                        points = int(float(base_points) * multiplier)
                    else:
                        points = base_points
            else:
                # No existing activities with this subject code, allow normal point calculation
                if author_position:
                    multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                    points = int(float(base_points) * multiplier)
                else:
                    points = base_points
                    
        except Exception as e:
            print(f"Error checking teaching module status: {e}")
            # In case of error, allow submission but log the issue
            if author_position:
                multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                points = int(float(base_points) * multiplier)
            else:
                points = base_points
        finally:
            conn_check.close()
    elif category == 'Media':
        conn_check = sqlite3.connect('database.db')
        cursor_check = conn_check.cursor()
        table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        try:
            cursor_check.execute(f'''
                SELECT COUNT(*) FROM {table_name_check} WHERE category = ? AND academic_Year = ?
            ''', ('Media', academic_Year))
                       
            result = cursor_check.fetchone()
            media_count = result[0] if result else 0
            if media_count >= 5:
                points = 0
                zero_point_reason = "Exceeded limit of 5 Media activities in academic year"
            else:
                points = 50  
        except Exception as e:
            print(f"Error checking media count: {e}")
            points = 50 
        finally:
            conn_check.close()
    elif category == 'Policy':
        try:
            # Get the points from user input
            if others_point:
                points = int(float(others_point))
                base_points = points
            else:
                points = 0
                base_points = 0
        except Exception as e:
            print(f"Error parsing Policy points: {e}")
            points = 0
            base_points = 0
        zero_point_reason = ""
    elif (subcategory == 'Research / Publication – Mentioned Below' and
        admin_research_type == 'Whitepaper (only 2 in academic year)'):
        conn_check = sqlite3.connect('database.db')
        cursor_check = conn_check.cursor()
        table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        try:
            cursor_check.execute(f'''
                SELECT COUNT(*) FROM {table_name_check} WHERE subcategory = ? AND admin_research_type = ? AND academic_Year = ?
            ''', ('Research / Publication – Mentioned Below', 'Whitepaper (only 2 in academic year)', academic_Year))
                       
            result = cursor_check.fetchone()
            whitepaper_count = result[0] if result else 0
            if whitepaper_count >= 2:
                points = 0
                zero_point_reason = "Exceeded limit of 2 whitepapers in academic year"
            else:
                if (category == 'Administration (AI Research Centre)' and
                    subcategory == 'Research / Publication – Mentioned Below' and
                    current_stage in ['Accepted / Impress', 'Submitted / In Review']):
                    points = 0
                    zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
                else:
                    if personCount is not None and personCount > 0:
                        points = int(base_points / personCount)
                    elif author_position:
                        multiplier = author_multiplier.get(author_position, 1.0)
                        points = int(float(base_points) * multiplier)
                    else:
                        points = base_points
        except Exception as e:
            print(f"Error checking whitepaper count: {e}")
        finally:
            conn_check.close()
    elif (subcategory == 'Research / Publication – Mentioned Below' and admin_research_type == 'Conference Proceeding'):
        conn_check = sqlite3.connect('database.db')
        cursor_check = conn_check.cursor()
        table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        try:
            cursor_check.execute(f'''
                SELECT COUNT(*) FROM {table_name_check}
                WHERE subcategory = ? AND admin_research_type = ? AND academic_Year = ?
            ''', ('Research / Publication – Mentioned Below', 'Conference Proceeding', academic_Year))
                       
            result = cursor_check.fetchone()
            conference_count = result[0] if result else 0
            if conference_count >= 2:
                points = 0  
                zero_point_reason = "Exceeded limit of 2 Conference Proceedings in academic year"
            else:
                if (category == 'Administration (AI Research Centre)' and
                    subcategory == 'Research / Publication – Mentioned Below' and
                    current_stage in ['Accepted / Impress', 'Submitted / In Review']):
                    points = 0
                    zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
                else:
                    if personCount is not None and personCount > 0:
                        points = int(base_points / personCount)
                    elif author_position:
                        multiplier = author_multiplier.get(author_position, 1.0)
                        points = int(float(base_points) * multiplier)
                    else:
                        points = base_points
        except Exception as e:
            print(f"Error checking conference proceeding count: {e}")
        finally:
            conn_check.close()
    elif (category == 'Administration (AI Research Centre)' and
        subcategory == 'Research / Publication – Mentioned Below' and
        current_stage in ['Accepted / Impress', 'Submitted / In Review']):
        points = 0
        zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
    else:
        if personCount is not None and personCount > 0:
            points = int(base_points / personCount)
        elif author_position:
            multiplier = author_multiplier.get(author_position, 1.0)
            points = int(float(base_points) * multiplier)
        else:
            points = base_points

    original_points = base_points
    if(categoryType == "teaching"):
        points_dict_teaching = {
            'Teaching': {
                '60/75 Hours per subject/lab/studio module': {
                    'Total average feedback of 4.5/5' : 400,
                    '60 Hours per subject with total average feedback between 4.0 and 4.5 out of 5' : 250
                },
                'Applicable to content and lecture time with partner universities (minimum 4 hours, in person)': 600,
                'Applicable to e-content and lecture time with partner universities (minimum 3 hours, online)': 375,
                'E-learning content: Development of e-learning courses on Woxsen Metaverse platform or video for e-Woxsen portal':500,
                'E-learning content: Development of e-learning courses available on in-house or external platforms such as Udemy, Coursera, Swayam, among others (please refer to NAAC for the same) Per course: minimum of 10 hours Holistic development of the course' : 300,
                'E-learning Coordinator - e-learning management, coordination with the platform ensuring the development of content and delivery of material as per the agreed timetable by the concerned faculty': 800
            },
            'Research': {
                'Research admin load to mentor students for their graduation criteria of research (subject to successful publication as per the criteria)': 150,
                'Whitepaper (only 1 in academic year)': 500,
                'Journal Articles (refer criticality calculation for point distribution)': {
                    'SCOPUS Q4, UGC CARE (School of Business, Technology, Sciences, Liberal Arts and Humanities)': 300,
                    'UGC CARE (School of Design, Law, Architecture and Planning)': 500,
                    'SCOPUS Q4 (School of Design, Law, Architecture and Planning)': 650,
                    'ABDC C, IF 0 – 1 (SCI/SSCI/SCI-E)': 900,
                    'ABDC B, IF 1.01-4 (SCI/SSCI/SCI-E), SCOPUS Q3, Q2': 1200,
                    'ABDC A, IF 4.01(SCI/SSCI/SCI-E) and above, SCOPUS Q1': 1700,
                    'FT 50, ADBC A* , TRANSACTIONS, Journal with H-index above 800 (SJR)': 2500
                },
                'CASE Writings (refer criticality calculation for point distribution)': {
                    'CASE (HBR/ IVEY/ DARDEN/ Emerald/ Kellog/Any other with rigorous peer review)': 1700,
                    'Case Centre': 300
                },
                'Conference Proceeding – Faculty Publication': {
                    'Conference Proceeding (UGC Care)': 250,
                    'Conference Proceeding (SCOPUS)': 400,
                    'Conference Proceeding (AOM/AMA/AMS/EMA/MSI or any such top global prestigious agencies)': 1200
                },
                'BOOKS (refer criticality calculation for point distribution)': {
                    'Book EDITED': 600,
                    'BOOK AUTHORED': 1000,
                    'Book Chapter SCOPUS (Maximum 5 book chapters per Faculty)': 300
                },
                'INTELLECTUAL PROPERTY RIGHTS': {
                    'Design Registration': 350,
                    'Copyrights/ Trademarks': 250,
                    'Patent Published (financial support will be given on case to case basis, prior approval)': 550,
                    'Patent Granted': 1250
                },
                'RESEARCH CONSULTANCY': {
                    'With Funds': 250,
                    'Without Funds (Use Cases)':800
                },
                'GOVT FUNDING': {
                    'Project Sanctioned (Applicable Only For Project Sanctioned Year)':100,
                    'Project (Ongoing)':500
                },
                'PHD Scholar Supervision': {
                    'Scholar yet to appear Coursework': 150,
                    'Scholar cleared Coursework':200,
                    'Scholar cleared Research Proposal Presentation':350,
                    'Scholar Cleared Synopsis Presentation': 500,
                    'Scholar Submitted Thesis': 1000
                },
                'FDP Programs': {
                    'Program with a total revenue generation of minimum Rs. 10,000/- and above':150
                }
            },
            'Executive Education & Consulting': {
                'Organize and drive Executive Education programmes for a minimum revenue of INR 10,00,000/- net (per program)':2200,
                'Industry conference and networking participation':80,
                                'Joint Projects and Research Programs:Collaborate with corporate partners and academic institutions to develop and implement joint projects, initiatives, and research programs':150,
                'MDP / EDP / Corporate Training / Consultancy Projects - Identify business opportunities from the schools domain and create training programs for the industry. Approach industries and professionals to pitch and close deals for such training programs':600,
                'School Endowment: Identify organizations or people, pitch and close deals for school endowment fund (Up to Rs.2 Cr)': 4000 ,
                'School Endowment: Identify organizations or people, pitch and close deals for school endowment fund (Rs.2 Cr – Rs.5 Cr)': 6000 ,
                'School Endowment: Identify organizations or people, pitch and close deals for school endowment fund (Rs. 5 Cr & Above)': 8000,
                'Program management + Curriculum development - Executive Education': 100
            },
            'Administration': {
                '2 workshops (4 hours each) OR 8 hours for events that can be lecture series, brainstorming sessions, agglomeration of such type of events resulting for 8 hours of duration':120,
                'Conference in capacity of convener (Non Scopus Proceeding)':180,
                'Conference in capacity of co-convener (Non Scopus Proceeding)':120,
                'Conference in capacity of team member (with documented contributions) (Non Scopus Proceeding)':40,
                'Conference in capacity of convener (Scopus Proceeding)':300,
                'Conference in capacity of co-convener (Scopus Proceeding)':250,
                'Conference in capacity of team member (with documented contributions) (Scopus Proceeding)':80,
                'Assisting faculties for MOU collaborations, accreditations, and any other related administrative tasks, without being the member in- charge of the task':50,
                'Per MOU signed as leading member and activation of the same with at least 2 tangible activities':150,
                'Ensuring the MOU has been operationalized and produced at least 2 tangible outcomes which may be reflected in other components of the KRA':60,
                'Student club patron (ensuring a minimum of 8 activities per academic year)':200,
                'NAAC Coordinator (School)':600,
                'IQA Co-ordinator':350,
                'IQA Auditor':100,
                'AACSB/EFMD/AMBA/ABET/Other International accreditations (each,subject to successful progress) team member subject to certified contribution by the Accreditation leader':750,
                'IIC/ARIIA/NIRF/ǪS (each, subject to successful progress) team member':750,
                'Support in student competitions (International- top 3)':350,
                'Support in student competitions (International - winner)':550,
                'Organising or Supporting in student competitions (National-top 3)':280,
                'Admission interviews (per-interview)':20,
                'External sessions organised by the admissions team':50,
                'Faculty intrapreneurship (per company registration and revenue generation of minimum INR 3,00,000/-)':300,
                'Government engagement through events/initiatives not covered in other headers':300,
                'COE co-chair (subject to meeting at least 60% of the required COE KRAs)':2000,
                'Chair Professorship – holder (subject to meeting at least 40% of the required Chair KRAs)':2000,
                'Program Directors: curriculum development, appointment of visiting faculty, measuring outcomes of full time/visiting/adjunct faculty, development of delivery techniques, corporate alignment within the curriculum, measuring program and course outcomes and student progression':1800,
                'Area Chairs':1200,
                'Examinations Coordinator':300,
                'Examinations assistance (per school)':150,
                'Faculty Lab in charge':400,
                'Faculty in charge of Entrepreneurial activities and Trade Tower liaison':250
            },
            'ERS': {
                'Cohort of 2 major ERS activities linked to SDGs': 1800,
                'Cohort of 1 minor ERS activities linked to SDGs':600,
                'ERS Committee member':100
            },
        }
        
        if category:
            if category in points_dict_teaching:
                category_data = points_dict_teaching[category]
                if subcategory == "Others":
                    base_points = others_point
                    deep_option = others_project_stage
                else:
                    if isinstance(category_data, dict) and subcategory in category_data:
                        subcat_data = category_data[subcategory]
                        if isinstance(subcat_data, dict):
                            # For 'Research / Publication'
                            if admin_research_type in subcat_data:
                                admin_data = subcat_data[admin_research_type]
                                if isinstance(admin_data, dict):
                                    if deep_option in admin_data:
                                        base_points = admin_data[deep_option]
                                else:
                                    base_points = admin_data
                        else:
                            base_points = subcat_data
        if category == 'Teaching' and current_stage != 'Completed':
            points = 0
            zero_point_reason = f"Current Stage is '{current_stage}', points only awarded when 'Completed'."
        elif category == 'Teaching' and subcategory == '60/75 Hours per subject/lab/studio module' and current_stage == 'Completed':
            # Check if user has already submitted this type in the academic year and its status
            conn_check = sqlite3.connect('database.db')
            cursor_check = conn_check.cursor()
            table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
            
            try:
                # First, get all activities with same subject code and completed status
                cursor_check.execute(f'''
                    SELECT id FROM {table_name_check} 
                    WHERE category = ? AND subcategory = ? AND current_stage = ? AND academic_Year = ? 
                    AND subject_code = ?
                ''', ('Teaching', '60/75 Hours per subject/lab/studio module', 'Completed', academic_Year, subject_code))
                
                existing_activities = cursor_check.fetchall()
                
                if existing_activities:
                    # Check the status of these activities in the status database
                    conn_status_check = sqlite3.connect('Activitystatus.db')
                    cursor_status_check = conn_status_check.cursor()
                    
                    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                    
                    has_approved_or_pending = False
                    
                    for activity in existing_activities:
                        activity_id = activity[0]
                        
                        # Check if this activity is approved
                        try:
                            cursor_status_check.execute(f'SELECT id FROM {table_name_Approved} WHERE activity_id = ?', (activity_id,))
                            if cursor_status_check.fetchone():
                                has_approved_or_pending = True
                                break
                        except sqlite3.OperationalError:
                            pass  # Table doesn't exist
                        
                        # Check if this activity is pending
                        try:
                            cursor_status_check.execute(f'SELECT id FROM {table_name_Pending} WHERE activity_id = ?', (activity_id,))
                            if cursor_status_check.fetchone():
                                has_approved_or_pending = True
                                break
                        except sqlite3.OperationalError:
                            pass  # Table doesn't exist
                    
                    conn_status_check.close()
                    
                    if has_approved_or_pending:
                        points = 0
                        zero_point_reason = f"You have already submitted '{subject_code} for {subject_name}' with 'Completed' status in this academic year and it is either approved or pending review. You can only resubmit if the previous submission was rejected."
                        flash(f'You have already submitted "{subject_code} for {subject_name}" with completed status in this academic year and it is either approved or pending review. You can only resubmit if the previous submission was rejected.', 'error')
                        conn_check.close()
                        return redirect('/dashboard/employee')  # or appropriate redirect
                    else:
                        # All existing activities are rejected, allow normal point calculation
                        if author_position:
                            multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                            points = int(float(base_points) * multiplier)
                        else:
                            points = base_points
                else:
                    # No existing activities with this subject code, allow normal point calculation
                    if author_position:
                        multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                        points = int(float(base_points) * multiplier)
                    else:
                        points = base_points
                        
            except Exception as e:
                print(f"Error checking teaching module status: {e}")
                # In case of error, allow submission but log the issue
                if author_position:
                    multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                    points = int(float(base_points) * multiplier)
                else:
                    points = base_points
            finally:
                conn_check.close()
        elif category == 'Media':
            conn_check = sqlite3.connect('database.db')
            cursor_check = conn_check.cursor()
            table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
            try:
                cursor_check.execute(f'''
                    SELECT COUNT(*) FROM {table_name_check} WHERE category = ? AND academic_Year = ?
                ''', ('Media', academic_Year))
                        
                result = cursor_check.fetchone()
                media_count = result[0] if result else 0
                if media_count >= 5:
                    points = 0
                    zero_point_reason = "Exceeded limit of 5 Media activities in academic year"
                else:
                    points = 50  
            except Exception as e:
                print(f"Error checking media count: {e}")
                points = 50 
            finally:
                conn_check.close()
        elif category == 'Policy':
            try:
                # Get the points from user input
                if others_point:
                    points = int(float(others_point))
                    base_points = points
                else:
                    points = 0
                    base_points = 0
            except Exception as e:
                print(f"Error parsing Policy points: {e}")
                points = 0
                base_points = 0
            zero_point_reason = ""
        elif (category == 'Research' and
            subcategory == 'Whitepaper (only 1 in academic year)'):
            conn_check = sqlite3.connect('database.db')
            cursor_check = conn_check.cursor()
            table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
            try:
                cursor_check.execute(f'''
                    SELECT COUNT(*) FROM {table_name_check} WHERE category = ? AND subcategory = ? AND academic_Year = ?
                ''', ('Research', 'Whitepaper (only 1 in academic year)', academic_Year))
                               
                result = cursor_check.fetchone()
                whitepaper_count = result[0] if result else 0
                if whitepaper_count >= 1:
                    points = 0
                    zero_point_reason = "Exceeded limit of 1 whitepapers in academic year"
                else:
                    if (category == 'Research' and current_stage in ['Accepted / Impress', 'Submitted / In Review']):
                        points = 0
                        zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
                    else:
                        if author_position:
                            multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                            points = int(float(base_points) * multiplier)
                        else:
                            points = base_points
            except Exception as e:
                print(f"Error checking whitepaper count: {e}")
            finally:
                conn_check.close()
        elif (category == 'Research' and
            subcategory == 'BOOKS (refer criticality calculation for point distribution)'):
            conn_check = sqlite3.connect('database.db')
            cursor_check = conn_check.cursor()
            table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
            try:
                cursor_check.execute(f'''
                    SELECT COUNT(*) FROM {table_name_check} WHERE category = ? AND subcategory = ? AND academic_Year = ?
                ''', ('Research', 'BOOKS (refer criticality calculation for point distribution)', academic_Year))
                               
                result = cursor_check.fetchone()
                books_count = result[0] if result else 0
                if books_count >= 2:
                    points = 0
                    zero_point_reason = "Exceeded limit of 2 books in academic year"
                else:
                    if (category == 'Research' and current_stage in ['Accepted / Impress', 'Submitted / In Review']):
                        points = 0
                        zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
                    else:
                        if author_position:
                            multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                            points = int(float(base_points) * multiplier)
                        else:
                            points = base_points
            except Exception as e:
                print(f"Error checking books count: {e}")
            finally:
                conn_check.close()
        elif (category == 'Research' and current_stage in ['Accepted / Impress', 'Submitted / In Review']):
            points = 0
            zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
        elif (category == 'Administration' and 
            subcategory in ['COE co-chair (subject to meeting at least 60% of the required COE KRAs)',
                            'Chair Professorship – holder (subject to meeting at least 40% of the required Chair KRAs)',
                            'Program Directors: curriculum development, appointment of visiting faculty, measuring outcomes of full time/visiting/adjunct faculty, development of delivery techniques, corporate alignment within the curriculum, measuring program and course outcomes and student progression',
                            'Area Chairs']):
            # Check submission count for this specific Administration subcategory in the academic year
            conn_check = sqlite3.connect('database.db')
            cursor_check = conn_check.cursor()
            table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
            
            try:
                # Count existing submissions for this specific subcategory in this academic year
                cursor_check.execute(f'''
                    SELECT COUNT(*) FROM {table_name_check} 
                    WHERE category = ? AND subcategory = ? AND academic_Year = ? AND email = ?
                ''', ('Administration', subcategory, academic_Year, email))
                
                submission_count = cursor_check.fetchone()[0]
                
                # Maximum 12 submissions per academic year for these subcategories
                if submission_count >= 12:
                    points = 0
                    zero_point_reason = f"Maximum limit of 12 submissions reached for '{subcategory}' in academic year {academic_Year}"
                    flash(f'Maximum limit of 12 submissions reached for "{subcategory}" in academic year {academic_Year}', 'error')
                    conn_check.close()
                    return redirect('/dashboard/employee' if categoryType == 'teaching' else '/dashboard/associate_dean')
                else:
                    # Calculate points divided by 12 for each submission
                    if subcategory == 'COE co-chair (subject to meeting at least 60% of the required COE KRAs)':
                        points_per_submission = 167 if submission_count < 8 else 166  # 166 points per submission
                    elif subcategory == 'Chair Professorship – holder (subject to meeting at least 40% of the required Chair KRAs)':
                        points_per_submission = 167 if submission_count < 8 else 166  # 166 points per submission  
                    elif subcategory == 'Program Directors: curriculum development, appointment of visiting faculty, measuring outcomes of full time/visiting/adjunct faculty, development of delivery techniques, corporate alignment within the curriculum, measuring program and course outcomes and student progression':
                        points_per_submission = 150  # 150 points per submission
                    elif subcategory == 'Area Chairs':
                        points_per_submission = 100  # 100 points per submission
                    
                    # Apply author position multiplier if applicable
                    if author_position:
                        if categoryType == "teaching":
                            multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                        else:
                            multiplier = author_multiplier.get(author_position, 1.0)
                        points = int(float(points_per_submission) * multiplier)
                    else:
                        points = points_per_submission
                    
            except Exception as e:
                print(f"Error checking Administration subcategory submission count: {e}")
                # In case of error, don't allow submission to be safe
                points = 0
                zero_point_reason = "Error checking submission limit"
            finally:
                conn_check.close()
        else:
            if author_position:
                multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                points = int(float(base_points) * multiplier)
            else:
                points = base_points
               
        original_points = base_points

    # Create user folder if it doesn't exist
    user_folder = os.path.join(app.config['UPLOAD_FOLDER'], sanitize_email(email))
    if not os.path.exists(user_folder):
        os.makedirs(user_folder)

    # Handle file uploads
    files = request.files.getlist('files[]')
    print("Files received:", files)
    file_paths = []
       
    for file in files:
        if file and file.filename and allowed_file(file.filename):
            filename = secure_filename(file.filename)
            file_path = os.path.join(user_folder, filename)
            file.save(file_path)
            # Store relative path for database
            rel_path = os.path.join('uploads', sanitize_email(email), filename)
            file_paths.append(rel_path)
    
    file_path_str = ','.join(file_paths)

    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    if activity_id:
        try:
            cursor.execute(f"DELETE FROM {table_name_Pending} WHERE activity_id = ?", (activity_id,))
        except Exception as delete_error:
            flash(f"Error while removing old entry: {str(delete_error)}", 'error')
    conn.commit()
    conn.close()

    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    try:
        if activity_id:
            try:
                cursor.execute(f"DELETE FROM {table_name} WHERE id = ?", (activity_id,))
                               
                # Now insert using same ID explicitly
                cursor.execute(f'''
                    INSERT INTO {table_name}
                    (id, email, schoolname, CategoryType, academic_Year, category, subcategory, admin_research_type, deep_option, activity_date, title, description, current_stage, file_path, status, points, author_position, submit_date, journal_id, author_name, ProjectPerCount, original_points, zero_point_reason, Goal_name, Paper_name, subject_name, subject_code)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,?,?)
                ''', (int(activity_id), email, schoolname, categoryType, academic_Year, category, subcategory, admin_research_type, deep_option, activity_date, title, description, current_stage, file_path_str, status, points, author_position, submit_date, journal_ISSN_id, author_name, personCount, original_points, zero_point_reason, Goal_name, Paper_name, subject_name, subject_code))
            except Exception as e:
                flash(f"Failed to update existing activity with same ID: {str(e)}", 'error')
        else:
            # Normal insert, let SQLite auto-generate the ID
            cursor.execute(f'''
                INSERT INTO {table_name} (email, schoolname, CategoryType, academic_Year, category, subcategory, admin_research_type, deep_option, activity_date, title, description, current_stage, file_path, status, points, author_position, submit_date, journal_id, author_name, ProjectPerCount,original_points, zero_point_reason, Goal_name, Paper_name, subject_name, subject_code)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?,?,?)
            ''', (email, schoolname, categoryType, academic_Year, category, subcategory, admin_research_type, deep_option, activity_date, title, description, current_stage, file_path_str, status, points, author_position, submit_date, journal_ISSN_id, author_name, personCount,original_points, zero_point_reason, Goal_name, Paper_name, subject_name, subject_code))
                   
        conn.commit()
               
        # Get the activity ID (either the one provided or the last inserted ID)
        if not activity_id:
            activity_id = cursor.lastrowid
                   
        # Create pending activity entry
        # conn_status = sqlite3.connect('Activitystatus.db')
        # cursor_status = conn_status.cursor()
               
        # # Create the pending activities table if it doesn't exist
        # cursor_status.execute(f'''
        # CREATE TABLE IF NOT EXISTS {table_name_Pending} (
        #     id INTEGER PRIMARY KEY AUTOINCREMENT,
        #     email TEXT NOT NULL,
        #     activity_id INTEGER NOT NULL,
        #     schoolname TEXT NOT NULL,
        #     title TEXT NOT NULL,
        #     Category TEXT NOT NULL,
        #     points INTEGER NOT NULL,
        #     report_status TEXT,
        #     comments TEXT,
        #     Report_date TEXT,
        #     rating REAL
        # )
        # ''')
               
        # # Insert into pending activities
        # cursor_status.execute(f'''
        # INSERT INTO {table_name_Pending} (
        #     email, activity_id, schoolname, title, category, points, report_status, comments, Report_date
        # ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        # ''', (email, activity_id, schoolname, title, category, points, 'Pending', '', submit_date))
               
        # conn_status.commit()
        # conn_status.close()
               
        # Create notification in database
        create_notification(
            sender_email=email,
            sender_school=schoolname,
            User_type=categoryType,
            activity_title=title,
            activity_submit_date=submit_date,
            message=f"Notification on {submit_date}  : '{title}'."
        )
               
        # Send email notification
        send_activity_notification_email(email, schoolname, title, category, points, submit_date)
               
        flash('Activity submitted successfully!', 'success')
    except Exception as e:
        flash(f'An error occurred while submitting the activity: {str(e)}', 'error')
    finally:
        conn.close()

    return redirect('/dashboard/employee')

@app.route('/submit_activity_dean', methods=['POST'])
def submit_activity_dean():
    activity_id = request.form.get('activity_id')
    email = request.form['email']
    schoolname = request.form['ADschoolname']
    deanType = request.form['deanType']
    academic_Year = request.form.get('academic_year', '')
    category = request.form['category']
    subcategory = request.form.get('subcategory')
    
    admin_research_type = request.form.get('admin_research_type')
    deep_option = request.form.get('criticality_detail')
    activity_date = request.form['activity_date']
    title = request.form['title']
    description = request.form['description']
    current_stage = request.form['current_stage']
    status = request.form['status']
    author_position = request.form.get('author_position')
    submit_date = request.form.get('submit_date')
    others_project_stage = request.form.get('others_project_stage')
    others_point = request.form.get('others_point')
    journal_ISSN_id = request.form.get('journal_ISSN_id')
    subject_code = request.form.get('subject_code')
    subject_name = request.form.get('subject_name')

    if not submit_date or submit_date == "None":
        submit_date = datetime.now().strftime('%Y-%m-%d')
    
    # Journal ISSN ID validation - only for Research Journal Articles
    if journal_ISSN_id:
        # Ensure it's treated as string and strip any whitespace
        journal_ISSN_id = str(journal_ISSN_id).strip().upper()
        
        # Only validate if it's a Research Journal Article
        if (category == 'Research' and 
            subcategory == 'Journal Articles (refer criticality calculation for point distribution)'):
            if not re.match(r'^[0-9\-X]+$', journal_ISSN_id):
                flash('Journal ISSN ID can only contain numbers, hyphens, and the letter X', 'error')
                return redirect(request.url)
    elif (category == 'Research' and 
          subcategory == 'Journal Articles (refer criticality calculation for point distribution)'):
        # Journal ISSN ID is required for Research Journal Articles
        flash('Journal ISSN ID is required for Research Journal Articles', 'error')
        return redirect(request.url)
    
    author_name = request.form.get('author_name')
    Goal_name = request.form.get('Goal_name')
    Paper_name = request.form.get('Paper_name')

    author_multiplier_Teaching = {
        'One Author only': 1.0,
        'First Author': 0.75,
        'Second Author': 0.5,
        'Rest any other positions (up to 6 positions) ': 0.3
    }

    # Get the points based on the selected category and subcategory
    points = 0
    base_points = 0
    points_dict_teaching = {
        'Teaching': {
            '60/75 Hours per subject/lab/studio module': {
                'Total average feedback of 4.5/5' : 400,
                '60 Hours per subject with total average feedback between 4.0 and 4.5 out of 5' : 250
            },
            'Applicable to content and lecture time with partner universities (minimum 4 hours, in person)': 600,
            'Applicable to e-content and lecture time with partner universities (minimum 3 hours, online)': 375,
            'E-learning content: Development of e-learning courses on Woxsen Metaverse platform or video for e-Woxsen portal':500,
            'E-learning content: Development of e-learning courses available on in-house or external platforms such as Udemy, Coursera, Swayam, among others (please refer to NAAC for the same) Per course: minimum of 10 hours Holistic development of the course' : 300,
            'E-learning Coordinator - e-learning management, coordination with the platform ensuring the development of content and delivery of material as per the agreed timetable by the concerned faculty': 800
        },
        'Research': {
            'Research admin load to mentor students for their graduation criteria of research (subject to successful publication as per the criteria)': 150,
            'Whitepaper (only 1 in academic year)': 500,
            'Journal Articles (refer criticality calculation for point distribution)': {
                'SCOPUS Q4, UGC CARE (School of Business, Technology, Sciences, Liberal Arts and Humanities)': 300,
                'UGC CARE (School of Design, Law, Architecture and Planning)': 500,
                'SCOPUS Q4 (School of Design, Law, Architecture and Planning)': 650,
                'ABDC C, IF 0 – 1 (SCI/SSCI/SCI-E)': 900,
                'ABDC B, IF 1.01-4 (SCI/SSCI/SCI-E), SCOPUS Q3, Q2': 1200,
                'ABDC A, IF 4.01(SCI/SSCI/SCI-E) and above, SCOPUS Q1': 1700,
                'FT 50, ADBC A* , TRANSACTIONS, Journal with H-index above 800 (SJR)': 2500
            },
            'CASE Writings (refer criticality calculation for point distribution)': {
                'CASE (HBR/ IVEY/ DARDEN/ Emerald/ Kellog/Any other with rigorous peer review)': 1700,
                'Case Centre': 300
            },
            'Conference Proceeding – Faculty Publication': {
                'Conference Proceeding (UGC Care)': 250,
                'Conference Proceeding (SCOPUS)': 400,
                'Conference Proceeding (AOM/AMA/AMS/EMA/MSI or any such top global prestigious agencies)': 1200
            },
            'BOOKS (refer criticality calculation for point distribution)': {
                'Book EDITED': 600,
                'BOOK AUTHORED': 1000,
                'Book Chapter SCOPUS (Maximum 5 book chapters per Faculty)': 300
            },
            'INTELLECTUAL PROPERTY RIGHTS': {
                'Design Registration': 350,
                'Copyrights/ Trademarks': 250,
                'Patent Published (financial support will be given on case to case basis, prior approval)': 550,
                'Patent Granted': 1250
            },
            'RESEARCH CONSULTANCY': {
                'With Funds': 250,
                'Without Funds (Use Cases)':800
            },
            'GOVT FUNDING': {
                'Project Sanctioned (Applicable Only For Project Sanctioned Year)':100,
                'Project (Ongoing)':500
            },
            'PHD Scholar Supervision': {
                'Scholar yet to appear Coursework': 150,
                'Scholar cleared Coursework':200,
                'Scholar cleared Research Proposal Presentation':350,
                'Scholar Cleared Synopsis Presentation': 500,
                'Scholar Submitted Thesis': 1000
            },
            'FDP Programs': {
                'Program with a total revenue generation of minimum Rs. 10,000/- and above':150
            }
        },
        'Executive Education & Consulting': {
            'Organize and drive Executive Education programmes for a minimum revenue of INR 10,00,000/- net (per program)':2200,
            'Industry conference and networking participation':80,
            'Joint Projects and Research Programs:Collaborate with corporate partners and academic institutions to develop and implement joint projects, initiatives, and research programs':150,
            'MDP / EDP / Corporate Training / Consultancy Projects - Identify business opportunities from the schools domain and create training programs for the industry. Approach industries and professionals to pitch and close deals for such training programs':600,
            'School Endowment: Identify organizations or people, pitch and close deals for school endowment fund (Up to Rs.2 Cr)': 4000 ,
            'School Endowment: Identify organizations or people, pitch and close deals for school endowment fund (Rs.2 Cr – Rs.5 Cr)': 6000 ,
            'School Endowment: Identify organizations or people, pitch and close deals for school endowment fund (Rs. 5 Cr & Above)': 8000,
            'Program management + Curriculum development - Executive Education': 100
        },
        'Administration': {
            '2 workshops (4 hours each) OR 8 hours for events that can be lecture series, brainstorming sessions, agglomeration of such type of events resulting for 8 hours of duration':120,
            'Conference in capacity of convener (Non Scopus Proceeding)':180,
            'Conference in capacity of co-convener (Non Scopus Proceeding)':120,
            'Conference in capacity of team member (with documented contributions) (Non Scopus Proceeding)':40,
            'Conference in capacity of convener (Scopus Proceeding)':300,
            'Conference in capacity of co-convener (Scopus Proceeding)':250,
            'Conference in capacity of team member (with documented contributions) (Scopus Proceeding)':80,
            'Assisting faculties for MOU collaborations, accreditations, and any other related administrative tasks, without being the member in- charge of the task':50,
            'Per MOU signed as leading member and activation of the same with at least 2 tangible activities':150,
            'Ensuring the MOU has been operationalized and produced at least 2 tangible outcomes which may be reflected in other components of the KRA':60,
            'Student club patron (ensuring a minimum of 8 activities per academic year)':200,
            'NAAC Coordinator (School)':600,
            'IQA Co-ordinator':350,
            'IQA Auditor':100,
            'AACSB/EFMD/AMBA/ABET/Other International accreditations (each,subject to successful progress) team member subject to certified contribution by the Accreditation leader':750,
            'IIC/ARIIA/NIRF/ǪS (each, subject to successful progress) team member':750,
            'Support in student competitions (International- top 3)':350,
            'Support in student competitions (International - winner)':550,
            'Organising or Supporting in student competitions (National-top 3)':280,
            'Admission interviews (per-interview)':20,
            'External sessions organised by the admissions team':50,
            'Faculty intrapreneurship (per company registration and revenue generation of minimum INR 3,00,000/-)':300,
            'Government engagement through events/initiatives not covered in other headers':300,
            'COE co-chair (subject to meeting at least 60% of the required COE KRAs)':2000,
            'Chair Professorship – holder (subject to meeting at least 40% of the required Chair KRAs)':2000,
            'Program Directors: curriculum development, appointment of visiting faculty, measuring outcomes of full time/visiting/adjunct faculty, development of delivery techniques, corporate alignment within the curriculum, measuring program and course outcomes and student progression':1800,
            'Area Chairs':1200,
            'Examinations Coordinator':300,
            'Examinations assistance (per school)':150,
            'Faculty Lab in charge':400,
            'Faculty in charge of Entrepreneurial activities and Trade Tower liaison':250
        },
        'ERS': {
            'Cohort of 2 major ERS activities linked to SDGs': 1800,
            'Cohort of 1 minor ERS activities linked to SDGs':600,
            'ERS Committee member':100
        },
    }
    
    if category in points_dict_teaching:
        category_data = points_dict_teaching[category]
        if subcategory == "Others":
            base_points = others_point
            deep_option = others_project_stage
        else:
            if isinstance(category_data, dict) and subcategory in category_data:
                subcat_data = category_data[subcategory]
                if isinstance(subcat_data, dict):
                    # For 'Research / Publication'
                    if admin_research_type in subcat_data:
                        admin_data = subcat_data[admin_research_type]
                        if isinstance(admin_data, dict):
                            if deep_option in admin_data:
                                base_points = admin_data[deep_option]
                        else:
                            base_points = admin_data
                else:
                    base_points = subcat_data

    zero_point_reason = ""
    if category == 'Teaching' and current_stage != 'Completed':
        points = 0
        zero_point_reason = f"Current Stage is '{current_stage}', points only awarded when 'Completed'."
    elif category == 'Teaching' and subcategory == '60/75 Hours per subject/lab/studio module' and current_stage == 'Completed':
        # Check if user has already submitted this type in the academic year and its status
        conn_check = sqlite3.connect('database.db')
        cursor_check = conn_check.cursor()
        table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        
        try:
            # First, get all activities with same subject code and completed status
            cursor_check.execute(f'''
                SELECT id FROM {table_name_check} 
                WHERE category = ? AND subcategory = ? AND current_stage = ? AND academic_Year = ? 
                AND subject_code = ?
            ''', ('Teaching', '60/75 Hours per subject/lab/studio module', 'Completed', academic_Year, subject_code))
            
            existing_activities = cursor_check.fetchall()
            
            if existing_activities:
                # Check the status of these activities in the status database
                conn_status_check = sqlite3.connect('Activitystatus.db')
                cursor_status_check = conn_status_check.cursor()
                
                table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                
                has_approved_or_pending = False
                
                for activity in existing_activities:
                    activity_id = activity[0]
                    
                    # Check if this activity is approved
                    try:
                        cursor_status_check.execute(f'SELECT id FROM {table_name_Approved} WHERE activity_id = ?', (activity_id,))
                        if cursor_status_check.fetchone():
                            has_approved_or_pending = True
                            break
                    except sqlite3.OperationalError:
                        pass  # Table doesn't exist
                    
                    # Check if this activity is pending
                    try:
                        cursor_status_check.execute(f'SELECT id FROM {table_name_Pending} WHERE activity_id = ?', (activity_id,))
                        if cursor_status_check.fetchone():
                            has_approved_or_pending = True
                            break
                    except sqlite3.OperationalError:
                        pass  # Table doesn't exist
                
                conn_status_check.close()
                
                if has_approved_or_pending:
                    points = 0
                    zero_point_reason = f"You have already submitted '{subject_code} for {subject_name}' with 'Completed' status in this academic year and it is either approved or pending review. You can only resubmit if the previous submission was rejected."
                    flash(f'You have already submitted "{subject_code} for {subject_name}" with completed status in this academic year and it is either approved or pending review. You can only resubmit if the previous submission was rejected.', 'error')
                    conn_check.close()
                    return redirect('/dashboard/employee')  # or appropriate redirect
                else:
                    # All existing activities are rejected, allow normal point calculation
                    if author_position:
                        multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                        points = int(float(base_points) * multiplier)
                    else:
                        points = base_points
            else:
                # No existing activities with this subject code, allow normal point calculation
                if author_position:
                    multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                    points = int(float(base_points) * multiplier)
                else:
                    points = base_points
                    
        except Exception as e:
            print(f"Error checking teaching module status: {e}")
            # In case of error, allow submission but log the issue
            if author_position:
                multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                points = int(float(base_points) * multiplier)
            else:
                points = base_points
        finally:
            conn_check.close()
    elif category == 'Media':
        conn_check = sqlite3.connect('database.db')
        cursor_check = conn_check.cursor()
        table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        try:
            cursor_check.execute(f'''
                SELECT COUNT(*) FROM {table_name_check} WHERE category = ? AND academic_Year = ?
            ''', ('Media', academic_Year))
                       
            result = cursor_check.fetchone()
            media_count = result[0] if result else 0
            if media_count >= 5:
                points = 0
                zero_point_reason = "Exceeded limit of 5 Media activities in academic year"
            else:
                points = 50  # Fixed points for Media category
        except Exception as e:
            print(f"Error checking media count: {e}")
            points = 50  # Default to 50 if check fails
        finally:
            conn_check.close()
    elif category == 'Policy':
        try:
            if others_point:
                points = int(float(others_point))
                base_points = points
            else:
                points = 0
                base_points = 0
        except Exception as e:
            print(f"Error parsing Policy points: {e}")
            points = 0
            base_points = 0
        zero_point_reason = ""
    elif (category == 'Research' and
        subcategory == 'Whitepaper (only 1 in academic year)'):
        conn_check = sqlite3.connect('database.db')
        cursor_check = conn_check.cursor()
        table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        try:
            cursor_check.execute(f'''
                SELECT COUNT(*) FROM {table_name_check} WHERE category = ? AND subcategory = ? AND academic_Year = ?
            ''', ('Research', 'Whitepaper (only 1 in academic year)', academic_Year))
                           
            result = cursor_check.fetchone()
            whitepaper_count = result[0] if result else 0
            if whitepaper_count >= 1:
                points = 0
                zero_point_reason = "Exceeded limit of 1 whitepapers in academic year"
            else:
                if (category == 'Research' and current_stage in ['Accepted / Impress', 'Submitted / In Review']):
                    points = 0
                    zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
                else:
                    if author_position:
                        multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                        points = int(float(base_points) * multiplier)
                    else:
                        points = base_points
        except Exception as e:
            print(f"Error checking whitepaper count: {e}")
        finally:
            conn_check.close()
    elif (category == 'Research' and
        subcategory == 'BOOKS (refer criticality calculation for point distribution)'):
        conn_check = sqlite3.connect('database.db')
        cursor_check = conn_check.cursor()
        table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        try:
            cursor_check.execute(f'''
                SELECT COUNT(*) FROM {table_name_check} WHERE category = ? AND subcategory = ? AND academic_Year = ?
            ''', ('Research', 'BOOKS (refer criticality calculation for point distribution)', academic_Year))
                           
            result = cursor_check.fetchone()
            books_count = result[0] if result else 0
            if books_count >= 2:
                points = 0
                zero_point_reason = "Exceeded limit of 2 books in academic year"
            else:
                if (category == 'Research' and current_stage in ['Accepted / Impress', 'Submitted / In Review']):
                    points = 0
                    zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
                else:
                    if author_position:
                        multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                        points = int(float(base_points) * multiplier)
                    else:
                        points = base_points
        except Exception as e:
            print(f"Error checking books count: {e}")
        finally:
            conn_check.close()
    elif (category == 'Research' and
        current_stage in ['Accepted / Impress', 'Submitted / In Review']):
        points = 0
        zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
    elif (category == 'Administration' and 
        subcategory in ['COE co-chair (subject to meeting at least 60% of the required COE KRAs)',
                        'Chair Professorship – holder (subject to meeting at least 40% of the required Chair KRAs)',
                        'Program Directors: curriculum development, appointment of visiting faculty, measuring outcomes of full time/visiting/adjunct faculty, development of delivery techniques, corporate alignment within the curriculum, measuring program and course outcomes and student progression',
                        'Area Chairs']):
        # Check submission count for this specific Administration subcategory in the academic year
        conn_check = sqlite3.connect('database.db')
        cursor_check = conn_check.cursor()
        table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        
        try:
            # Count existing submissions for this specific subcategory in this academic year
            cursor_check.execute(f'''
                SELECT COUNT(*) FROM {table_name_check} 
                WHERE category = ? AND subcategory = ? AND academic_Year = ? AND email = ?
            ''', ('Administration', subcategory, academic_Year, email))
            
            submission_count = cursor_check.fetchone()[0]
            
            # Maximum 12 submissions per academic year for these subcategories
            if submission_count >= 12:
                points = 0
                zero_point_reason = f"Maximum limit of 12 submissions reached for '{subcategory}' in academic year {academic_Year}"
                flash(f'Maximum limit of 12 submissions reached for "{subcategory}" in academic year {academic_Year}', 'error')
                conn_check.close()
                return redirect('/dashboard/associate_dean')
            else:
                # Calculate points divided by 12 for each submission
                if subcategory == 'COE co-chair (subject to meeting at least 60% of the required COE KRAs)':
                    points_per_submission = 167 if submission_count < 8 else 166  # 166 points per submission
                elif subcategory == 'Chair Professorship – holder (subject to meeting at least 40% of the required Chair KRAs)':
                    points_per_submission = 167 if submission_count < 8 else 166  # 166 points per submission  
                elif subcategory == 'Program Directors: curriculum development, appointment of visiting faculty, measuring outcomes of full time/visiting/adjunct faculty, development of delivery techniques, corporate alignment within the curriculum, measuring program and course outcomes and student progression':
                    points_per_submission = 150  # 150 points per submission
                elif subcategory == 'Area Chairs':
                    points_per_submission = 100  # 100 points per submission
                
                # Apply author position multiplier if applicable
                if author_position:
                    multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                    points = int(float(points_per_submission) * multiplier)
                else:
                    points = points_per_submission
                
        except Exception as e:
            print(f"Error checking Administration subcategory submission count: {e}")
            # In case of error, don't allow submission to be safe
            points = 0
            zero_point_reason = "Error checking submission limit"
        finally:
            conn_check.close()
    else:
        if author_position:
            multiplier = author_multiplier_Teaching.get(author_position, 1.0)
            points = int(float(base_points) * multiplier)
        else:
            points = base_points
            
    original_points = base_points

    # Create user folder if it doesn't exist
    user_folder = os.path.join(app.config['UPLOAD_FOLDER'], sanitize_email(email))
    if not os.path.exists(user_folder):
        os.makedirs(user_folder)

    # Handle file uploads
    files = request.files.getlist('files[]')
    print("Files received:", files)
    file_paths = []
       
    for file in files:
        if file and file.filename and allowed_file(file.filename):
            filename = secure_filename(file.filename)
            file_path = os.path.join(user_folder, filename)
            file.save(file_path)
            # Store relative path for database
            rel_path = os.path.join('uploads', sanitize_email(email), filename)
            file_paths.append(rel_path)
    
    file_path_str = ','.join(file_paths)

    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    if activity_id:
        try:
            cursor.execute(f"DELETE FROM {table_name_Pending} WHERE activity_id = ?", (activity_id,))
        except Exception as delete_error:
            flash(f"Error while removing old entry: {str(delete_error)}", 'error')
    conn.commit()
    conn.close()
       
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    try:
        if activity_id:
            try:
                cursor.execute(f"DELETE FROM {table_name} WHERE id = ?", (activity_id,))
                               
                # Now insert using same ID explicitly
                cursor.execute(f'''
                    INSERT INTO {table_name}
                    (id, email, schoolname, deanType, academic_Year, category, subcategory, admin_research_type, deep_option, activity_date, title, description, current_stage, file_path, status, points, author_position, submit_date, journal_id, author_name, original_points, zero_point_reason, Goal_name, Paper_name, subject_name, subject_code)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                ''', (int(activity_id), email, schoolname, deanType, academic_Year, category, subcategory, admin_research_type, deep_option, activity_date, title, description, current_stage, file_path_str, status, points, author_position, submit_date, journal_ISSN_id, author_name, original_points, zero_point_reason, Goal_name, Paper_name, subject_name, subject_code ))
            except Exception as e:
                flash(f"Failed to update existing activity with same ID: {str(e)}", 'error')
        else:
            # Normal insert, let SQLite auto-generate the ID
            cursor.execute(f'''
                INSERT INTO {table_name}
                (email, schoolname, deanType, academic_Year, category, subcategory, admin_research_type, deep_option, activity_date, title, description, current_stage, file_path, status, points, author_position, submit_date, journal_id, author_name, original_points, zero_point_reason, Goal_name, Paper_name,  subject_name, subject_code)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (email, schoolname, deanType, academic_Year, category, subcategory, admin_research_type, deep_option, activity_date, title, description, current_stage, file_path_str, status, points, author_position, submit_date, journal_ISSN_id, author_name, original_points, zero_point_reason, Goal_name, Paper_name, subject_name, subject_code))
                   
        conn.commit()
               
        # Get the activity ID (either the one provided or the last inserted ID)
        if not activity_id:
            activity_id = cursor.lastrowid
                   
        # Create pending activity entry
        # conn_status = sqlite3.connect('Activitystatus.db')
        # cursor_status = conn_status.cursor()
               
        # # Create the pending activities table if it doesn't exist
        # cursor_status.execute(f'''
        # CREATE TABLE IF NOT EXISTS {table_name_Pending} (
        #     id INTEGER PRIMARY KEY AUTOINCREMENT,
        #     email TEXT NOT NULL,
        #     activity_id INTEGER NOT NULL,
        #     schoolname TEXT NOT NULL,
        #     title TEXT NOT NULL,
        #     Category TEXT NOT NULL,
        #     points INTEGER NOT NULL,
        #     report_status TEXT,
        #     comments TEXT,
        #     Report_date TEXT,
        #     rating REAL
        # )
        # ''')
               
        # # Insert into pending activities
        # cursor_status.execute(f'''
        # INSERT INTO {table_name_Pending} (
        #     email, activity_id, schoolname, title, category, points, report_status, comments, Report_date
        # ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        # ''', (email, activity_id, schoolname, title, category, points, 'Pending', '', submit_date))
               
        # conn_status.commit()
        # conn_status.close()
               
        # Create notification in database
        create_notification(
            sender_email=email,
            sender_school=schoolname,
            User_type=deanType,
            activity_title=title,
            activity_submit_date=submit_date,
            message=f"Notification on {submit_date}  : '{title}'."
        )
               
        # Send email notification
        send_activity_notification_email(email, schoolname, title, category, points, submit_date)
               
        flash('Vice Dean Activity submitted successfully!', 'success')
    except Exception as e:
        flash(f'An error occurred while submitting the activity: {str(e)}', 'error')
    finally:
        conn.close()

    return redirect('/dashboard/associate_dean')
    

@app.route('/employee/<email>')
def view_employee(email):
    dean_type = session.get('dean_type')
    
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    # First try to find in employees table
    cursor.execute("SELECT * FROM employees WHERE email = ?", (email,))
    employee = cursor.fetchone()
    
    if employee:
        # This is a regular employee
        table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{employee[5]}'
        school = employee[5]
    else:
        # Try to find in deans table (associate dean)
        cursor.execute("SELECT * FROM deans WHERE email = ? AND school = ?", (email, session['school']))
        employee = cursor.fetchone()
        
        if employee:
            # This is an associate dean
            table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{employee[6]}'
            school = employee[6]
        else:
            flash('Employee not found', 'error')
            return redirect(url_for('dean_dashboard'))

    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? ORDER BY submit_date DESC', (email,))
        activities = cursor.fetchall()
    except sqlite3.OperationalError:
        activities = []
    
    conn.close()

    # Get activity status information
    conn = sqlite3.connect('Activitystatus.db')
    cursor1 = conn.cursor()
    safe_email = email.replace("@", "_").replace(".", "_")
    table_name_Approved = f'approved_activities_{safe_email}_{school}'
    table_name_Pending = f'pending_activities_{safe_email}_{school}'
    table_name_Rejected = f'rejected_activities_{safe_email}_{school}'
    
    try:
        cursor1.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ?', (email,))
        approved = cursor1.fetchall()
        
        cursor1.execute(f'SELECT * FROM {table_name_Pending} WHERE email = ?', (email,))
        pending = cursor1.fetchall()
        
        cursor1.execute(f'SELECT * FROM {table_name_Rejected} WHERE email = ?', (email,))
        rejected = cursor1.fetchall()
    except sqlite3.OperationalError:
        approved = []
        pending = []
        rejected = []
    
    conn.close()
    
    return render_template('employee_detail.html', 
                            employee=employee, 
                            activities=activities,
                            dean_type=dean_type,
                            approved=approved,
                            pending=pending,
                            rejected=rejected)

# Add this function to sanitize file paths
def normalize_path(path):
    """Normalize file paths to use forward slashes regardless of OS"""
    return path.replace('\\', '/')

# Update the uploaded_file route
@app.route('/uploads/<path:filename>')
def uploaded_file(filename):
    # This route should handle the full path including user directories
    directory, file = os.path.split(filename)
    return send_from_directory(os.path.join(app.config['UPLOAD_FOLDER'], directory), file)

# Update the static_uploads route to correctly handle paths
@app.route('/static/uploads/<path:filename>')
def static_uploads(filename):
    # Normalize the path to handle both forward and backslashes
    filename = normalize_path(filename)
    # Remove any duplicate 'uploads' in the path
    if filename.startswith('uploads/'):
        filename = filename[8:]  # Remove the leading 'uploads/'
    return send_from_directory(app.config['UPLOAD_FOLDER'], filename)

@app.route('/activity/<int:activity_id>/<email>/<school>')
def activity_detail(activity_id, email, school):
    dean_type = session.get('dean_type')
    if(dean_type == 'Vice Dean'):
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        cursor.execute("SELECT * FROM employees WHERE email = ?", (email,))
        employee = cursor.fetchone()

        if not employee:
            flash('Employee not found', 'danger')
            return redirect('/dashboard/associate_dean')

        table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        try:
            cursor.execute(f'SELECT * FROM {table_name} WHERE id = ?', (activity_id,))
            activity = cursor.fetchone()
            
            if not activity:
                flash("Activity not found", "danger")
                return redirect('/dashboard/associate_dean')
                
            # Process file paths to include user directory
            file_path_str = activity[13] if activity and len(activity) > 13 else ''
            file_paths = []
            
            if file_path_str:
                for path in file_path_str.split(','):
                    if path.strip():
                        # Keep the full path including the user directory
                        sanitized_email = sanitize_email(email)
                        file_paths.append(os.path.join(sanitized_email, os.path.basename(path.strip())))
        except sqlite3.OperationalError:
            flash("Activity not found", "danger")
            return redirect('/dashboard/associate_dean')
        conn.close()
        
        conn = sqlite3.connect('Activitystatus.db')
        cursor = conn.cursor()
        approved = None
        pending = None
        rejected = None

        try:
            cursor.execute(f'SELECT * FROM approved_activities_{email.replace("@", "_").replace(".", "_")}_{school} WHERE activity_id = ?', (activity_id,))
            approved = cursor.fetchone()
            
            cursor.execute(f'SELECT * FROM pending_activities_{email.replace("@", "_").replace(".", "_")}_{school} WHERE activity_id = ?', (activity_id,))
            pending = cursor.fetchone()
            
            cursor.execute(f'SELECT * FROM rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school} WHERE activity_id = ?', (activity_id,))
            rejected = cursor.fetchone()
        except sqlite3.OperationalError:
            pass

        buttons_disabled = approved is not None or pending is not None or rejected is not None

        conn.close()
    else:
        # Handle both employees and deans for Dean users
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        
        # First try to find in employees table
        cursor.execute("SELECT * FROM employees WHERE email = ?", (email,))
        employee = cursor.fetchone()
        
        # If not found in employees, try deans table
        if not employee:
            cursor.execute("SELECT * FROM deans WHERE email = ?", (email,))
            employee = cursor.fetchone()

        if not employee:
            flash('Employee not found', 'danger')
            return redirect('/dashboard/dean')

        table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        try:
            cursor.execute(f'SELECT * FROM {table_name} WHERE id = ?', (activity_id,))
            activity = cursor.fetchone()
            
            if not activity:
                flash("Activity not found", "danger")
                return redirect('/dashboard/dean')
                
            # Process file paths to include user directory
            file_path_str = activity[13] if activity and len(activity) > 13 else ''
            file_paths = []
            
            if file_path_str:
                for path in file_path_str.split(','):
                    if path.strip():
                        # Keep the full path including the user directory
                        sanitized_email = sanitize_email(email)
                        file_paths.append(os.path.join(sanitized_email, os.path.basename(path.strip())))
        except sqlite3.OperationalError:
            flash("Activity not found", "danger")
            return redirect('/dashboard/dean')
        conn.close()
        
        conn = sqlite3.connect('Activitystatus.db')
        cursor = conn.cursor()
        approved = None
        pending = None
        rejected = None

        try:
            cursor.execute(f'SELECT * FROM approved_activities_{email.replace("@", "_").replace(".", "_")}_{school} WHERE activity_id = ?', (activity_id,))
            approved = cursor.fetchone()
            
            cursor.execute(f'SELECT * FROM pending_activities_{email.replace("@", "_").replace(".", "_")}_{school} WHERE activity_id = ?', (activity_id,))
            pending = cursor.fetchone()
            
            cursor.execute(f'SELECT * FROM rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school} WHERE activity_id = ?', (activity_id,))
            rejected = cursor.fetchone()
        except sqlite3.OperationalError:
            pass

        buttons_disabled = approved is not None or pending is not None or rejected is not None

        conn.close()
    dean_type = session.get('dean_type')
    return render_template('employee_activity_detail.html', 
                          employee=employee, 
                          activity=activity, 
                          file_paths=file_paths,
                          approved=approved or [],
                          pending=pending or [],
                          rejected=rejected or [],
                          dean_type=dean_type,
                          buttons_disabled=buttons_disabled,
                          os=os)

@app.route('/approve_activity', methods=['POST'])
def approve_activity():
    email = request.form['email']
    schoolname = request.form['schoolname']
    activity_id = request.form['activity_id']
    title = request.form['title']
    Category = request.form['Category']
    SubCategory = request.form['SubCategory']
    points = request.form['points']
    report_status = request.form['report_status']
    activity_submit_date = request.form['activity_submit_date']
    comments = request.form.get('comments')  
    Report_date = datetime.now().strftime('%Y-%m-%d')
    rating = request.form['rating']

    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute(f'''
        UPDATE {table_name}
        SET points = ?
        WHERE id = ? AND email = ? AND schoolname = ?
    ''', (points, activity_id, email, schoolname))
    conn.commit()
    conn.close()
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    try:
        cursor.execute(f'''
            INSERT INTO {table_name_Approved} (email, schoolname, activity_id, title, Category, points, report_status, comments, Report_date, rating)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (email, schoolname, activity_id, title, Category, points, report_status, comments, Report_date, rating))
        conn.commit()
        
        # Send email notification
        send_activity_status_email(
            employee_email=email,
            activity_title=title,
            status="Approved",
            comments=comments,
            points=points
        )
        
        flash('Activity approved successfully!', 'success')
    except Exception as e:
        flash(f'An error occurred while approving the activity: {str(e)}', 'error')
    finally:
        conn.close()
    dean_type = session.get('dean_type')
    if(dean_type == 'Vice Dean'):
        return redirect(url_for('view_employee', email=email))  
    else:
        return redirect(url_for('view_employee', email=email)) 

@app.route('/request_changes', methods=['POST'])
def request_changes():
    email = request.form['email']
    schoolname = request.form['schoolname']
    activity_id = request.form['activity_id']
    title = request.form['title']
    Category = request.form['Category']
    SubCategory = request.form['SubCategory']
    points = request.form['points']
    report_status = request.form['report_status']
    activity_submit_date = request.form['activity_submit_date']
    comments = request.form.get('comments') 
    Report_date = datetime.now().strftime('%Y-%m-%d')
    rating = request.form['rating']

    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute(f'''
        UPDATE {table_name}
        SET points = ?
        WHERE id = ? AND email = ? AND schoolname = ?
    ''', (points, activity_id, email, schoolname))
    conn.commit()
    conn.close()
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    try:
        cursor.execute(f'''
            INSERT INTO {table_name_Pending} (email, schoolname, activity_id, title, Category, points, report_status, comments, Report_date, rating)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (email, schoolname, activity_id, title, Category, points, report_status, comments, Report_date, rating))
        conn.commit()
        
        # Send email notification
        send_activity_status_email(
            employee_email=email,
            activity_title=title,
            status="Request Changes",
            comments=comments,
            points=points
        )
        
        flash('Changes requested successfully!', 'success')
    except Exception as e:
        flash(f'An error occurred while requesting changes: {str(e)}', 'error')
    finally:
        conn.close()
    dean_type = session.get('dean_type')
    if(dean_type == 'Vice Dean'):
        return redirect(url_for('view_employee', email=email))  
    else:
        return redirect(url_for('view_employee', email=email))

@app.route('/reject_activity', methods=['POST'])
def reject_activity():
    email = request.form['email']
    schoolname = request.form['schoolname']
    activity_id = request.form['activity_id']
    title = request.form['title']
    Category = request.form['Category']
    SubCategory = request.form['SubCategory']
    points = request.form['points']
    report_status = request.form['report_status']
    activity_submit_date = request.form['activity_submit_date']
    comments = request.form.get('comments')  
    Report_date = datetime.now().strftime('%Y-%m-%d')
    rating = request.form['rating']

    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute(f'''
        UPDATE {table_name}
        SET points = ?
        WHERE id = ? AND email = ? AND schoolname = ?
    ''', (points, activity_id, email, schoolname))
    conn.commit()
    conn.close()
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    try:
        cursor.execute(f'''
            INSERT INTO {table_name_Rejected} (email, schoolname, activity_id, title, Category, points, report_status, comments, Report_date, rating)
            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (email, schoolname, activity_id, title, Category, points, report_status, comments, Report_date, rating))
        conn.commit()
        
        # Send email notification
        send_activity_status_email(
            employee_email=email,
            activity_title=title,
            status="Rejected",
            comments=comments,
            points=points
        )
        
        flash('Activity rejected successfully!', 'success')
    except Exception as e:
        flash(f'An error occurred while rejecting the activity: {str(e)}', 'error')
    finally:
        conn.close()
    dean_type = session.get('dean_type')
    if(dean_type == 'Vice Dean'):
        return redirect(url_for('view_employee', email=email))  
    else:
        return redirect(url_for('view_employee', email=email))  


@app.route('/move_to_rejected', methods=['POST'])
def move_to_rejected():
    email = request.form['email']
    schoolname = request.form['schoolname']
    activity_id = request.form['activity_id']
    title = request.form['title']
    points = request.form.get('points')
    rating = request.form.get('rating')
    new_comments = request.form.get('comments', '').strip()
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute(f'''
        UPDATE {table_name}
        SET points = ?
        WHERE id = ? AND email = ? AND schoolname = ?
    ''', (points, activity_id, email, schoolname))
    conn.commit()
    conn.close()
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()

    # Get the approved activity
    cursor.execute(f"SELECT * FROM {table_name_Approved} WHERE activity_id = ?", (activity_id,))
    activity = cursor.fetchone()
    if activity:
        # Get columns (excluding 'id')
        cursor.execute(f"PRAGMA table_info({table_name_Rejected})")
        columns = [col[1] for col in cursor.fetchall() if col[1] != 'id']
        # Convert to list to modify
        activity_data = list(activity[1:])
        # Find the index of 'report_status' in columns
        if 'report_status' in columns:
            idx = columns.index('report_status')
            activity_data[idx] = 'Rejected'
        if 'points' in columns and points is not None:
            idx = columns.index('points')
            activity_data[idx] = points
        if 'rating' in columns and rating is not None:
            idx = columns.index('rating')
            activity_data[idx] = rating
        # Handle comments - use new comments if provided, otherwise keep existing
        if 'comments' in columns:
            idx = columns.index('comments')
            existing_comments = activity_data[idx] if idx < len(activity_data) else ''
            
            # Use new comments if provided, otherwise keep existing comments
            final_comments = new_comments if new_comments else existing_comments
            activity_data[idx] = final_comments

        insert_sql = f"INSERT INTO {table_name_Rejected} ({', '.join(columns)}) VALUES ({', '.join(['?']*len(columns))})"
        cursor.execute(insert_sql, activity_data)
        # Delete from approved table
        cursor.execute(f"DELETE FROM {table_name_Approved} WHERE activity_id = ?", (activity_id,))
        conn.commit()

        # Get final comments for email
        final_comments = new_comments if new_comments else (activity_data[columns.index('comments')] if 'comments' in columns else '')
        
        # Send email notification with comments
        send_activity_status_email(
            employee_email=email,
            activity_title=title,
            status="Rejected",
            comments=final_comments,
            points=points
        )

        flash('Activity moved to Rejected.', 'success')
    else:
        flash('Activity not found in Approved.', 'error')
    conn.close()
    dean_type = session.get('dean_type')
    if(dean_type == 'Vice Dean'):
        return redirect(url_for('view_employee', email=email))  
    else:
        return redirect(url_for('view_employee', email=email))  
    

@app.route('/move_to_approved', methods=['POST'])
def move_to_approved():
    email = request.form['email']
    schoolname = request.form['schoolname']
    activity_id = request.form['activity_id']
    title = request.form['title']
    # Get updated points and rating from the form
    points = request.form.get('points')
    rating = request.form.get('rating')
    new_comments = request.form.get('comments', '').strip()
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute(f'''
        UPDATE {table_name}
        SET points = ?
        WHERE id = ? AND email = ? AND schoolname = ?
    ''', (points, activity_id, email, schoolname))
    conn.commit()
    conn.close()
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()

    # Get the rejected activity
    cursor.execute(f"SELECT * FROM {table_name_Rejected} WHERE activity_id = ?", (activity_id,))
    activity = cursor.fetchone()
    if activity:
        # Get columns (excluding 'id')
        cursor.execute(f"PRAGMA table_info({table_name_Approved})")
        columns = [col[1] for col in cursor.fetchall() if col[1] != 'id']
        activity_data = list(activity[1:])

        # Update report_status, points, rating and comments if present
        if 'report_status' in columns:
            idx = columns.index('report_status')
            activity_data[idx] = 'Approved'
        if 'points' in columns and points is not None:
            idx = columns.index('points')
            activity_data[idx] = points
        if 'rating' in columns and rating is not None:
            idx = columns.index('rating')
            activity_data[idx] = rating
        if 'comments' in columns:
            idx = columns.index('comments')
            existing_comments = activity_data[idx] if idx < len(activity_data) else ''
            
            # Use new comments if provided, otherwise keep existing comments
            final_comments = new_comments if new_comments else existing_comments
            activity_data[idx] = final_comments

        insert_sql = f"INSERT INTO {table_name_Approved} ({', '.join(columns)}) VALUES ({', '.join(['?']*len(columns))})"
        cursor.execute(insert_sql, activity_data)
        # Delete from rejected table
        cursor.execute(f"DELETE FROM {table_name_Rejected} WHERE activity_id = ?", (activity_id,))
        conn.commit()

        # Get final comments for email
        final_comments = new_comments if new_comments else (activity_data[columns.index('comments')] if 'comments' in columns else '')

        send_activity_status_email(
            employee_email=email,
            activity_title=title,
            status="Approved",
            comments=final_comments,
            points=points
        )

        flash('Activity moved to Approved.', 'success')
    else:
        flash('Activity not found in Rejected.', 'error')
    conn.close()
    dean_type = session.get('dean_type')
    if(dean_type == 'Vice Dean'):
        return redirect(url_for('view_employee', email=email))  
    else:
        return redirect(url_for('view_employee', email=email))  


@app.route('/teaching_dashboard')
def teaching_dashboard():
    email=session['email']
    category = session.get('category') or session.get('dean_type')
    school=session['school']
    
    # Get the academic year from query parameter or use current academic year
    academic_year = request.args.get('academic_year', get_current_academic_year())
    
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM employees WHERE email = ?", (email,))
    employee = cursor.fetchone()
        
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'

    try:
        # Filter activities by academic year if provided, otherwise get all
        if academic_year:
            cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? AND academic_Year = ? ORDER BY submit_date DESC', 
                          (email, academic_year))
        else:
            cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? ORDER BY submit_date DESC', (email,))
            
        activities = cursor.fetchall()
        activity_count = len(activities)
    except sqlite3.OperationalError:
        # Table might not exist yet
        activities = []
        activity_count = 0
    conn.close()
    
    # Get activity IDs for the selected academic year
    activity_ids = [str(activity[0]) for activity in activities]
        
    conn = sqlite3.connect('Activitystatus.db')
    cursor1 = conn.cursor()
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        if activity_ids:
            # Use placeholders for the IN clause
            placeholders = ','.join(['?'] * len(activity_ids))
            
            # Get approved activities for the selected academic year
            cursor1.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ? AND activity_id IN ({placeholders})', 
                           [email] + activity_ids)
            approved = cursor1.fetchall()
            
            # Get pending activities for the selected academic year
            cursor1.execute(f'SELECT * FROM {table_name_Pending} WHERE email = ? AND activity_id IN ({placeholders})', 
                           [email] + activity_ids)
            pending = cursor1.fetchall()
            
            # Get rejected activities for the selected academic year
            cursor1.execute(f'SELECT * FROM {table_name_Rejected} WHERE email = ? AND activity_id IN ({placeholders})', 
                           [email] + activity_ids)
            rejected = cursor1.fetchall()
        else:
            approved = []
            pending = []
            rejected = []
        
        approved_count = len(approved)
        approved_points = sum(row[6] for row in approved if row[6] is not None)
        approved_Teaching_points = sum(row[6] for row in approved if row[5] == 'Teaching' and row[6] is not None)
        approved_Research_points = sum(row[6] for row in approved if row[5] == 'Research' and row[6] is not None)
        approved_Executive_points = sum(row[6] for row in approved if row[5] == 'Executive Education & Consulting' and row[6] is not None)
        approved_Administration_points = sum(row[6] for row in approved if row[5] == 'Administration' and row[6] is not None)
        approved_ERS_points = sum(row[6] for row in approved if row[5] == 'ERS' and row[6] is not None)
        pending_count = len(pending)
        rejected_count = len(rejected)
    except sqlite3.OperationalError:
        approved = []
        pending = []
        rejected = []
        approved_points = 0
        approved_Teaching_points = 0
        approved_Research_points = 0
        approved_Executive_points = 0
        approved_Administration_points = 0
        approved_ERS_points = 0
        approved_count = 0
        pending_count = 0
        rejected_count = 0
    conn.close()
    
    if 0 <= approved_points <= 6500:
        rating = 'Unsatisfactory'
        stars = 0
        Increment = 'N/A'
    elif 6501 <= approved_points <= 7500:
        rating = 'Effective'
        stars = 3
        Increment = '8%'
    elif 7501 <= approved_points <= 9000:
        rating = 'Highly Effective'
        stars = 4
        Increment = '11%'
    elif 9001 <= approved_points <= 11000:
        rating = 'Exceptional'
        stars = 5
        Increment = '15%'
    else:
        rating = 'Exceptional'
        stars = 5
        Increment = '15%'

    monthly_points = defaultdict(int)

    for approval in approved:
        activity_id = approval[2]
        points = approval[6]

        # Find the corresponding activity for date
        for activity in activities:
            if activity[0] == activity_id:
                date_str = activity[17]  
                if date_str and date_str.strip():  # Check if date_str is not empty
                    try:
                        date_obj = datetime.strptime(date_str, "%Y-%m-%d")
                        month_name = date_obj.strftime('%b')  # 'Jan', 'Feb', etc.
                        monthly_points[month_name] += points
                    except ValueError:
                        # Handle invalid date format
                        # print(f"Invalid date format: {date_str}")
                        continue
                else:
                    # Handle empty or None date - you might want to skip or use a default
                    # print(f"Empty date found for activity {activity_id}")
                    continue

    # Ensure all months are present (even if 0)
    months_ordered = ['Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May']
    monthly_trend = [monthly_points.get(month, 0) for month in months_ordered]
    total_possible_points = 11000
    teaching_pct = approved_Teaching_points / total_possible_points
    research_pct = approved_Research_points / total_possible_points
    admin_pct = approved_Administration_points / total_possible_points
    exec_pct = approved_Executive_points / total_possible_points
    ers_pct = approved_ERS_points / total_possible_points
    total_earned_points = (
    approved_Teaching_points +
    approved_Research_points +
    approved_Executive_points +
    approved_Administration_points +
    approved_ERS_points
    )
    total_target = 11000
    percentage_complete = (approved_points / total_target) * 100
    processed_ids = set([a[2] for a in approved] + [p[2] for p in pending] + [r[2] for r in rejected])
    
    return render_template('Teaching_Dashboard.html',
                            activities = activities, 
                            activity_count=activity_count,
                            approved=approved,
                            approved_count=approved_count,
                            approved_points=approved_points,
                            approved_Teaching_points=approved_Teaching_points,
                            approved_Research_points=approved_Research_points,
                            approved_Executive_points=approved_Executive_points,
                            approved_Administration_points=approved_Administration_points,
                            approved_ERS_points=approved_ERS_points,
                            pending=pending,
                            pending_count=pending_count,
                            rejected=rejected,
                            rejected_count=rejected_count,                            
                            monthly_trend=monthly_trend,
                            rating=rating,
                            stars=stars,
                            Increment=Increment,
                            teaching_pct=teaching_pct,
                            research_pct=research_pct,
                            admin_pct=admin_pct,
                            exec_pct=exec_pct,
                            ers_pct=ers_pct,
                            total_earned_points=total_earned_points,
                            percentage_complete=percentage_complete,
                            processed_ids=processed_ids,
                            current_academic_year=academic_year,
                            available_years=get_available_academic_years(email, school))

@app.route('/teaching_points_dashboard')
def teaching_points_dashboard():
    email=session['email']
    category = session.get('category') or session.get('dean_type')
    school=session['school']
    report_year = request.args.get('report_year', get_current_academic_year())
    
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM employees WHERE email = ?", (email,))
    employee = cursor.fetchone()
        
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'

    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? AND academic_Year = ? ORDER BY submit_date DESC', (email, report_year))
        activities = cursor.fetchall()
        activity_count = len(activities)
    except sqlite3.OperationalError:
        # Table might not exist yet
        activities = []
        activity_count = 0
    conn.close()
    
    # Get activity IDs for the selected academic year
    activity_ids = [str(activity[0]) for activity in activities]
        
    conn = sqlite3.connect('Activitystatus.db')
    cursor1 = conn.cursor()
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        if activity_ids:
            # Use placeholders for the IN clause
            placeholders = ','.join(['?'] * len(activity_ids))
            
            # Get approved activities for the selected academic year
            cursor1.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ? AND activity_id IN ({placeholders})', 
                           [email] + activity_ids)
            approved = cursor1.fetchall()
            
            # Get pending activities for the selected academic year
            cursor1.execute(f'SELECT * FROM {table_name_Pending} WHERE email = ? AND activity_id IN ({placeholders})', 
                           [email] + activity_ids)
            pending = cursor1.fetchall()
            
            # Get rejected activities for the selected academic year
            cursor1.execute(f'SELECT * FROM {table_name_Rejected} WHERE email = ? AND activity_id IN ({placeholders})', 
                           [email] + activity_ids)
            rejected = cursor1.fetchall()
        else:
            approved = []
            pending = []
            rejected = []
        
        approved_count = len(approved)
        approved_points = sum(row[6] for row in approved if row[6] is not None)
        approved_Teaching_points = sum(row[6] for row in approved if row[5] == 'Teaching' and row[6] is not None)
        approved_Research_points = sum(row[6] for row in approved if row[5] == 'Research' and row[6] is not None)
        approved_Executive_points = sum(row[6] for row in approved if row[5] == 'Executive Education & Consulting' and row[6] is not None)
        approved_Administration_points = sum(row[6] for row in approved if row[5] == 'Administration' and row[6] is not None)
        approved_ERS_points = sum(row[6] for row in approved if row[5] == 'ERS' and row[6] is not None)
        pending_count = len(pending)
        rejected_count = len(rejected)
    except sqlite3.OperationalError:
        approved = []
        pending = []
        rejected = []
        approved_points = 0
        approved_Teaching_points = 0
        approved_Research_points = 0
        approved_Executive_points = 0
        approved_Administration_points = 0
        approved_ERS_points = 0
        approved_count = 0
        pending_count = 0
        rejected_count = 0
    conn.close()
    
    if 0 <= approved_points <= 6500:
        rating = 'Unsatisfactory'
        stars = 0
        Increment = 'N/A'
    elif 6501 <= approved_points <= 7500:
        rating = 'Effective'
        stars = 3
        Increment = '8%'
    elif 7501 <= approved_points <= 9000:
        rating = 'Highly Effective'
        stars = 4
        Increment = '11%'
    elif 9001 <= approved_points <= 11000:
        rating = 'Exceptional'
        stars = 5
        Increment = '15%'
    else:
        rating = 'Exceptional'
        stars = 5
        Increment = '15%'
        
    monthly_points = defaultdict(int)

    for approval in approved:
        activity_id = approval[2]
        points = approval[6]

        # Find the corresponding activity for date
        for activity in activities:
            if activity[0] == activity_id:
                date_str = activity[17]  # assuming format 'YYYY-MM-DD'
                if date_str and date_str.strip():  # Check if date_str is not empty
                    try:
                        date_obj = datetime.strptime(date_str, "%Y-%m-%d")
                        month_name = date_obj.strftime('%b')  # 'Jan', 'Feb', etc.
                        monthly_points[month_name] += points
                    except ValueError:
                        # Handle invalid date format - log for debugging
                        print(f"Invalid date format for activity {activity_id}: {date_str}")
                        continue
                else:
                    # Handle empty or None date - log for debugging
                    print(f"Empty or None date found for activity {activity_id}")
                    continue
                break

        # Ensure all months are present (even if 0)
    months_ordered = ['Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May']
    monthly_trend = [monthly_points.get(month, 0) for month in months_ordered]
    total_target = 11000
    percentage_complete = (approved_points / total_target) * 100
    
    return render_template('Teaching_Points_Dashboard.html',
                            activities = activities, 
                            activity_count=activity_count,
                            approved=approved,
                            approved_count=approved_count,
                            approved_points=approved_points,
                            approved_Teaching_points=approved_Teaching_points,
                            approved_Research_points=approved_Research_points,
                            approved_Executive_points=approved_Executive_points,
                            approved_Administration_points=approved_Administration_points,
                            approved_ERS_points=approved_ERS_points,
                            pending=pending,
                            pending_count=pending_count,
                            rejected=rejected,
                            rejected_count=rejected_count,
                            monthly_trend=monthly_trend,
                            rating=rating,
                            stars=stars,
                            Increment=Increment,
                            percentage_complete=percentage_complete,
                            current_academic_year=report_year,
                            available_years=get_available_academic_years(email, school))

@app.route('/non_teaching_dashboard')
def non_teaching_dashboard():
    email=session['email']
    category=session['category'] 
    school=session['school']
    
    # Get the academic year from query parameter or use current academic year
    academic_year = request.args.get('academic_year', get_current_academic_year())
    
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM employees WHERE email = ?", (email,))
    employee = cursor.fetchone()
        
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'

    try:
        # Filter activities by academic year if provided, otherwise get all
        if academic_year:
            cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? AND academic_Year = ? ORDER BY submit_date DESC', 
                          (email, academic_year))
        else:
            cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? ORDER BY submit_date DESC', (email,))
            
        activities = cursor.fetchall()
        activity_count = len(activities)
    except sqlite3.OperationalError:
        # Table might not exist yet
        activities = []
        activity_count = 0
    conn.close()
    
    # Get activity IDs for the selected academic year
    activity_ids = [str(activity[0]) for activity in activities]
        
    conn = sqlite3.connect('Activitystatus.db')
    cursor1 = conn.cursor()
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        if activity_ids:
            # Use placeholders for the IN clause
            placeholders = ','.join(['?'] * len(activity_ids))
            
            # Get approved activities for the selected academic year
            cursor1.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ? AND activity_id IN ({placeholders})', 
                           [email] + activity_ids)
            approved = cursor1.fetchall()
            
            # Get pending activities for the selected academic year
            cursor1.execute(f'SELECT * FROM {table_name_Pending} WHERE email = ? AND activity_id IN ({placeholders})', 
                           [email] + activity_ids)
            pending = cursor1.fetchall()
            
            # Get rejected activities for the selected academic year
            cursor1.execute(f'SELECT * FROM {table_name_Rejected} WHERE email = ? AND activity_id IN ({placeholders})', 
                           [email] + activity_ids)
            rejected = cursor1.fetchall()
        else:
            approved = []
            pending = []
            rejected = []
        
        approved_count = len(approved)
        approved_points = sum(row[6] for row in approved if row[6] is not None)        
        approved_projects_points = sum(row[6] for row in approved if row[5] == 'Projects' and row[6] is not None)
        approved_patents_points = sum(row[6] for row in approved if row[5] == 'Patents' and row[6] is not None)
        approved_admin_points = sum(row[6] for row in approved if row[5] == 'Administration (AI Research Centre)' and row[6] is not None)
        pending_count = len(pending)
        rejected_count = len(rejected)
    except sqlite3.OperationalError:
        approved = []
        pending = []
        rejected = []
        approved_points = 0
        approved_projects_points = 0
        approved_patents_points = 0
        approved_admin_points = 0
        approved_count = 0
        pending_count = 0
        rejected_count = 0
    conn.close()
    
    if approved_points <= 6000:
        rating = 'Unsatisfactory'
        stars = 0
        Increment = 'N/A'
    elif approved_points <= 7500:
        rating = 'Effective'
        stars = 3
        Increment = '8% '
    elif approved_points <= 8500:
        rating = 'Highly Effective'
        stars = 4
        Increment = '11%'
    else:
        rating = 'Exceptional'
        stars = 5
        Increment = '15%'
    
    monthly_points = defaultdict(int)

    for approval in approved:
        activity_id = approval[2]
        points = approval[6]

        # Find the corresponding activity for date
        for activity in activities:
            if activity[0] == activity_id:
                date_str = activity[17]  # assuming format 'YYYY-MM-DD'
                if date_str and date_str.strip():  # Check if date_str is not empty
                    try:
                        date_obj = datetime.strptime(date_str, "%Y-%m-%d")
                        month_name = date_obj.strftime('%b')  # 'Jan', 'Feb', etc.
                        monthly_points[month_name] += points
                    except ValueError:
                        # Handle invalid date format - log for debugging
                        print(f"Invalid date format for activity {activity_id}: {date_str}")
                        continue
                else:
                    # Handle empty or None date - log for debugging
                    print(f"Empty or None date found for activity {activity_id}")
                    continue
                break

    # Ensure all months are present (even if 0)
    months_ordered = ['Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May']
    monthly_trend = [monthly_points.get(month, 0) for month in months_ordered]
    
    total_possible_points = 9000
    projects_pct = round(approved_projects_points / total_possible_points * 100 )
    patents_pct = round(approved_patents_points / total_possible_points * 100)
    admin_pct = round(approved_admin_points / total_possible_points * 100)
    total_earned_points = (
    approved_projects_points +
    approved_patents_points +
    approved_admin_points)
    total_target = 9000
    
    progress_percentage = (approved_points / total_target) * 100
    processed_ids = set([a[2] for a in approved] + [p[2] for p in pending] + [r[2] for r in rejected])
    pending_submissions = [a for a in activities if a[0] not in processed_ids]
    pending_submissions_count = len(pending_submissions)
    
    return render_template('Non_Teaching_Dashboard.html', 
                            activities = activities, 
                            activity_count=activity_count,
                            approved=approved,
                            approved_count=approved_count,
                            approved_points=approved_points,
                            approved_projects_points=approved_projects_points,
                            approved_patents_points=approved_patents_points,
                            approved_admin_points=approved_admin_points,
                            pending=pending,
                            pending_count=pending_count,
                            rejected=rejected,
                            rejected_count=rejected_count,
                            monthly_trend=monthly_trend,
                            rating=rating,
                            stars=stars,
                            Increment=Increment,
                            progress_percentage=progress_percentage,
                            total_earned_points=total_earned_points,
                            projects_pct=projects_pct,
                            patents_pct=patents_pct,
                            admin_pct=admin_pct,
                            processed_ids=processed_ids,
                            pending_submissions=pending_submissions,
                            pending_submissions_count=pending_submissions_count,
                            current_academic_year=academic_year,
                            available_years=get_available_academic_years(email, school))

@app.route('/non_teaching_points_dashboard')
def non_teaching_points_dashboard():
    email=session['email']
    category=session['category'] 
    school=session['school']
    report_year = request.args.get('report_year', get_current_academic_year())
    
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute("SELECT * FROM employees WHERE email = ?", (email,))
    employee = cursor.fetchone()
        
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'

    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? AND academic_Year = ? ORDER BY submit_date DESC', (email, report_year))
        activities = cursor.fetchall()
        activity_count = len(activities)
    except sqlite3.OperationalError:
        # Table might not exist yet
        activities = []
        activity_count = 0
    conn.close()
    
    # Get activity IDs for the selected academic year
    activity_ids = [str(activity[0]) for activity in activities]
        
    conn = sqlite3.connect('Activitystatus.db')
    cursor1 = conn.cursor()
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        if activity_ids:
            # Use placeholders for the IN clause
            placeholders = ','.join(['?'] * len(activity_ids))
            
            # Get approved activities for the selected academic year
            cursor1.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ? AND activity_id IN ({placeholders})', 
                           [email] + activity_ids)
            approved = cursor1.fetchall()
            
            # Get pending activities for the selected academic year
            cursor1.execute(f'SELECT * FROM {table_name_Pending} WHERE email = ? AND activity_id IN ({placeholders})', 
                           [email] + activity_ids)
            pending = cursor1.fetchall()
            
            # Get rejected activities for the selected academic year
            cursor1.execute(f'SELECT * FROM {table_name_Rejected} WHERE email = ? AND activity_id IN ({placeholders})', 
                           [email] + activity_ids)
            rejected = cursor1.fetchall()
        else:
            approved = []
            pending = []
            rejected = []
        
        approved_count = len(approved)
        approved_points = sum(row[6] for row in approved if row[6] is not None)        
        approved_projects_points = sum(row[6] for row in approved if row[5] == 'Projects' and row[6] is not None)
        approved_patents_points = sum(row[6] for row in approved if row[5] == 'Patents' and row[6] is not None)
        approved_admin_points = sum(row[6] for row in approved if row[5] == 'Administration (AI Research Centre)' and row[6] is not None)
        pending_count = len(pending)
        rejected_count = len(rejected)
    except sqlite3.OperationalError:
        approved = []
        pending = []
        rejected = []
        approved_points = 0
        approved_projects_points = 0
        approved_patents_points = 0
        approved_admin_points = 0
        approved_count = 0
        pending_count = 0
        rejected_count = 0
    conn.close()
    
    if approved_points <= 6000:
        rating = 'Unsatisfactory'
        stars = 0
        Increment = 'N/A'
    elif approved_points <= 7500:
        rating = 'Effective'
        stars = 3
        Increment = '8% '
    elif approved_points <= 8500:
        rating = 'Highly Effective'
        stars = 4
        Increment = '11%'
    else:
        rating = 'Exceptional'
        stars = 5
        Increment = '15%'
        
    monthly_points = defaultdict(int)

    for approval in approved:
        activity_id = approval[2]
        points = approval[6]

        # Find the corresponding activity for date
        for activity in activities:
            if activity[0] == activity_id:
                date_str = activity[17]  # assuming format 'YYYY-MM-DD'
                if date_str and date_str.strip():  # Check if date_str is not empty
                    try:
                        date_obj = datetime.strptime(date_str, "%Y-%m-%d")
                        month_name = date_obj.strftime('%b')  # 'Jan', 'Feb', etc.
                        monthly_points[month_name] += points
                    except ValueError:
                        # Handle invalid date format - log for debugging
                        print(f"Invalid date format for activity {activity_id}: {date_str}")
                        continue
                else:
                    # Handle empty or None date - log for debugging
                    print(f"Empty or None date found for activity {activity_id}")
                    continue
                break

    # Ensure all months are present (even if 0)
    months_ordered = ['Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec', 'Jan', 'Feb', 'Mar', 'Apr', 'May']
    monthly_trend = [monthly_points.get(month, 0) for month in months_ordered]
    progress_percentage = min((approved_points / 9000) * 100, 100)  
    
    return render_template('Non_Teaching_Points_Dashboard.html',
                            activities = activities, 
                            activity_count=activity_count,
                            approved=approved,
                            approved_count=approved_count,
                            approved_points=approved_points,
                            approved_projects_points=approved_projects_points,
                            approved_patents_points=approved_patents_points,
                            approved_admin_points=approved_admin_points,
                            pending=pending,
                            pending_count=pending_count,
                            rejected=rejected,
                            rejected_count=rejected_count,
                            monthly_trend=monthly_trend,
                            rating=rating,
                            stars=stars,
                            Increment=Increment,
                            progress_percentage=progress_percentage,
                            current_academic_year=report_year,
                            available_years=get_available_academic_years(email, school))

@app.route('/review_pending_changes')
def review_pending_changes():
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
        
    email = session['email']
    school = session['school']
    
    # Get all activities
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? ORDER BY submit_date DESC', (email,))
        activities = cursor.fetchall()
    except sqlite3.OperationalError:
        activities = []
    
    conn.close()
    
    # Get only pending activities
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    
    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT * FROM {table_name_Pending} WHERE email = ?', (email,))
        pending = cursor.fetchall()
    except sqlite3.OperationalError:
        pending = []
    
    conn.close()
    
    # Create a list of pending activities with details
    pending_activities = []
    for pending_item in pending:
        activity_id = pending_item[2]  # Get the activity ID from the pending item
        
        # Find the corresponding activity details
        activity_details = None
        for activity in activities:
            if activity[0] == activity_id:
                activity_details = activity
                break
        
        if activity_details:
            # Combine pending and activity details
            pending_activities.append({
                'id': activity_id,
                'title': activity_details[10],
                'category': activity_details[5],
                'date': activity_details[17],
                'points': pending_item[6],
                'status': pending_item[7],
                'comments': pending_item[8],
                'report_date': pending_item[9]
            })
    
    return render_template('review_pending_changes.html', 
                          pending_activities=pending_activities,
                          category=session.get('category') or session.get('dean_type'))

@app.route('/all_submissions')
def all_submissions():
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
        
    email = session['email']
    school = session['school']
    
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? ORDER BY submit_date DESC', (email,))
        activities = cursor.fetchall()
    except sqlite3.OperationalError:
        activities = []
    
    conn.close()
    
    # Get approval status information
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ?', (email,))
        approved = cursor.fetchall()
        
        cursor.execute(f'SELECT * FROM {table_name_Pending} WHERE email = ?', (email,))
        pending = cursor.fetchall()
        
        cursor.execute(f'SELECT * FROM {table_name_Rejected} WHERE email = ?', (email,))
        rejected = cursor.fetchall()
    except sqlite3.OperationalError:
        approved = []
        pending = []
        rejected = []
    
    conn.close()
    
    return render_template('all_submissions.html', 
                          activities=activities,
                          approved=approved,
                          pending=pending,
                          rejected=rejected,
                          category = session.get('category') or session.get('dean_type'))

@app.route('/all_submissions_admin/<string:email>/<string:school>/<string:category>')
def all_submissions_admin(email,school,category):
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
        
    email = email
    school = school
    category = category

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? ORDER BY submit_date DESC', (email,))
        activities = cursor.fetchall()
    except sqlite3.OperationalError:
        activities = []
    
    conn.close()
    
    # Get approval status information
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ?', (email,))
        approved = cursor.fetchall()
        
        cursor.execute(f'SELECT * FROM {table_name_Pending} WHERE email = ?', (email,))
        pending = cursor.fetchall()
        
        cursor.execute(f'SELECT * FROM {table_name_Rejected} WHERE email = ?', (email,))
        rejected = cursor.fetchall()
    except sqlite3.OperationalError:
        approved = []
        pending = []
        rejected = []
    
    conn.close()
    
    return render_template('all_submissions_admin.html', 
                          activities=activities,
                          approved=approved,
                          pending=pending,
                          rejected=rejected,
                          category = category)

@app.route('/activity_detail_admin/<int:activity_id>/<string:email>/<string:school>/<string:category>')
def view_activity_detail_admin(activity_id, email,school,category):
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
        
    email = email
    school = school
    category = category
    from_page = request.args.get('from_page', 'dashboard')
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE id = ?', (activity_id,))
        activity = cursor.fetchone()
        
        if not activity:
            flash('Activity not found', 'error')
            return redirect('/all_submissions')
            
        # Process file paths
        file_path_str = activity[13] if activity and len(activity) > 13 else ''
        file_paths = []
        
        if file_path_str:
            for path in file_path_str.split(','):
                if path.strip():
                    # Keep the full path including the user directory
                    sanitized_email = sanitize_email(email)
                    file_paths.append(os.path.join(sanitized_email, os.path.basename(path.strip())))
    except sqlite3.OperationalError:
        flash('Activity not found', 'error')
        return redirect('/all_submissions')
    
    conn.close()
    
    # Get approval status
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    status = "Submitted"
    comments = ""
    
    try:
        cursor.execute(f'SELECT * FROM {table_name_Approved} WHERE activity_id = ?', (activity_id,))
        approved = cursor.fetchone()
        if approved:
            status = "Approved"
            comments = approved[8]  # Assuming comments is at index 8
        
        cursor.execute(f'SELECT * FROM {table_name_Pending} WHERE activity_id = ?', (activity_id,))
        pending = cursor.fetchone()
        if pending:
            status = "Pending"
            comments = pending[8]
        
        cursor.execute(f'SELECT * FROM {table_name_Rejected} WHERE activity_id = ?', (activity_id,))
        rejected = cursor.fetchone()
        if rejected:
            status = "Rejected"
            comments = rejected[8]
    except sqlite3.OperationalError:
        pass
    
    conn.close()
    
    return render_template('activity_detail_admin.html', 
                          activity=activity,
                          file_paths=file_paths,
                          status=status,
                          comments=comments,
                          category = category,
                          from_page=from_page)

@app.route('/activity_detail/<int:activity_id>')
def view_activity_detail(activity_id):
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
        
    email = session['email']
    school = session['school']
    
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE id = ?', (activity_id,))
        activity = cursor.fetchone()
        
        if not activity:
            flash('Activity not found', 'error')
            return redirect('/all_submissions')
            
        # Process file paths
        file_path_str = activity[13] if activity and len(activity) > 13 else ''
        file_paths = []
        
        if file_path_str:
            for path in file_path_str.split(','):
                if path.strip():
                    # Keep the full path including the user directory
                    sanitized_email = sanitize_email(email)
                    file_paths.append(os.path.join(sanitized_email, os.path.basename(path.strip())))
    except sqlite3.OperationalError:
        flash('Activity not found', 'error')
        return redirect('/all_submissions')
    
    conn.close()
    
    # Get approval status
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    status = "Submitted"
    comments = ""
    
    try:
        cursor.execute(f'SELECT * FROM {table_name_Approved} WHERE activity_id = ?', (activity_id,))
        approved = cursor.fetchone()
        if approved:
            status = "Approved"
            comments = approved[8]  # Assuming comments is at index 8
        
        cursor.execute(f'SELECT * FROM {table_name_Pending} WHERE activity_id = ?', (activity_id,))
        pending = cursor.fetchone()
        if pending:
            status = "Pending"
            comments = pending[8]
        
        cursor.execute(f'SELECT * FROM {table_name_Rejected} WHERE activity_id = ?', (activity_id,))
        rejected = cursor.fetchone()
        if rejected:
            status = "Rejected"
            comments = rejected[8]
    except sqlite3.OperationalError:
        pass
    
    conn.close()
    
    return render_template('activity_detail.html', 
                          activity=activity,
                          file_paths=file_paths,
                          status=status,
                          comments=comments,
                          category = session.get('category') or session.get('dean_type'))

@app.route('/update_activity_form', methods=['POST'])
def update_activity_form():
    activity_id = request.form.get('activity_id')
    email = request.form['email']
    schoolname = request.form['schoolname']
    categoryType = request.form['CategoryType']
    academic_Year = request.form['academic_year']
    category = request.form['category']
    subcategory = request.form.get('subcategory')
    
    try:
        personCount = int(request.form.get('personCount'))
    except (TypeError, ValueError):
        personCount = None
    
    admin_research_type = request.form.get('admin_research_type')
    deep_option = request.form.get('criticality_detail')
    activity_date = request.form['activity_date']
    title = request.form['title']
    description = request.form['description']
    current_stage = request.form['current_stage']
    status = request.form['status']
    author_position = request.form.get('author_position')
    submit_date = request.form.get('submit_date')
    others_project_stage = request.form.get('others_project_stage')
    others_point = request.form.get('others_point')
    
    if not submit_date or submit_date == "None":
        submit_date = datetime.now().strftime('%Y-%m-%d')

    # Handle journal_ISSN_id with proper validation - only for Research Journal Articles
    journal_ISSN_id = request.form.get('journal_ISSN_id')
    if journal_ISSN_id:
        # Ensure it's treated as string and strip any whitespace
        journal_ISSN_id = str(journal_ISSN_id).strip().upper()
        if not re.match(r'^[0-9\-X]+$', journal_ISSN_id):
            flash('Journal ISSN ID can only contain numbers, hyphens, and the letter X', 'error')
            return redirect('/all_submissions')
    
    # Only validate journal_ISSN_id for Research Journal Articles
    if (category == 'Research' and 
        subcategory and 
        'Journal Articles' in subcategory and 
        categoryType == 'teaching'):
        # For teaching employees doing research journal articles, journal ID is required
        if not journal_ISSN_id:
            flash('Journal ISSN ID is required for Journal Articles.', 'error')
            return redirect('/all_submissions')
    
    author_name = request.form.get('author_name')
    Goal_name = request.form.get('Goal_name')
    Paper_name = request.form.get('Paper_name')
    subject_code = request.form.get('subject_code')
    subject_name = request.form.get('subject_name')

    author_multiplier = {
        'One Author only': 1.0,
        'First Author': 1.5,
        'Second Author': 1.0,
        'Rest any other positions': 0.75
    }

    author_multiplier_Teaching = {
        'One Author only': 1.0,
        'First Author': 0.75,
        'Second Author': 0.5,
        'Rest any other positions (up to 6 positions) ': 0.3
    }

    # Define points for each category and subcategory
    points_dict = {
        'Projects': {
            'Design stage': 100,
            'Development phase': 200,
            'Project – Beta testing': 600,
            'Handed over to Manager/ Client or Deployed': 900,
            'Project Technical Documentation': 250
        },
        'Patents': {
            'Patent Drafting and filing': 200,
            'Patent Published': 550,
            'Patent Granted': 800
        },
        'Administration (AI Research Centre)': {
            'Internships monitoring – per candidate': 150,
            'Faculty Development Programs support': 250,
            'Research Grant / funded project support in drafting': 400,
            'Guiding students in projects development – per student project': 100,
            'Interviews for Engineers recruitment – per candidate': 100,
            'Certificate courses – Revenue generation above 20,000': 350,
            'Research / Publication – Mentioned Below': {
                'Research admin load to mentor students': 150,
                'Whitepaper (only 2 in academic year)': 500,
                'Journal Articles (refer criticality calculation for point distribution)': {
                    'SCOPUS Q4, UGC CARE (School of Business, Technology, Sciences, Liberal Arts and Humanities)': 300,
                    'UGC CARE (School of Design, Law, Architecture and Planning)': 650,
                    'SCOPUS Q4 (School of Design, Law, Architecture and Planning)': 650,
                    'ABDC C, IF 0 – 1 (SCI/SSCI/SCI-E)': 900,
                    'ABDC B, IF 1.01-4 (SCI/SSCI/SCI-E), SCOPUS Q3, Q2': 1200,
                    'ABDC A, IF 4.01(SCI/SSCI/SCI-E) and above, SCOPUS Q1': 1700,
                    'FT 50, ADBC A* , TRANSACTIONS, Journal with H-index above 800 (SJR)': 2500
                },
                'CASE Writings (refer criticality calculation for point distribution)': {
                    'CASE (HBR/ IVEY/ DARDEN/ ECCH- European Case Clearing House/Emerald)': 1200,
                    'Other Case Centres': 600
                },
                'Conference Proceeding': {
                    'Conference Proceeding (UGC Care)': 250,
                    'Conference Proceeding (SCOPUS)': 400,
                    'Conference listed by the School': 800
                }
            }
        }
    }

    # Get the points based on the selected category and subcategory
    points = 0
    base_points = 0
    if category:
        if category in points_dict:
            category_data = points_dict[category]
            if subcategory == "Others":
                base_points = others_point
                deep_option = others_project_stage
            else:
                if isinstance(category_data, dict) and subcategory in category_data:
                    subcat_data = category_data[subcategory]
                    if isinstance(subcat_data, dict):
                        # For 'Research / Publication'
                        if admin_research_type in subcat_data:
                            admin_data = subcat_data[admin_research_type]
                            if isinstance(admin_data, dict):
                                if deep_option in admin_data:
                                    base_points = admin_data[deep_option]
                            else:
                                base_points = admin_data
                    else:
                        base_points = subcat_data

    zero_point_reason = ""
    if category == 'Teaching' and current_stage != 'Completed':
        points = 0
        zero_point_reason = f"Current Stage is '{current_stage}', points only awarded when 'Completed'."
    elif category == 'Teaching' and subcategory == '60/75 Hours per subject/lab/studio module' and current_stage == 'Completed':
        # Check if user has already submitted this type in the academic year and its status
        conn_check = sqlite3.connect('database.db')
        cursor_check = conn_check.cursor()
        table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        
        try:
            # First, get all activities with same subject code and completed status
            cursor_check.execute(f'''
                SELECT id FROM {table_name_check} 
                WHERE category = ? AND subcategory = ? AND current_stage = ? AND academic_Year = ? 
                AND subject_code = ?
            ''', ('Teaching', '60/75 Hours per subject/lab/studio module', 'Completed', academic_Year, subject_code))
            
            existing_activities = cursor_check.fetchall()
            
            if existing_activities:
                # Check the status of these activities in the status database
                conn_status_check = sqlite3.connect('Activitystatus.db')
                cursor_status_check = conn_status_check.cursor()
                
                table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                
                has_approved_or_pending = False
                
                for activity in existing_activities:
                    activity_id = activity[0]
                    
                    # Check if this activity is approved
                    try:
                        cursor_status_check.execute(f'SELECT id FROM {table_name_Approved} WHERE activity_id = ?', (activity_id,))
                        if cursor_status_check.fetchone():
                            has_approved_or_pending = True
                            break
                    except sqlite3.OperationalError:
                        pass  # Table doesn't exist
                    
                    # Check if this activity is pending
                    try:
                        cursor_status_check.execute(f'SELECT id FROM {table_name_Pending} WHERE activity_id = ?', (activity_id,))
                        if cursor_status_check.fetchone():
                            has_approved_or_pending = True
                            break
                    except sqlite3.OperationalError:
                        pass  # Table doesn't exist
                
                conn_status_check.close()
                
                if has_approved_or_pending:
                    points = 0
                    zero_point_reason = f"You have already submitted '{subject_code} for {subject_name}' with 'Completed' status in this academic year and it is either approved or pending review. You can only resubmit if the previous submission was rejected."
                    flash(f'You have already submitted "{subject_code} for {subject_name}" with completed status in this academic year and it is either approved or pending review. You can only resubmit if the previous submission was rejected.', 'error')
                    conn_check.close()
                    return redirect('/all_submissions')  # or appropriate redirect
                else:
                    # All existing activities are rejected, allow normal point calculation
                    if author_position:
                        multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                        points = int(float(base_points) * multiplier)
                    else:
                        points = base_points
            else:
                # No existing activities with this subject code, allow normal point calculation
                if author_position:
                    multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                    points = int(float(base_points) * multiplier)
                else:
                    points = base_points
                    
        except Exception as e:
            print(f"Error checking teaching module status: {e}")
            # In case of error, allow submission but log the issue
            if author_position:
                multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                points = int(float(base_points) * multiplier)
            else:
                points = base_points
        finally:
            conn_check.close()
    elif category == 'Media':
        conn_check = sqlite3.connect('database.db')
        cursor_check = conn_check.cursor()
        table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        try:
            cursor_check.execute(f'''
                SELECT COUNT(*) FROM {table_name_check} WHERE category = ? AND academic_Year = ?
            ''', ('Media', academic_Year))
                       
            result = cursor_check.fetchone()
            media_count = result[0] if result else 0
            if media_count >= 5:
                points = 0
                zero_point_reason = "Exceeded limit of 5 Media activities in academic year"
            else:
                points = 50  
        except Exception as e:
            print(f"Error checking media count: {e}")
            points = 50 
        finally:
            conn_check.close()
    elif category == 'Policy':
        try:
            # Get the points from user input
            if others_point:
                points = int(float(others_point))
                base_points = points
            else:
                points = 0
                base_points = 0
        except Exception as e:
            print(f"Error parsing Policy points: {e}")
            points = 0
            base_points = 0
        zero_point_reason = ""
    elif (subcategory == 'Research / Publication – Mentioned Below' and
        admin_research_type == 'Whitepaper (only 2 in academic year)'):
        conn_check = sqlite3.connect('database.db')
        cursor_check = conn_check.cursor()
        table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        try:
            cursor_check.execute(f'''
                SELECT COUNT(*) FROM {table_name_check} WHERE subcategory = ? AND admin_research_type = ? AND academic_Year = ?
            ''', ('Research / Publication – Mentioned Below', 'Whitepaper (only 2 in academic year)', academic_Year))
                       
            result = cursor_check.fetchone()
            whitepaper_count = result[0] if result else 0
            if whitepaper_count >= 2:
                points = 0
                zero_point_reason = "Exceeded limit of 2 whitepapers in academic year"
            else:
                if (category == 'Administration (AI Research Centre)' and
                    subcategory == 'Research / Publication – Mentioned Below' and
                    current_stage in ['Accepted / Impress', 'Submitted / In Review']):
                    points = 0
                    zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
                else:
                    if personCount is not None and personCount > 0:
                        points = int(base_points / personCount)
                    elif author_position:
                        multiplier = author_multiplier.get(author_position, 1.0)
                        points = int(float(base_points) * multiplier)
                    else:
                        points = base_points
        except Exception as e:
            print(f"Error checking whitepaper count: {e}")
        finally:
            conn_check.close()
    elif (subcategory == 'Research / Publication – Mentioned Below' and admin_research_type == 'Conference Proceeding'):
        conn_check = sqlite3.connect('database.db')
        cursor_check = conn_check.cursor()
        table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        try:
            cursor_check.execute(f'''
                SELECT COUNT(*) FROM {table_name_check}
                WHERE subcategory = ? AND admin_research_type = ? AND academic_Year = ?
            ''', ('Research / Publication – Mentioned Below', 'Conference Proceeding', academic_Year))
                       
            result = cursor_check.fetchone()
            conference_count = result[0] if result else 0
            if conference_count >= 2:
                points = 0  
                zero_point_reason = "Exceeded limit of 2 Conference Proceedings in academic year"
            else:
                if (category == 'Administration (AI Research Centre)' and
                    subcategory == 'Research / Publication – Mentioned Below' and
                    current_stage in ['Accepted / Impress', 'Submitted / In Review']):
                    points = 0
                    zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
                else:
                    if personCount is not None and personCount > 0:
                        points = int(base_points / personCount)
                    elif author_position:
                        multiplier = author_multiplier.get(author_position, 1.0)
                        points = int(float(base_points) * multiplier)
                    else:
                        points = base_points
        except Exception as e:
            print(f"Error checking conference proceeding count: {e}")
        finally:
            conn_check.close()
    elif (category == 'Administration (AI Research Centre)' and
        subcategory == 'Research / Publication – Mentioned Below' and
        current_stage in ['Accepted / Impress', 'Submitted / In Review']):
        points = 0
        zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
    else:
        if personCount is not None and personCount > 0:
            points = int(base_points / personCount)
        elif author_position:
            multiplier = author_multiplier.get(author_position, 1.0)
            points = int(float(base_points) * multiplier)
        else:
            points = base_points

    original_points = base_points
    print(f"Base points: {base_points}, Final points after multipliers and checks: {points}")
    if(categoryType == "teaching" or categoryType == "Vice Dean"):
        print("Inside teaching", categoryType)
        points_dict_teaching = {
            'Teaching': {
                '60/75 Hours per subject/lab/studio module': {
                    'Total average feedback of 4.5/5' : 400,
                    '60 Hours per subject with total average feedback between 4.0 and 4.5 out of 5' : 250
                },
                'Applicable to content and lecture time with partner universities (minimum 4 hours, in person)': 600,
                'Applicable to e-content and lecture time with partner universities (minimum 3 hours, online)': 375,
                'E-learning content: Development of e-learning courses on Woxsen Metaverse platform or video for e-Woxsen portal':500,
                'E-learning content: Development of e-learning courses available on in-house or external platforms such as Udemy, Coursera, Swayam, among others (please refer to NAAC for the same) Per course: minimum of 10 hours Holistic development of the course' : 300,
                'E-learning Coordinator - e-learning management, coordination with the platform ensuring the development of content and delivery of material as per the agreed timetable by the concerned faculty': 800
            },
            'Research': {
                'Research admin load to mentor students for their graduation criteria of research (subject to successful publication as per the criteria)': 150,
                'Whitepaper (only 1 in academic year)': 500,
                'Journal Articles (refer criticality calculation for point distribution)': {
                    'SCOPUS Q4, UGC CARE (School of Business, Technology, Sciences, Liberal Arts and Humanities)': 300,
                    'UGC CARE (School of Design, Law, Architecture and Planning)': 500,
                    'SCOPUS Q4 (School of Design, Law, Architecture and Planning)': 650,
                    'ABDC C, IF 0 – 1 (SCI/SSCI/SCI-E)': 900,
                    'ABDC B, IF 1.01-4 (SCI/SSCI/SCI-E), SCOPUS Q3, Q2': 1200,
                    'ABDC A, IF 4.01(SCI/SSCI/SCI-E) and above, SCOPUS Q1': 1700,
                    'FT 50, ADBC A* , TRANSACTIONS, Journal with H-index above 800 (SJR)': 2500
                },
                'CASE Writings (refer criticality calculation for point distribution)': {
                    'CASE (HBR/ IVEY/ DARDEN/ Emerald/ Kellog/Any other with rigorous peer review)': 1700,
                    'Case Centre': 300
                },
                'Conference Proceeding – Faculty Publication': {
                    'Conference Proceeding (UGC Care)': 250,
                    'Conference Proceeding (SCOPUS)': 400,
                    'Conference Proceeding (AOM/AMA/AMS/EMA/MSI or any such top global prestigious agencies)': 1200
                },
                'BOOKS (refer criticality calculation for point distribution)': {
                    'Book EDITED': 600,
                    'BOOK AUTHORED': 1000,
                    'Book Chapter SCOPUS (Maximum 5 book chapters per Faculty)': 300
                },
                'INTELLECTUAL PROPERTY RIGHTS': {
                    'Design Registration': 350,
                    'Copyrights/ Trademarks': 250,
                    'Patent Published (financial support will be given on case to case basis, prior approval)': 550,
                    'Patent Granted': 1250
                },
                'RESEARCH CONSULTANCY': {
                    'With Funds': 250,
                    'Without Funds (Use Cases)':800
                },
                'GOVT FUNDING': {
                    'Project Sanctioned (Applicable Only For Project Sanctioned Year)':100,
                    'Project (Ongoing)':500
                },
                'PHD Scholar Supervision': {
                    'Scholar yet to appear Coursework': 150,
                    'Scholar cleared Coursework':200,
                    'Scholar cleared Research Proposal Presentation':350,
                    'Scholar Cleared Synopsis Presentation': 500,
                    'Scholar Submitted Thesis': 1000
                },
                'FDP Programs': {
                    'Program with a total revenue generation of minimum Rs. 10,000/- and above':150
                }
            },
            'Executive Education & Consulting': {
                'Organize and drive Executive Education programmes for a minimum revenue of INR 10,00,000/- net (per program)':2200,
                'Industry conference and networking participation':80,
                                'Joint Projects and Research Programs:Collaborate with corporate partners and academic institutions to develop and implement joint projects, initiatives, and research programs':150,
                'MDP / EDP / Corporate Training / Consultancy Projects - Identify business opportunities from the schools domain and create training programs for the industry. Approach industries and professionals to pitch and close deals for such training programs':600,
                'School Endowment: Identify organizations or people, pitch and close deals for school endowment fund (Up to Rs.2 Cr)': 4000 ,
                'School Endowment: Identify organizations or people, pitch and close deals for school endowment fund (Rs.2 Cr – Rs.5 Cr)': 6000 ,
                'School Endowment: Identify organizations or people, pitch and close deals for school endowment fund (Rs. 5 Cr & Above)': 8000,
                'Program management + Curriculum development - Executive Education': 100
            },
            'Administration': {
                '2 workshops (4 hours each) OR 8 hours for events that can be lecture series, brainstorming sessions, agglomeration of such type of events resulting for 8 hours of duration':120,
                'Conference in capacity of convener (Non Scopus Proceeding)':180,
                'Conference in capacity of co-convener (Non Scopus Proceeding)':120,
                'Conference in capacity of team member (with documented contributions) (Non Scopus Proceeding)':40,
                'Conference in capacity of convener (Scopus Proceeding)':300,
                'Conference in capacity of co-convener (Scopus Proceeding)':250,
                'Conference in capacity of team member (with documented contributions) (Scopus Proceeding)':80,
                'Assisting faculties for MOU collaborations, accreditations, and any other related administrative tasks, without being the member in- charge of the task':50,
                'Per MOU signed as leading member and activation of the same with at least 2 tangible activities':150,
                'Ensuring the MOU has been operationalized and produced at least 2 tangible outcomes which may be reflected in other components of the KRA':60,
                'Student club patron (ensuring a minimum of 8 activities per academic year)':200,
                'NAAC Coordinator (School)':600,
                'IQA Co-ordinator':350,
                'IQA Auditor':100,
                'AACSB/EFMD/AMBA/ABET/Other International accreditations (each,subject to successful progress) team member subject to certified contribution by the Accreditation leader':750,
                'IIC/ARIIA/NIRF/ǪS (each, subject to successful progress) team member':750,
                'Support in student competitions (International- top 3)':350,
                'Support in student competitions (International - winner)':550,
                'Organising or Supporting in student competitions (National-top 3)':280,
                'Admission interviews (per-interview)':20,
                'External sessions organised by the admissions team':50,
                'Faculty intrapreneurship (per company registration and revenue generation of minimum INR 3,00,000/-)':300,
                'Government engagement through events/initiatives not covered in other headers':300,
                'COE co-chair (subject to meeting at least 60% of the required COE KRAs)':2000,
                'Chair Professorship – holder (subject to meeting at least 40% of the required Chair KRAs)':2000,
                'Program Directors: curriculum development, appointment of visiting faculty, measuring outcomes of full time/visiting/adjunct faculty, development of delivery techniques, corporate alignment within the curriculum, measuring program and course outcomes and student progression':1800,
                'Area Chairs':1200,
                'Examinations Coordinator':300,
                'Examinations assistance (per school)':150,
                'Faculty Lab in charge':400,
                'Faculty in charge of Entrepreneurial activities and Trade Tower liaison':250
            },
            'ERS': {
                'Cohort of 2 major ERS activities linked to SDGs': 1800,
                'Cohort of 1 minor ERS activities linked to SDGs':600,
                'ERS Committee member':100
            },
        }
        
        if category:
            if category in points_dict_teaching:
                category_data = points_dict_teaching[category]
                if subcategory == "Others":
                    base_points = others_point
                    deep_option = others_project_stage
                else:
                    if isinstance(category_data, dict) and subcategory in category_data:
                        subcat_data = category_data[subcategory]
                        if isinstance(subcat_data, dict):
                            # For 'Research / Publication'
                            if admin_research_type in subcat_data:
                                admin_data = subcat_data[admin_research_type]
                                if isinstance(admin_data, dict):
                                    if deep_option in admin_data:
                                        base_points = admin_data[deep_option]
                                else:
                                    base_points = admin_data
                        else:
                            base_points = subcat_data
        if category == 'Teaching' and current_stage != 'Completed':
            points = 0
            zero_point_reason = f"Current Stage is '{current_stage}', points only awarded when 'Completed'."
        elif category == 'Teaching' and subcategory == '60/75 Hours per subject/lab/studio module' and current_stage == 'Completed':
            # Check if user has already submitted this type in the academic year and its status
            conn_check = sqlite3.connect('database.db')
            cursor_check = conn_check.cursor()
            table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
            
            try:
                # First, get all activities with same subject code and completed status
                cursor_check.execute(f'''
                    SELECT id FROM {table_name_check} 
                    WHERE category = ? AND subcategory = ? AND current_stage = ? AND academic_Year = ? 
                    AND subject_code = ?
                ''', ('Teaching', '60/75 Hours per subject/lab/studio module', 'Completed', academic_Year, subject_code))
                
                existing_activities = cursor_check.fetchall()
                
                if existing_activities:
                    # Check the status of these activities in the status database
                    conn_status_check = sqlite3.connect('Activitystatus.db')
                    cursor_status_check = conn_status_check.cursor()
                    
                    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
                    
                    has_approved_or_pending = False
                    
                    for activity in existing_activities:
                        activity_id = activity[0]
                        
                        # Check if this activity is approved
                        try:
                            cursor_status_check.execute(f'SELECT id FROM {table_name_Approved} WHERE activity_id = ?', (activity_id,))
                            if cursor_status_check.fetchone():
                                has_approved_or_pending = True
                                break
                        except sqlite3.OperationalError:
                            pass  # Table doesn't exist
                        
                        # Check if this activity is pending
                        try:
                            cursor_status_check.execute(f'SELECT id FROM {table_name_Pending} WHERE activity_id = ?', (activity_id,))
                            if cursor_status_check.fetchone():
                                has_approved_or_pending = True
                                break
                        except sqlite3.OperationalError:
                            pass  # Table doesn't exist
                    
                    conn_status_check.close()
                    
                    if has_approved_or_pending:
                        points = 0
                        zero_point_reason = f"You have already submitted '{subject_code} for {subject_name}' with 'Completed' status in this academic year and it is either approved or pending review. You can only resubmit if the previous submission was rejected."
                        flash(f'You have already submitted "{subject_code} for {subject_name}" with completed status in this academic year and it is either approved or pending review. You can only resubmit if the previous submission was rejected.', 'error')
                        conn_check.close()
                        return redirect('/all_submissions')  # or appropriate redirect
                    else:
                        # All existing activities are rejected, allow normal point calculation
                        if author_position:
                            multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                            points = int(float(base_points) * multiplier)
                        else:
                            points = base_points
                else:
                    # No existing activities with this subject code, allow normal point calculation
                    if author_position:
                        multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                        points = int(float(base_points) * multiplier)
                    else:
                        points = base_points
                        
            except Exception as e:
                print(f"Error checking teaching module status: {e}")
                # In case of error, allow submission but log the issue
                if author_position:
                    multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                    points = int(float(base_points) * multiplier)
                else:
                    points = base_points
            finally:
                conn_check.close()
        elif category == 'Media':
            conn_check = sqlite3.connect('database.db')
            cursor_check = conn_check.cursor()
            table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
            try:
                cursor_check.execute(f'''
                    SELECT COUNT(*) FROM {table_name_check} WHERE category = ? AND academic_Year = ?
                ''', ('Media', academic_Year))
                        
                result = cursor_check.fetchone()
                media_count = result[0] if result else 0
                if media_count >= 5:
                    points = 0
                    zero_point_reason = "Exceeded limit of 5 Media activities in academic year"
                else:
                    points = 50  
            except Exception as e:
                print(f"Error checking media count: {e}")
                points = 50 
            finally:
                conn_check.close()
        elif category == 'Policy':
            try:
                # Get the points from user input
                if others_point:
                    points = int(float(others_point))
                    base_points = points
                else:
                    points = 0
                    base_points = 0
            except Exception as e:
                print(f"Error parsing Policy points: {e}")
                points = 0
                base_points = 0
            zero_point_reason = ""
        elif (category == 'Research' and
            subcategory == 'Whitepaper (only 1 in academic year)'):
            conn_check = sqlite3.connect('database.db')
            cursor_check = conn_check.cursor()
            table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
            try:
                cursor_check.execute(f'''
                    SELECT COUNT(*) FROM {table_name_check} WHERE category = ? AND subcategory = ? AND academic_Year = ?
                ''', ('Research', 'Whitepaper (only 1 in academic year)', academic_Year))
                               
                result = cursor_check.fetchone()
                whitepaper_count = result[0] if result else 0
                if whitepaper_count >= 1:
                    points = 0
                    zero_point_reason = "Exceeded limit of 1 whitepapers in academic year"
                else:
                    if (category == 'Research' and current_stage in ['Accepted / Impress', 'Submitted / In Review']):
                        points = 0
                        zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
                    else:
                        if author_position:
                            multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                            points = int(float(base_points) * multiplier)
                        else:
                            points = base_points
            except Exception as e:
                print(f"Error checking whitepaper count: {e}")
            finally:
                conn_check.close()
        elif (category == 'Research' and
            subcategory == 'BOOKS (refer criticality calculation for point distribution)'):
            conn_check = sqlite3.connect('database.db')
            cursor_check = conn_check.cursor()
            table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
            try:
                cursor_check.execute(f'''
                    SELECT COUNT(*) FROM {table_name_check} WHERE category = ? AND subcategory = ? AND academic_Year = ?
                ''', ('Research', 'BOOKS (refer criticality calculation for point distribution)', academic_Year))
                               
                result = cursor_check.fetchone()
                books_count = result[0] if result else 0
                if books_count >= 2:
                    points = 0
                    zero_point_reason = "Exceeded limit of 2 books in academic year"
                else:
                    if (category == 'Research' and current_stage in ['Accepted / Impress', 'Submitted / In Review']):
                        points = 0
                        zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
                    else:
                        if author_position:
                            multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                            points = int(float(base_points) * multiplier)
                        else:
                            points = base_points
            except Exception as e:
                print(f"Error checking books count: {e}")
            finally:
                conn_check.close()
        elif (category == 'Research' and current_stage in ['Accepted / Impress', 'Submitted / In Review']):
            points = 0
            zero_point_reason = f"Current Stage is '{current_stage}', so points not awarded."
        elif (category == 'Administration' and 
            subcategory in ['COE co-chair (subject to meeting at least 60% of the required COE KRAs)',
                            'Chair Professorship – holder (subject to meeting at least 40% of the required Chair KRAs)',
                            'Program Directors: curriculum development, appointment of visiting faculty, measuring outcomes of full time/visiting/adjunct faculty, development of delivery techniques, corporate alignment within the curriculum, measuring program and course outcomes and student progression',
                            'Area Chairs']):
            # Check submission count for this specific Administration subcategory in the academic year (excluding current activity)
            conn_check = sqlite3.connect('database.db')
            cursor_check = conn_check.cursor()
            table_name_check = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
            
            try:
                # Count existing submissions for this specific subcategory in this academic year (excluding current activity being updated)
                cursor_check.execute(f'''
                    SELECT COUNT(*) FROM {table_name_check} 
                    WHERE category = ? AND subcategory = ? AND academic_Year = ? AND email = ? AND id != ?
                ''', ('Administration', subcategory, academic_Year, email, activity_id))
                
                submission_count = cursor_check.fetchone()[0]
                
                # Maximum 12 submissions per academic year for these subcategories
                if submission_count >= 12:
                    points = 0
                    zero_point_reason = f"Maximum limit of 12 submissions reached for '{subcategory}' in academic year {academic_Year}"
                else:
                    # Calculate points divided by 12 for each submission
                    if subcategory == 'COE co-chair (subject to meeting at least 60% of the required COE KRAs)':
                        points_per_submission = 167 if submission_count < 8 else 166  # 166 points per submission
                    elif subcategory == 'Chair Professorship – holder (subject to meeting at least 40% of the required Chair KRAs)':
                        points_per_submission = 167 if submission_count < 8 else 166  # 166 points per submission  
                    elif subcategory == 'Program Directors: curriculum development, appointment of visiting faculty, measuring outcomes of full time/visiting/adjunct faculty, development of delivery techniques, corporate alignment within the curriculum, measuring program and course outcomes and student progression':
                        points_per_submission = 150  # 150 points per submission
                    elif subcategory == 'Area Chairs':
                        points_per_submission = 100  # 100 points per submission
                    
                    # Apply author position multiplier if applicable
                    if author_position:
                        if categoryType == "teaching" or categoryType == "Vice Dean":
                            multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                        else:
                            multiplier = author_multiplier.get(author_position, 1.0)
                        points = int(float(points_per_submission) * multiplier)
                    else:
                        points = points_per_submission
                    
            except Exception as e:
                print(f"Error checking Administration subcategory submission count: {e}")
                # In case of error, allow the update but log the issue
                if author_position:
                    if categoryType == "teaching" or categoryType == "Vice Dean":
                        multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                        points = int(float(base_points) * multiplier)
                    else:
                        multiplier = author_multiplier.get(author_position, 1.0)
                        points = int(float(base_points) * multiplier)
                else:
                    points = base_points
                zero_point_reason = ""
            finally:
                conn_check.close()
        else:
            if author_position:
                multiplier = author_multiplier_Teaching.get(author_position, 1.0)
                points = int(float(base_points) * multiplier)
            else:
                points = base_points
               
        original_points = base_points

    # Create user folder if it doesn't exist
    user_folder = os.path.join(app.config['UPLOAD_FOLDER'], sanitize_email(email))
    if not os.path.exists(user_folder):
        os.makedirs(user_folder)

    # Handle file uploads
    new_files = request.files.getlist('files[]')
    print(f"Received {len(new_files)} new files for upload {new_files}")

    # Get existing file paths that should be kept
    existing_files = request.form.getlist('existing_files[]')
    print(f"Existing files to keep: {existing_files}")

    # Combine the paths
    all_file_paths = []

    # Clean and add existing files that user wants to keep
    if existing_files:
        # Join existing files and clean them as a batch
        existing_files_str = ','.join(existing_files)
        cleaned_existing_str = clean_file_paths_for_template(existing_files_str)
        
        # Split back and add to all_file_paths
        if cleaned_existing_str:
            cleaned_existing_list = [path.strip() for path in cleaned_existing_str.split(',') if path.strip()]
            all_file_paths.extend(cleaned_existing_list)

    # Process and add new files
    for file in new_files:
        if file and file.filename and allowed_file(file.filename):
            filename = secure_filename(file.filename)
            file_path = os.path.join(user_folder, filename)
            file.save(file_path)
            rel_path = os.path.join('uploads', sanitize_email(email), filename)
            all_file_paths.append(rel_path)

    file_path_str = ','.join(all_file_paths)

    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    if activity_id:
        try:
            cursor.execute(f"DELETE FROM {table_name_Pending} WHERE activity_id = ?", (activity_id,))
        except Exception as delete_error:
            flash(f"Error while removing old entry: {str(delete_error)}", 'error')
    conn.commit()
    conn.close()

    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    print("Updating activity with ID:", points, original_points)
    try:
        if file_path_str:
            # Update with new files
            cursor.execute(f'''
                UPDATE {table_name} 
                SET academic_Year = ?, category = ?, subcategory = ?, admin_research_type = ?, 
                    deep_option = ?, activity_date = ?, title = ?, description = ?, 
                    current_stage = ?, author_position = ?, journal_id = ?, author_name = ?, 
                    Goal_name = ?, Paper_name = ?, subject_code = ?, subject_name = ?, 
                    points = ?, original_points = ?, zero_point_reason = ?, file_path = ?
                WHERE id = ? AND email = ? AND schoolname = ?
            ''', (academic_Year, category, subcategory, admin_research_type, deep_option, 
                  activity_date, title, description, current_stage, author_position, 
                  journal_ISSN_id, author_name, Goal_name, Paper_name, subject_code, 
                  subject_name, points,original_points, zero_point_reason, file_path_str, activity_id, email, schoolname))
        else:
            # Update without changing files
            cursor.execute(f'''
                UPDATE {table_name} 
                SET academic_Year = ?, category = ?, subcategory = ?, admin_research_type = ?, 
                    deep_option = ?, activity_date = ?, title = ?, description = ?, 
                    current_stage = ?, author_position = ?, journal_id = ?, author_name = ?, 
                    Goal_name = ?, Paper_name = ?, subject_code = ?, subject_name = ?, 
                    points = ?,original_points = ?, zero_point_reason = ?
                WHERE id = ? AND email = ? AND schoolname = ?
            ''', (academic_Year, category, subcategory, admin_research_type, deep_option, 
                  activity_date, title, description, current_stage, author_position, 
                  journal_ISSN_id, author_name, Goal_name, Paper_name, subject_code, 
                  subject_name, points, original_points, zero_point_reason, activity_id, email, schoolname))

        # Also update pending activities table if the activity exists there
        table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        conn_status = sqlite3.connect('Activitystatus.db')
        cursor_status = conn_status.cursor()
        
        try:
            cursor_status.execute(f'''
                UPDATE {table_name_Pending} 
                SET category = ?, subcategory = ?, points = ?, zero_point_reason = ?
                WHERE activity_id = ?
            ''', (category, subcategory, points, zero_point_reason, activity_id))
            conn_status.commit()
        except sqlite3.OperationalError:
            # Table might not exist
            pass
        finally:
            conn_status.close()

        conn.commit()
        flash('Activity updated successfully!', 'success')
        
    except Exception as e:
        conn.rollback()
        flash(f'Error updating activity: {str(e)}', 'error')
        print(f"Error updating activity: {e}")
    finally:
        conn.close()
    
    return redirect('/all_submissions')


@app.route('/check_restricted_activity_edit', methods=['POST'])
def check_restricted_activity_edit():
    """Check if a restricted administration activity can be edited/updated"""
    try:
        data = request.get_json()
        email = data.get('email')
        school = data.get('school')
        category = data.get('category')
        subcategory = data.get('subcategory')
        current_activity_id = data.get('current_activity_id')  # The activity being edited
        academic_year = data.get('academic_year')
        
        # List of restricted activities (only one allowed per academic year)
        restricted_activities = [
            'COE co-chair (subject to meeting at least 60% of the required COE KRAs)',
            'Chair Professorship – holder (subject to meeting at least 40% of the required Chair KRAs)',
            'Program Directors: curriculum development, appointment of visiting faculty, measuring outcomes of full time/visiting/adjunct faculty, development of delivery techniques, corporate alignment within the curriculum, measuring program and course outcomes and student progression',
            'Area Chairs'
        ]
        
        # Check if the subcategory is restricted
        if subcategory not in restricted_activities:
            return jsonify({'allowed': True})
        
        # Get current activity details to see what it was before
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        try:
            cursor.execute(f'SELECT subcategory FROM {table_name} WHERE id = ?', (current_activity_id,))
            current_activity = cursor.fetchone()
            current_subcategory = current_activity[0] if current_activity else None
            
            # If the activity is not changing its subcategory, allow it
            if current_subcategory == subcategory:
                return jsonify({'allowed': True, 'message': 'Same activity - editing allowed'})
            
            # Check how many times this restricted activity has been submitted in this academic year
            cursor.execute(f'''
                SELECT COUNT(*) FROM {table_name} 
                WHERE email = ? AND subcategory = ? AND academic_Year = ? AND id != ?
            ''', (email, subcategory, academic_year, current_activity_id))
            
            count = cursor.fetchone()[0]
            
            # Check if any of these are approved (cannot edit if approved exists)
            conn_status = sqlite3.connect('Activitystatus.db')
            cursor_status = conn_status.cursor()
            table_name_approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
            
            try:
                cursor_status.execute(f'''
                    SELECT COUNT(*) FROM {table_name_approved} 
                    WHERE email = ? AND subcategory = ? AND academic_year = ? AND activity_id != ?
                ''', (email, subcategory, academic_year, current_activity_id))
                
                approved_count = cursor_status.fetchone()[0]
                
                if approved_count > 0:
                    return jsonify({
                        'allowed': False, 
                        'message': f'You already have an approved "{subcategory}" activity for {academic_year}. You cannot change another activity to this type.'
                    })
                
            except sqlite3.OperationalError:
                approved_count = 0
            
            conn_status.close()
            
            # If there's already one submitted (and it's not the current one being edited), don't allow
            if count >= 1:
                return jsonify({
                    'allowed': False, 
                    'message': f'You can only submit "{subcategory}" once per academic year. You already have this activity submitted.'
                })
            
            return jsonify({'allowed': True})
            
        except sqlite3.OperationalError:
            return jsonify({'allowed': True})
        finally:
            conn.close()
            
    except Exception as e:
        print(f"Error in check_restricted_activity_edit: {e}")
        return jsonify({'allowed': True})
    

def clean_file_paths_for_template(file_paths):
    if not file_paths:
        return ''
    
    if isinstance(file_paths, list):
        # Clean each path in the list
        cleaned_paths = []
        for path in file_paths:
            if path:
                # Convert to string and clean
                clean_path = str(path).strip()
                
                # Remove HTML entities
                clean_path = html.unescape(clean_path)
                
                # Remove trailing artifacts after file extensions
                clean_path = re.sub(r'(\.[a-z]{2,4})[\'"\]\s]+.*$', r'\1', clean_path, flags=re.IGNORECASE)
                
                # Remove any remaining quotes or brackets
                clean_path = re.sub(r'[\'"\[\]\s]+$', '', clean_path)
                
                if clean_path:
                    cleaned_paths.append(clean_path)
        
        return ','.join(cleaned_paths)
    else:
        # Handle string input
        clean_paths = str(file_paths).strip()
        
        # Remove HTML entities
        clean_paths = html.unescape(clean_paths)
        
        # Split by comma and clean each path
        paths = [p.strip() for p in clean_paths.split(',') if p.strip()]
        cleaned_paths = []
        
        for path in paths:
            # Remove trailing artifacts after file extensions
            clean_path = re.sub(r'(\.[a-z]{2,4})[\'"\]\s]+.*$', r'\1', path, flags=re.IGNORECASE)
            
            # Remove any remaining quotes or brackets
            clean_path = re.sub(r'[\'"\[\]\s]+$', '', clean_path)
            
            if clean_path:
                cleaned_paths.append(clean_path)
        
        return ','.join(cleaned_paths)
    
@app.route('/all_transactions')
def all_transactions():
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
        
    email = session['email']
    school = session['school']
    
    # Get all activities
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? ORDER BY submit_date DESC', (email,))
        activities = cursor.fetchall()
    except sqlite3.OperationalError:
        activities = []
    
    conn.close()
    
    # Get only approved activities
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ?', (email,))
        approved = cursor.fetchall()
    except sqlite3.OperationalError:
        approved = []
    
    conn.close()
    
    # Create a list of approved activities with details
    approved_activities = []
    for approval in approved:
        activity_id = approval[2]  # Get the activity ID from the approval
        
        # Find the corresponding activity details
        activity_details = None
        for activity in activities:
            if activity[0] == activity_id:
                activity_details = activity
                break
        
        if activity_details:
            # Combine approval and activity details
            approved_activities.append({
                'id': activity_id,
                'title': activity_details[10],
                'category': activity_details[5],
                'date': activity_details[17],
                'points': approval[6],
                'status': approval[7],
                'report_date': approval[9]
            })
    
    return render_template('all_transactions.html', 
                          approved_activities=approved_activities,
                          activities=activities,
                          category = session.get('category') or session.get('dean_type'))

@app.route('/view_details/<string:email>/<string:school>/<string:category>')
def view_details(email,school,category):
    email = email
    school = school
    catagory = category
    academic_year = request.args.get('academic_year', get_current_academic_year())
    if academic_year < "2025-2026":
        academic_year = "2025-2026"

    available_years = get_available_academic_years_noParams()
    if academic_year not in available_years:
        academic_year = get_current_academic_year()

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? AND academic_Year = ? ORDER BY submit_date DESC', 
                      (email, academic_year))
        activities = cursor.fetchall()
        activity_count = len(activities)
    except sqlite3.OperationalError:
        activities = []
        activity_count = 0
    
    conn.close()
    activity_ids = [str(activity[0]) for activity in activities]
    # Get approval status information
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    table_name_Rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        if activity_ids:
            placeholders = ','.join(['?'] * len(activity_ids))
            
            cursor.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ? AND activity_id IN ({placeholders})', 
                          [email] + activity_ids)
            approved = cursor.fetchall()
            
            cursor.execute(f'SELECT * FROM {table_name_Pending} WHERE email = ? AND activity_id IN ({placeholders})', 
                          [email] + activity_ids)
            pending = cursor.fetchall()
            
            cursor.execute(f'SELECT * FROM {table_name_Rejected} WHERE email = ? AND activity_id IN ({placeholders})', 
                          [email] + activity_ids)
            rejected = cursor.fetchall()
        else:
            approved = []
            pending = []
            rejected = []
            
        approved_count = len(approved)
        approved_points = sum(row[6] for row in approved if row[6] is not None)
        
        # Calculate category-specific points
        if category.lower() == 'teaching' or category in ['Dean', 'Vice Dean']:
            approved_Teaching_points = sum(row[6] for row in approved if row[5] == 'Teaching' and row[6] is not None)
            approved_Research_points = sum(row[6] for row in approved if row[5] == 'Research' and row[6] is not None)
            approved_Admin_points = sum(row[6] for row in approved if row[5] == 'Administration' and row[6] is not None)
            approved_Executive_points = sum(row[6] for row in approved if row[5] == 'Executive Education & Consulting' and row[6] is not None)
            approved_ERS_points = sum(row[6] for row in approved if row[5] == 'ERS' and row[6] is not None)
        else:  # non-teaching
            approved_projects_points = sum(row[6] for row in approved if row[5] == 'Projects' and row[6] is not None)
            approved_patents_points = sum(row[6] for row in approved if row[5] == 'Patents' and row[6] is not None)
            approved_admin_points = sum(row[6] for row in approved if row[5] == 'Administration (AI Research Centre)' and row[6] is not None)
        
        pending_count = len(pending)
        rejected_count = len(rejected)
        
    except sqlite3.OperationalError:
        approved = []
        pending = []
        rejected = []
        approved_count = 0 
        approved_points = 0
        pending_count = 0
        rejected_count = 0
    
    conn.close()
    
    # Calculate rating based on points and category
    if category.lower() == 'teaching' or category in ['Dean', 'Vice Dean']:
        # Teaching staff rating scale
        if 0 <= approved_points <= 6500:
            rating = 'Unsatisfactory'
            stars = 0
            Increment = 'N/A'
        elif 6501 <= approved_points <= 7500:
            rating = 'Effective'
            stars = 3
            Increment = '8%'
        elif 7501 <= approved_points <= 9000:
            rating = 'Highly Effective'
            stars = 4
            Increment = '11%'
        elif 9001 <= approved_points <= 11000:
            rating = 'Exceptional'
            stars = 5
            Increment = '15%'
        else:
            rating = 'Exceptional'
            stars = 5
            Increment = '15%'
        progress_percentage = min((approved_points / 11000) * 100, 100)
    else:
        # Non-teaching staff rating scale
        if approved_points <= 6000:
            rating = 'Unsatisfactory'
            stars = 0
            Increment = 'N/A'
        elif approved_points <= 7500:
            rating = 'Effective'
            stars = 3
            Increment = '8%'
        elif approved_points <= 8500:
            rating = 'Highly Effective'
            stars = 4
            Increment = '11%'
        else:
            rating = 'Exceptional'
            stars = 5
            Increment = '15%'
        progress_percentage = min((approved_points / 9000) * 100, 100)
    
    # Get available academic years for this user
    available_years = get_available_academic_years_for_user(email, school)
    
    return render_template('Admin_View_Details.html',                           
                        activities=activities,
                        approved=approved,
                        pending=pending,
                        rejected=rejected,
                        category=category,
                        activity_count=activity_count,
                        approved_count=approved_count,
                        approved_points=approved_points,
                        pending_count=pending_count,
                        rejected_count=rejected_count,
                        progress_percentage=progress_percentage,
                        rating=rating,
                        stars=stars,
                        Increment=Increment,
                        current_academic_year=academic_year,
                        available_academic_years=available_years,
                        email=email,
                        school=school)

@app.route('/view_notification')
def view_notification():
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    # Get user role from session
    category = session.get('category') or session.get('dean_type')
    notifications = []
    unread_count = 0

    try:
        if category == 'Vice Dean':
            cursor.execute("""
                SELECT * 
                FROM activity_notifications 
                WHERE sender_school = ? 
                AND User_type IN ('teaching', 'non-teaching') 
                ORDER BY created_at DESC
            """, (session['school'],))
            notifications = cursor.fetchall()

            cursor.execute("""
                SELECT COUNT(*) 
                FROM activity_notifications 
                WHERE sender_school = ? 
                AND User_type IN ('teaching', 'non-teaching') 
                AND is_read = 0
            """, (session['school'],))
            unread_count = cursor.fetchone()[0]

            # Mark notifications as read after fetching
            cursor.execute("""
                UPDATE activity_notifications
                SET is_read = 1
                WHERE sender_school = ? 
                AND User_type IN ('teaching', 'non-teaching')  
                AND is_read = 0
            """, (session['school'],))

        elif category == 'Dean':
            cursor.execute("""
                SELECT * 
                FROM activity_notifications 
                WHERE sender_school = ? 
                AND User_type IN ('Vice Dean') 
                ORDER BY created_at DESC
            """, (session['school'],))
            notifications = cursor.fetchall()

            cursor.execute("""
                SELECT COUNT(*) 
                FROM activity_notifications 
                WHERE sender_school = ? 
                AND User_type IN ('Vice Dean')  
                AND is_read = 0
            """, (session['school'],))
            unread_count = cursor.fetchone()[0]

            # Mark notifications as read after fetching
            cursor.execute("""
                UPDATE activity_notifications
                SET is_read = 1
                WHERE sender_school = ? 
                AND User_type IN ('Vice Dean')  
                AND is_read = 0
            """, (session['school'],))

    finally:
        conn.commit()
        conn.close()

    return render_template('Notification.html',
                           notifications=notifications,
                           unread_count=unread_count,
                           dean_type=session.get('dean_type'))


@app.route('/update_activity/<int:activity_id>', methods=['GET', 'POST'])
def update_activity(activity_id):
    if request.method == 'POST':
        # Handle form submission to update the activity
        email = request.form['email']
        schoolname = request.form['schoolname']
        title = request.form['title']
        description = request.form['description']
        current_stage = request.form['current_stage']
        status = request.form['status']
        submit_date = request.form['submit_date']
        # Handle file uploads if necessary

        # Update the activity in the database
        table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{schoolname}'
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        try:
            cursor.execute(f'''
                UPDATE {table_name}
                SET title = ?, description = ?, current_stage = ?, status = ?, submit_date = ?
                WHERE id = ?
            ''', (title, description, current_stage, status, submit_date, activity_id))
            conn.commit()
            flash('Activity updated successfully!', 'success')
        except Exception as e:
            flash(f'An error occurred while updating the activity: {str(e)}', 'error')
        finally:
            conn.close()
        return redirect('/all_submissions')  # Redirect to the submissions page

    # Fetch existing activity data
    email = session['email']
    school = session['school']
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    cursor.execute(f'SELECT * FROM {table_name} WHERE id = ?', (activity_id,))
    activity = cursor.fetchone()
    conn.close()

    if not activity:
        flash('Activity not found', 'error')
        return redirect('/all_submissions')

    return render_template('Update_activity.html', activity=activity, email=email, school=school)
    
@app.route('/download_teaching_report')
def download_teaching_report():
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
        
    email = session['email']
    school = session['school']
    year = request.args.get('year', '')
    
    # Create a temporary file
    temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.csv')
    temp_filename = temp_file.name
    temp_file.close()  # Close the file so we can write to it
    
    with open(temp_filename, 'w', newline='') as csvfile:
        writer = csv.writer(csvfile)
        
        # Write header row
        writer.writerow(['Woxsen University - Teaching KRA Points Summary'])
        writer.writerow(['Academic Year', year if year else 'All Years'])
        writer.writerow(['Employee Email', email])
        writer.writerow(['School', school])
        writer.writerow([])  # Empty row for spacing
        writer.writerow(['Category', 'Points Earned'])
        
        # First get activities for the specific year
        db_conn = sqlite3.connect('database.db')
        db_cursor = db_conn.cursor()
        table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        try:
            # Get activities for the specific year
            if year and year.strip():
                db_cursor.execute(f'SELECT id, category FROM {table_name} WHERE email = ? AND academic_Year = ?', (email, year))
            else:
                db_cursor.execute(f'SELECT id, category FROM {table_name} WHERE email = ?', (email,))
                
            activities = db_cursor.fetchall()
            year_activity_ids = [str(activity[0]) for activity in activities]
            
            # Get approved activities
            conn = sqlite3.connect('Activitystatus.db')
            cursor = conn.cursor()
            table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
            
            if year_activity_ids:
                # Get only approved activities that match the year's activity IDs
                placeholders = ','.join(['?'] * len(year_activity_ids))
                cursor.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ? AND activity_id IN ({placeholders})', 
                              [email] + year_activity_ids)
                approved = cursor.fetchall()
            else:
                approved = []
            
            # Calculate points by category
            teaching_points = sum(a[6] for a in approved if a[5] == 'Teaching' and a[6] is not None)
            research_points = sum(a[6] for a in approved if a[5] == 'Research' and a[6] is not None)
            admin_points = sum(a[6] for a in approved if a[5] == 'Administration' and a[6] is not None)
            executive_points = sum(a[6] for a in approved if a[5] == 'Executive Education & Consulting' and a[6] is not None)
            ers_points = sum(a[6] for a in approved if a[5] == 'ERS' and a[6] is not None)
            total_points = teaching_points + research_points + admin_points + executive_points + ers_points
            
            # Write data rows
            writer.writerow(['Teaching', teaching_points])
            writer.writerow(['Research', research_points])
            writer.writerow(['Administration', admin_points])
            writer.writerow(['Executive Education & Consulting', executive_points])
            writer.writerow(['ERS', ers_points])
            writer.writerow([])  # Empty row for spacing
            writer.writerow(['Total Points', total_points])
            
            # Add rating information
            if total_points < 6500:
                rating = 'Unsatisfactory'
                increment = 'N/A'
            elif total_points <= 7500:
                rating = 'Effective'
                increment = '8% of CTC'
            elif total_points <= 9000:
                rating = 'Highly Effective'
                increment = '11% of CTC'
            else:
                rating = 'Exceptional'
                increment = '15% of CTC'
                
            writer.writerow([])
            writer.writerow(['Performance Rating', rating])
            writer.writerow(['Increment Eligibility', increment])
            
            # Write point transactions
            writer.writerow([])
            writer.writerow(['Point Transactions'])
            writer.writerow(['Activity ID', 'Category', 'Points', 'Status', 'Report Date'])
            for approval in approved:
                writer.writerow([approval[2], approval[5], approval[6], approval[7], approval[9]])
            
        except sqlite3.OperationalError as e:
            writer.writerow(['Error retrieving data', str(e)])
        finally:
            db_conn.close()
            if 'conn' in locals():
                conn.close()
    
    # Send the file
    return send_file(
        temp_filename,
        as_attachment=True,
        download_name=f'teaching_points_summary_{year if year else "all"}.csv',
        mimetype='text/csv'
    )

@app.route('/download_non_teaching_report')
def download_non_teaching_report():
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
        
    email = session['email']
    school = session['school']
    year = request.args.get('year', '')
    
    # Create a temporary file
    temp_file = tempfile.NamedTemporaryFile(delete=False, suffix='.csv')
    temp_filename = temp_file.name
    temp_file.close()  # Close the file so we can write to it
    
    with open(temp_filename, 'w', newline='') as csvfile:
        writer = csv.writer(csvfile)
        
        # Write header row
        writer.writerow(['Woxsen University - Non-Teaching KRA Points Summary'])
        writer.writerow(['Academic Year', year if year else 'All Years'])
        writer.writerow(['Employee Email', email])
        writer.writerow(['School', school])
        writer.writerow([])  # Empty row for spacing
        writer.writerow(['Category', 'Points Earned'])
        
        # First get activities for the specific year
        db_conn = sqlite3.connect('database.db')
        db_cursor = db_conn.cursor()
        table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        try:
            # Get activities for the specific year
            if year and year.strip():
                db_cursor.execute(f'SELECT id, category FROM {table_name} WHERE email = ? AND academic_Year = ?', (email, year))
            else:
                db_cursor.execute(f'SELECT id, category FROM {table_name} WHERE email = ?', (email,))
                
            activities = db_cursor.fetchall()
            year_activity_ids = [str(activity[0]) for activity in activities]
            
            # Get approved activities
            conn = sqlite3.connect('Activitystatus.db')
            cursor = conn.cursor()
            table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
            
            if year_activity_ids:
                # Get only approved activities that match the year's activity IDs
                placeholders = ','.join(['?'] * len(year_activity_ids))
                cursor.execute(f'SELECT * FROM {table_name_Approved} WHERE email = ? AND activity_id IN ({placeholders})', 
                              [email] + year_activity_ids)
                approved = cursor.fetchall()
            else:
                approved = []
            
            # Calculate points by category
            projects_points = sum(a[6] for a in approved if a[5] == 'Projects' and a[6] is not None)
            patents_points = sum(a[6] for a in approved if a[5] == 'Patents' and a[6] is not None)
            admin_points = sum(a[6] for a in approved if a[5] == 'Administration (AI Research Centre)' and a[6] is not None)
            total_points = projects_points + patents_points + admin_points
            
            # Write data rows
            writer.writerow(['Projects', projects_points])
            writer.writerow(['Patents', patents_points])
            writer.writerow(['Administration (AI Research Centre)', admin_points])
            writer.writerow([])  # Empty row for spacing
            writer.writerow(['Total Points', total_points])
            
            # Add rating information
            if total_points <= 6000:
                rating = 'Unsatisfactory'
                increment = 'N/A'
            elif total_points <= 7500:
                rating = 'Effective'
                increment = '8%'
            elif total_points <= 8500:
                rating = 'Highly Effective'
                increment = '11%'
            else:
                rating = 'Exceptional'
                increment = '15%'
                
            writer.writerow([])
            writer.writerow(['Performance Rating', rating])
            writer.writerow(['Increment Eligibility', increment])
            
            # Write point transactions
            writer.writerow([])
            writer.writerow(['Point Transactions'])
            writer.writerow(['Activity ID', 'Category', 'Points', 'Status', 'Report Date'])
            for approval in approved:
                writer.writerow([approval[2], approval[5], approval[6], approval[7], approval[9]])
            
        except sqlite3.OperationalError as e:
            writer.writerow(['Error retrieving data', str(e)])
        finally:
            db_conn.close()
            if 'conn' in locals():
                conn.close()
    
    # Send the file
    return send_file(
        temp_filename,
        as_attachment=True,
        download_name=f'non_teaching_points_summary_{year if year else "all"}.csv',
        mimetype='text/csv'
    )

@app.route('/process_journal_pdf', methods=['POST'])
def process_journal_pdf():
    if 'file' not in request.files:
        return jsonify({'error': 'No file part'}), 400
        
    file = request.files['file']
    if file.filename == '':
        return jsonify({'error': 'No file selected'}), 400
        
    file_ext = os.path.splitext(file.filename)[1].lower()
    
    if file and (file_ext == '.pdf' or file_ext == '.docx'):
        # Save the uploaded file temporarily
        temp_dir = tempfile.mkdtemp()
        temp_path = os.path.join(temp_dir, secure_filename(file.filename))
        file.save(temp_path)
        
        try:
            # Extract text based on file type
            if file_ext == '.pdf':
                # Process PDF file
                doc = pymupdf.open(temp_path)
                first_page_text = doc[0].get_text("text")
                full_text = " ".join([page.get_text("text") for page in doc])
                doc.close()
            elif file_ext == '.docx':
                # Process DOCX file
                doc = docx.Document(temp_path)
                
                # Try to extract document properties first (might contain author info)
                doc_properties = {}
                try:
                    core_props = doc.core_properties
                    if hasattr(core_props, 'author') and core_props.author:
                        doc_properties['author'] = core_props.author
                    if hasattr(core_props, 'title') and core_props.title:
                        doc_properties['title'] = core_props.title
                except:
                    pass
                
                # Extract text from the document
                paragraphs = [p.text.strip() for p in doc.paragraphs if p.text.strip()]
                
                # For DOCX, we need to be smarter about finding the first page content
                # Look for title and author patterns in the first several paragraphs
                title_candidates = []
                author_candidates = []
                
                # Check the first 20 paragraphs for potential title/author information
                for i, para in enumerate(paragraphs[:20]):
                    # Titles are often short, centered, and in larger font
                    if len(para) < 200 and not para.endswith('.'):
                        title_candidates.append(para)
                    
                    # Authors often follow titles and contain names
                    if i > 0 and any(name_indicator in para.lower() for name_indicator in
                                   ['author', 'by', 'written', 'prepared', 'submitted']):
                        author_candidates.append(para)
                    
                    # Look for email patterns which often appear near author names
                    if '@' in para and '.' in para:
                        author_candidates.append(paragraphs[i-1] if i > 0 else para)
                
                # Combine the first several paragraphs for first_page_text
                # Include more paragraphs to ensure we capture author information
                first_page_text = "\n".join(paragraphs[:25])
                
                # Add document properties to the beginning to help the LLM
                if doc_properties:
                    properties_text = "Document Properties:\n"
                    for key, value in doc_properties.items():
                        properties_text += f"{key}: {value}\n"
                    first_page_text = properties_text + "\n" + first_page_text
                
                # Add title and author candidates as hints
                if title_candidates or author_candidates:
                    hint_text = "Possible title candidates:\n"
                    for tc in title_candidates[:3]:  # Limit to top 3
                        hint_text += f"- {tc}\n"
                    hint_text += "\nPossible author candidates:\n"
                    for ac in author_candidates[:5]:  # Limit to top 5
                        hint_text += f"- {ac}\n"
                    first_page_text = hint_text + "\n" + first_page_text
                
                # Get full text from the document
                full_text = "\n".join(paragraphs)
            
            print(f"First page text length: {len(first_page_text)}")
            print(f"Full text length: {len(full_text)}")
            print(f"First 500 chars: {first_page_text[:500]}")
            
            # Initialize Gemini model with JSON format
            def get_gemini_model_json():
                return genai.GenerativeModel(
                    model_name="gemini-2.5-flash",
                    generation_config={
                        "temperature": 0.1,
                        "top_p": 0.8,
                        "top_k": 40,
                        "max_output_tokens": 4096,
                        "response_mime_type": "application/json"
                    },
                    safety_settings={
                        HarmCategory.HARM_CATEGORY_HARASSMENT: HarmBlockThreshold.BLOCK_MEDIUM_AND_ABOVE,
                        HarmCategory.HARM_CATEGORY_HATE_SPEECH: HarmBlockThreshold.BLOCK_MEDIUM_AND_ABOVE,
                        HarmCategory.HARM_CATEGORY_SEXUALLY_EXPLICIT: HarmBlockThreshold.BLOCK_MEDIUM_AND_ABOVE,
                        HarmCategory.HARM_CATEGORY_DANGEROUS_CONTENT: HarmBlockThreshold.BLOCK_MEDIUM_AND_ABOVE,
                    }
                )
            
            # Function to call Gemini with better error handling
            def call_gemini_json(prompt, max_retries=3):
                for attempt in range(max_retries):
                    try:
                        model = get_gemini_model_json()
                        response = model.generate_content(prompt)
                        print(f"Attempt {attempt + 1} - Raw Gemini response: {response.text}")
                        
                        # Clean the response text
                        response_text = response.text.strip()
                        
                        # Remove any markdown formatting if present
                        if response_text.startswith('```json'):
                            response_text = response_text[7:]
                        if response_text.endswith('```'):
                            response_text = response_text[:-3]
                        
                        response_text = response_text.strip()
                        
                        # Try to parse JSON
                        try:
                            parsed_json = json.loads(response_text)
                            return parsed_json
                        except json.JSONDecodeError as je:
                            print(f"JSON decode error on attempt {attempt + 1}: {je}")
                            print(f"Response text: {response_text}")
                            if attempt == max_retries - 1:
                                return None
                            continue
                            
                    except Exception as e:
                        print(f"Gemini API error on attempt {attempt + 1}: {e}")
                        if attempt == max_retries - 1:
                            return None
                        continue
                
                return None
            
            # Create improved prompt template (similar to your Llama version)
            def create_prompt(context, question):
                return f"""Answer the question based only on the following context:
{context}
---
{question}"""
            
            # Extract journal name from first page text using regex patterns (ORIGINAL VERSION)
            def extract_paper_name(text):
                import re
                patterns = [
                    r'Journal of [A-Z][a-zA-Z &-]+',
                    r'([A-Z][a-zA-Z]+(?: [A-Z][a-zA-Z]+)*) \d{4}',  # e.g., Diagnostics 2023
                    r'(?<=ISSN:)\s*[A-Z][a-zA-Z &-]+',  # fallback
                    r'International Journal of [A-Z][a-zA-Z &-]+',
                    r'IEEE [A-Z][a-zA-Z &-]+',
                    r'ACM [A-Z][a-zA-Z &-]+',
                    r'Springer [A-Z][a-zA-Z &-]+',
                    r'Elsevier [A-Z][a-zA-Z &-]+',
                    r'Nature [A-Z][a-zA-Z &-]*',
                    r'Science [A-Z][a-zA-Z &-]*'
                ]
                for pattern in patterns:
                    match = re.search(pattern, text, re.IGNORECASE)
                    if match:
                        result = match.group(0).strip()
                        # Clean up the result to remove years
                        result = re.sub(r'\s+\d{4}.*$', '', result)
                        return result
                return None
            
            # Try to extract journal name using regex first
            paper_name = extract_paper_name(first_page_text)
            print(f"Regex paper name: {paper_name}")
            
            # If regex fails, use Gemini to extract journal name
            if not paper_name:
                journal_query = '''Extract ONLY the name of the journal or publication where this article was published. Look for:
- Journal names (e.g., "Journal of Computer Science", "Nature Communications")
- Conference proceedings names
- Publisher names followed by publication titles

IMPORTANT:
- Do NOT include years, volume numbers, issue numbers, or page numbers
- Do NOT include "Vol.", "Issue", "pp.", dates, or numbers
- Return only the clean journal/publication name

Examples of good outputs:
- "Journal of Machine Learning Research"
- "Nature Communications"
- "IEEE Transactions on Software Engineering"

Examples of bad outputs:
- "Journal of AI 2023 Vol 15"
- "Nature Communications, 2024, pp 123-145"

Provide the output in this JSON format:
{
    "paper_name": "Clean journal name without years or volume info"
}

If you cannot find a clear journal name, return "Unknown Journal".'''
                
                prompt = create_prompt(first_page_text, journal_query)
                journal_response = call_gemini_json(prompt)
                
                if journal_response and isinstance(journal_response, dict):
                    extracted_name = journal_response.get("paper_name", "Unknown Journal")
                    
                    # Clean the LLM result to remove years and extra info
                    import re
                    if extracted_name and extracted_name != "Unknown Journal":
                        extracted_name = re.sub(r'\s*\d{4}.*$', '', extracted_name)  # Remove year and everything after
                        extracted_name = re.sub(r'\s*vol\.?\s*\d+.*$', '', extracted_name, re.IGNORECASE)  # Remove volume info
                        extracted_name = re.sub(r'\s*[,;:].*$', '', extracted_name)  # Remove everything after comma/semicolon/colon
                        extracted_name = extracted_name.strip()
                    
                    paper_name = extracted_name
                else:
                    paper_name = "Unknown Journal"
            
            print(f"Final paper name: {paper_name}")
            
            # Extract metadata with improved instructions for DOCX
            metadata_query = '''Extract the title of the journal/document and the full list of authors along with their positions/ranks (e.g., Captain, Colonel, Dr., etc.).

For the title: Look for the most prominent heading or the first significant text that appears to be a title.

For authors: Look for names that appear after the title and before the main content. Authors might be indicated by phrases like "by", "authored by", "written by", or might appear with affiliations, email addresses, or academic credentials.

Provide the output in this JSON format:
{
    "title": "",
    "author_name": ["Author 1 - Position", "Author 2 - Position"]
}

If you're uncertain about any information, make your best guess rather than leaving fields empty.'''
            
            prompt = create_prompt(first_page_text, metadata_query)
            metadata_response = call_gemini_json(prompt)
            
            # Initialize metadata with defaults
            metadata = {
                "title": "Unknown",
                "author_name": []
            }
            
            if metadata_response and isinstance(metadata_response, dict):
                metadata["title"] = metadata_response.get("title", "Unknown")
                metadata["author_name"] = metadata_response.get("author_name", [])
                print(f"Successfully extracted metadata: {metadata}")
            else:
                print("Failed to extract metadata, using defaults")
            
            # If no authors were found, try a more focused approach
            if not metadata["author_name"] and file_ext == '.docx':
                # Try a more direct query just for authors
                author_query = '''Focus ONLY on finding the authors of this document. Look for names of people, especially:
- Names that appear near the beginning of the document
- Names followed by affiliations, degrees, or email addresses
- Names preceded by "Author", "By", "Written by", etc.

Return ONLY a JSON array of author names with their positions/affiliations if available:
{
    "author_name": ["Author 1 - Position", "Author 2 - Position"]
}'''
                
                author_prompt = create_prompt(first_page_text, author_query)
                author_response = call_gemini_json(author_prompt)
                
                if author_response and isinstance(author_response, dict):
                    if "author_name" in author_response and author_response["author_name"]:
                        metadata["author_name"] = author_response["author_name"]
                        print(f"Found authors in second attempt: {metadata['author_name']}")
            
            # Get summary
            summary_query = '''Provide a concise 3–5 line summary (description) of the entire document, focusing on its objective, key insights, and conclusion. Output JSON in this format:
{
    "description": "Line 1. Line 2. Line 3. Line 4. Line 5."
}'''
            
            # Use full text for summary to get better context
            summary_text = full_text if len(full_text) > len(first_page_text) else first_page_text
            
            # Limit text length to avoid token limits
            if len(summary_text) > 8000:
                summary_text = summary_text[:8000] + "..."
            
            prompt = create_prompt(summary_text, summary_query)
            summary_response = call_gemini_json(prompt)
            
            description = "No summary available."
            if summary_response and isinstance(summary_response, dict):
                description = summary_response.get("description", "No summary available.")
                print(f"Successfully extracted description: {description[:100]}...")
            else:
                print("Failed to extract description, using default")
            
            # Final JSON Output
            final_data = {
                "paper_name": paper_name,
                "title": metadata["title"],
                "author_name": metadata["author_name"],
                "description": description
            }
            
            print(f"Final data: {final_data}")
            
            # Clean up temporary file
            os.remove(temp_path)
            os.rmdir(temp_dir)
            
            return jsonify(final_data)
            
        except Exception as e:
            print(f"Error processing file: {str(e)}")
            import traceback
            traceback.print_exc()
            
            # Clean up temporary file
            try:
                os.remove(temp_path)
                os.rmdir(temp_dir)
            except:
                pass
            
            return jsonify({'error': str(e)}), 500
    
    return jsonify({'error': 'Invalid file format. Please upload a PDF or DOCX file.'}), 400

@app.route('/.well-known/appspecific/com.chrome.devtools.json')
def chrome_devtools():
    return jsonify({
        "name": "Woxsen KRA System",
        "version": "1.0",
        "description": "Key Result Area management system with journal data extraction"
    })

@app.route('/classify_sdg', methods=['POST'])
def classify_sdg_endpoint():
    try:
        if 'file' not in request.files:
            return jsonify({'error': 'No file provided'}), 400
        
        file = request.files['file']
        if file.filename == '':
            return jsonify({'error': 'No file selected'}), 400
        
        if not allowed_file(file.filename):
            return jsonify({'error': 'File type not allowed'}), 400
        
        print(f"Processing file: {file.filename}")
        
        # Extract text based on file type
        filename = file.filename.lower()
        if filename.endswith('.pdf'):
            text = extract_text_from_pdf_for_sdg(file)
        elif filename.endswith('.docx'):
            text = extract_text_from_docx_for_sdg(file)
        else:
            return jsonify({'error': 'Unsupported file format'}), 400
        
        print(f"Extracted text length: {len(text)}")
        
        if not text.strip():
            return jsonify({'error': 'No text could be extracted from the document'}), 400
        
        if len(text.strip()) < 50:
            return jsonify({'error': 'Document contains insufficient text for classification'}), 400
        
        # Classify the text
        sdg_goal = classify_sdg(text)
        print(f"Final classification: {sdg_goal}")
        
        return jsonify({
            'success': True,
            'sdg_goal': sdg_goal,
            'text_length': len(text),
            'text_preview': text[:200] + "..." if len(text) > 200 else text
        })
        
    except Exception as e:
        print(f"Error in SDG classification endpoint: {e}")
        import traceback
        traceback.print_exc()
        return jsonify({'error': f'Failed to classify document: {str(e)}'}), 500


@app.route('/Gtrmp_dash')
def Gtrmp_dash():
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
    email = session['email']
    school = session['school']
    category = session.get('category') or session.get('dean_type')

    # Get selected academic year from query parameter or use current year
    selected_academic_year = request.args.get('academic_year', get_current_academic_year())
    
    # Validate academic year
    available_years = get_available_academic_years_for_user(email, school)
    if selected_academic_year not in available_years:
        selected_academic_year = get_current_academic_year()


    # Connect to DB
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    # Check in employees table
    cursor.execute('SELECT * FROM employees WHERE email = ? AND school = ?', (email,school))
    user = cursor.fetchone()
        
    if not user:
        # Check in deans table
        cursor.execute('SELECT * FROM deans WHERE email = ? AND school = ?', (email,school))
        user = cursor.fetchone()

    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? AND academic_Year = ? ORDER BY submit_date DESC', 
                      (email, selected_academic_year))
        activities = cursor.fetchall()
    except sqlite3.OperationalError:
        activities = []

    # Get all approved activities for this user WITH titles for the selected year
    conn_status = sqlite3.connect('Activitystatus.db')
    cursor_status = conn_status.cursor()
    table_name_Approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    # Get activity IDs for the selected academic year
    activity_ids = [str(activity[0]) for activity in activities]
    
    approved_data = []
    approved_titles = {}
    if activity_ids:
        placeholders = ','.join(['?'] * len(activity_ids))
        try:
            cursor_status.execute(f'SELECT activity_id, title FROM {table_name_Approved} WHERE activity_id IN ({placeholders})', 
                                activity_ids)
            approved_data = cursor_status.fetchall()
            approved_titles = {row[0]: row[1] for row in approved_data}
        except sqlite3.OperationalError:
            pass
    
    approved_ids = [row[0] for row in approved_data]
    
    try:
        cursor_status.execute(f'SELECT * FROM {table_name_Approved}')
        approved_activities = cursor_status.fetchall()
        # Filter approved activities to match the selected academic year activities
        approved_activities = [act for act in approved_activities if act[2] in approved_ids]
    except sqlite3.OperationalError:
        approved_activities = []
    conn_status.close()

    # Fetch activity details
    if approved_ids:
        placeholders = ','.join(['?'] * len(approved_ids))
        cursor.execute(f'SELECT * FROM {table_name} WHERE id IN ({placeholders})', approved_ids)
        activities = cursor.fetchall()
    else:
        activities = []

    recent_activities = sorted(activities, key=lambda x: x[17] or '', reverse=True)[:4]
    recent_titles = [a[10] for a in recent_activities]

    # Prepare GTRMP data
    teaching_activities = []
    research_activities = []
    grants_activities = []
    media_activities = []
    policy_activities = []
    
    for act in activities:
        cat = act[5]
        subcat = (act[6] or '').lower()

        # Teaching
        if cat == 'Teaching':
            teaching_activities.append(act)

        # Research (excluding government funding)
        elif cat == 'Research':
            if 'govt funding' in subcat:
                grants_activities.append(act)
            else:
                research_activities.append(act)

        # Administration (Faculty intrapreneurship)
        elif cat == 'Administration':
            if 'faculty intrapreneurship' in subcat and 'revenue generation of minimum inr 3,00,000' in subcat:
                grants_activities.append(act)

        # Executive Education & Consulting (School Endowment)
        elif cat == 'Executive Education & Consulting':
            if any(
                phrase in subcat for phrase in [
                    'school endowment: identify organizations or people, pitch and close deals for school endowment fund (up to rs.2 cr)',
                    'school endowment: identify organizations or people, pitch and close deals for school endowment fund (rs.2 cr – rs.5 cr)',
                    'school endowment: identify organizations or people, pitch and close deals for school endowment fund (rs. 5 cr & above)'
                ]
            ):
                grants_activities.append(act)

        # Media
        elif cat == 'Media':
            media_activities.append(act)

        # Policy
        elif cat == 'Policy':
            policy_activities.append(act)

    def concat_activities_teaching(acts):
        # For teaching: combine ALL relevant fields for comprehensive analysis
        combined_texts = []
        for a in acts:
            activity_id = a[0]
            subcategory = a[6] if len(a) > 6 and a[6] is not None else ""
            title = a[10] if len(a) > 10 and a[10] is not None else ""
            description = a[11] if len(a) > 11 and a[11] is not None else ""
            subject_name = a[25] if len(a) > 25 and a[25] is not None else ""
            subject_code = a[26] if len(a) > 26 and a[26] is not None else ""
            approved_title = approved_titles.get(activity_id, "")
            
            # Create a structured text entry for each activity
            activity_text = f"Activity ID {activity_id}: "
            if subcategory:
                activity_text += f"Category: {subcategory}. "
            if title:
                activity_text += f"Title: {title}. "
            if description:
                activity_text += f"Description: {description}. "
            if subject_name:
                activity_text += f"Subject: {subject_name}. "
            if subject_code:
                activity_text += f"Subject Code: {subject_code}. "
            if approved_title:
                activity_text += f"Approved Title: {approved_title}. "
            
            if activity_text.strip():
                combined_texts.append(activity_text.strip())
        
        return " | ".join(combined_texts)  # Use | as delimiter between activities
    
    def concat_activities_research(acts, approved_activities):
        # For research: combine subcategory and include actual points from approved_activities and 7th/8th index
        combined_texts = []
        total_research_points = 0
        
        for a in acts:
            activity_id = a[0]
            subcategory = a[6] if len(a) > 6 and a[6] is not None else ""
            admin_research_type = a[7] if len(a) > 7 and a[7] is not None else ""  # 7th index
            deep_option = a[8] if len(a) > 8 and a[8] is not None else ""  # 8th index
            title = a[10] if len(a) > 10 and a[10] is not None else ""
            description = a[11] if len(a) > 11 and a[11] is not None else ""
            
            # Find the actual points from approved_activities
            actual_points = 0
            for approval in approved_activities:
                if len(approval) > 2 and approval[2] == activity_id:  # activity_id field in approved table
                    actual_points = approval[6] if len(approval) > 6 and approval[6] is not None else 0  # points at index 6
                    break
            
            total_research_points += actual_points
            
            # Create a structured text entry for each activity
            activity_text = f"Activity ID {activity_id}: "
            if subcategory:
                activity_text += f"Category: {subcategory}. "
            if admin_research_type:
                activity_text += f"Admin Research Type: {admin_research_type}. "
            if deep_option:
                activity_text += f"Deep Option: {deep_option}. "
            if title:
                activity_text += f"Title: {title}. "
            if description:
                activity_text += f"Description: {description}. "
            activity_text += f"Points: {actual_points}. "
            
            if activity_text.strip():
                combined_texts.append(activity_text.strip())
        
        research_text = " | ".join(combined_texts)
        return research_text, total_research_points
        

    def concat_activities_grants(acts, approved_activities):
        # For grants: combine subcategory and include actual points from approved_activities and 7th index
        combined_texts = []
        total_grants_points = 0
        
        for a in acts:
            activity_id = a[0]
            subcategory = a[6] if len(a) > 6 and a[6] is not None else ""
            admin_research_type = a[7] if len(a) > 7 and a[7] is not None else ""  # 7th index
            title = a[10] if len(a) > 10 and a[10] is not None else ""
            description = a[11] if len(a) > 11 and a[11] is not None else ""
            
            # Find the actual points from approved_activities
            actual_points = 0
            for approval in approved_activities:
                if len(approval) > 2 and approval[2] == activity_id:  # activity_id field in approved table
                    actual_points = approval[6] if len(approval) > 6 and approval[6] is not None else 0  # points at index 6
                    break
            
            total_grants_points += actual_points
            
            # Create a structured text entry for each activity
            activity_text = f"Activity ID {activity_id}: "
            if subcategory:
                activity_text += f"Category: {subcategory}. "
            if admin_research_type:
                activity_text += f"Admin Research Type: {admin_research_type}. "
            if title:
                activity_text += f"Title: {title}. "
            if description:
                activity_text += f"Description: {description}. "
            activity_text += f"Points: {actual_points}. "
            
            if activity_text.strip():
                combined_texts.append(activity_text.strip())
        
        grants_text = " | ".join(combined_texts)
        return grants_text, total_grants_points

    def concat_activities_media(acts, approved_activities):
        # For media: combine subcategory and include actual points from approved_activities
        combined_texts = []
        total_media_points = 0
        
        for a in acts:
            activity_id = a[0]
            subcategory = a[6] if len(a) > 6 and a[6] is not None else ""
            title = a[10] if len(a) > 10 and a[10] is not None else ""
            description = a[11] if len(a) > 11 and a[11] is not None else ""
            
            # Find the actual points from approved_activities
            actual_points = 0
            for approval in approved_activities:
                if len(approval) > 2 and approval[2] == activity_id:  # activity_id field in approved table
                    actual_points = approval[6] if len(approval) > 6 and approval[6] is not None else 0  # points at index 6
                    break
            
            total_media_points += actual_points
            
            # Create a structured text entry for each activity
            activity_text = f"Activity ID {activity_id}: "
            if subcategory:
                activity_text += f"Category: {subcategory}. "
            if title:
                activity_text += f"Title: {title}. "
            if description:
                activity_text += f"Description: {description}. "
            activity_text += f"Points: {actual_points}. "
            
            if activity_text.strip():
                combined_texts.append(activity_text.strip())
        
        media_text = " | ".join(combined_texts)
        return media_text, total_media_points

    def concat_activities_policy(acts, approved_activities):
        # For policy: combine subcategory and include actual points from approved_activities
        combined_texts = []
        total_policy_points = 0
        
        for a in acts:
            activity_id = a[0]
            subcategory = a[6] if len(a) > 6 and a[6] is not None else ""
            title = a[10] if len(a) > 10 and a[10] is not None else ""
            description = a[11] if len(a) > 11 and a[11] is not None else ""
            
            # Find the actual points from approved_activities
            actual_points = 0
            for approval in approved_activities:
                if len(approval) > 2 and approval[2] == activity_id:  # activity_id field in approved table
                    actual_points = approval[6] if len(approval) > 6 and approval[6] is not None else 0  # points at index 6
                    break
            
            total_policy_points += actual_points
            
            # Create a structured text entry for each activity
            activity_text = f"Activity ID {activity_id}: "
            if subcategory:
                activity_text += f"Category: {subcategory}. "
            if title:
                activity_text += f"Title: {title}. "
            if description:
                activity_text += f"Description: {description}. "
            activity_text += f"Points: {actual_points}. "
            
            if activity_text.strip():
                combined_texts.append(activity_text.strip())
        
        policy_text = " | ".join(combined_texts)
        return policy_text, total_policy_points

    def concat_activities_other(acts):
        # For other categories: only subcategory (6)
        return " ".join([(a[6] if len(a) > 6 and a[6] is not None else "") for a in acts])

    # Use enhanced function for teaching, regular for others
    teaching_text = concat_activities_teaching(teaching_activities)
    research_text, research_total_points = concat_activities_research(research_activities, approved_activities)
    grants_text, grants_total_points = concat_activities_grants(grants_activities, approved_activities)
    media_text, media_total_points = concat_activities_media(media_activities, approved_activities)
    policy_text, policy_total_points = concat_activities_policy(policy_activities, approved_activities)
    
    print("Teaching text (enhanced):", teaching_text)
    print("Research text:", research_text)
    print("Grants text:", grants_text)
    print("Media text:", media_text)
    print("Policy text:", policy_text)
    
    conn.close()

    gtrmp_counts = {
        'teaching': len(teaching_activities),
        'research': len(research_activities),
        'grants': len(grants_activities),
        'media': len(media_activities),
        'policy': len(policy_activities),
    }
    
    return render_template(
        'GTRMP_dashboard.html',
        teaching_activities=teaching_activities,
        research_activities=research_activities,
        grants_activities=grants_activities,
        media_activities=media_activities,
        policy_activities=policy_activities,
        gtrmp_counts=gtrmp_counts,
        email=email,
        school=school,
        category=category,
        recent_titles=recent_titles,
        teaching_text=teaching_text,
        research_text=research_text,
        grants_text=grants_text,
        media_text=media_text,
        policy_text=policy_text,
        user=user,
        research_total_points=research_total_points,
        grants_total_points=grants_total_points,
        media_total_points=media_total_points,
        policy_total_points=policy_total_points,
        available_academic_years=available_years,
        current_academic_year=selected_academic_year,
        selected_academic_year=selected_academic_year
    )


@app.route('/api/goals', methods=['GET', 'POST', 'PUT'])
def user_goals_api():
    if 'email' not in session or 'school' not in session:
        return jsonify({'error': 'Not logged in'}), 401

    email = session['email']
    school = session['school']
    table_name = f"goals_{email.replace('@','_').replace('.','_')}_{school}"

    # Ensure table exists
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute(f'''
        CREATE TABLE IF NOT EXISTS {table_name} (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            area TEXT NOT NULL,
            target_score REAL NOT NULL,
            action_items TEXT NOT NULL
        )
    ''')
    conn.commit()

    if request.method == 'GET':
        cursor.execute(f"SELECT area, target_score, action_items FROM {table_name}")
        rows = cursor.fetchall()
        goals = {row[0]: {'targetScore': row[1], 'actionItems': row[2].split('|')} for row in rows}
        conn.close()
        return jsonify(goals)

    data = request.get_json()
    area = data.get('area')
    target_score = data.get('targetScore')
    action_items = '|'.join(data.get('actionItems', []))

    if request.method == 'POST':
        # Insert new goal
        cursor.execute(f"INSERT INTO {table_name} (area, target_score, action_items) VALUES (?, ?, ?)",
                       (area, target_score, action_items))
        conn.commit()
        conn.close()
        return jsonify({'success': True})

    if request.method == 'PUT':
        # Update existing goal
        cursor.execute(f"UPDATE {table_name} SET target_score=?, action_items=? WHERE area=?",
                       (target_score, action_items, area))
        conn.commit()
        conn.close()
        return jsonify({'success': True})

    conn.close()
    return jsonify({'error': 'Invalid method'}), 405

@app.route('/review_dash')
def review_dash():
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
    email = session['email']
    school = session['school']
    category = session.get('category') or session.get('dean_type')

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    if category == 'Dean':
        cursor.execute(f''' SELECT employee_id, ADname FROM deans WHERE email = ? AND school = ? ''', (email, school))
        row = cursor.fetchone()
    elif category == 'Vice Dean':
        cursor.execute(f''' SELECT employee_id, ADname FROM deans WHERE email = ? AND school = ? ''', (email, school))
        row = cursor.fetchone()
    elif category == 'teaching':
        cursor.execute(f''' SELECT employee_id, name FROM employees WHERE email = ? AND school = ? ''', (email, school))
        row = cursor.fetchone()

    conn.close()
    
    
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    # Get all self-assessment forms for this faculty
    # cursor.execute(f'SELECT overall_score, created_at FROM {review_table} WHERE employee_id = ?', (row[0],))
    # rows = cursor.fetchall()
    if row:
        employee_id = row[0]
        name = row[1]
        print(f"Fetching reviews for employee ID: {employee_id}, Name: {name}")
        review_table = f'faculty_reviewed_form_{name.replace(" ", "_").replace(".", "_")}_{employee_id}_{school}'
        try:
            cursor.execute(f'SELECT overall_score, created_at FROM {review_table} WHERE employee_id = ?', (employee_id,))
            rows = cursor.fetchall()
            # Process rows as needed
        except sqlite3.OperationalError as e:
            if "no such table" in str(e):
                # Table does not exist, return default scores
                rows = []
                # You can set other scores to 0 as needed
            else:
                raise e  # Raise other errors
    else:
        rows = []

    conn.close()

    df = pd.DataFrame(rows, columns=['overall_score', 'created_at'])
    df['created_at'] = pd.to_datetime(df['created_at'])

    # Weekly average (last 7 days)
    last_week = df[df['created_at'] >= pd.Timestamp.now() - pd.Timedelta(days=7)]
    weekly_avg_score = round(last_week['overall_score'].mean(), 1) if not last_week.empty else '--'

    # Monthly average (last 30 days)
    last_month = df[df['created_at'] >= pd.Timestamp.now() - pd.Timedelta(days=30)]
    monthly_avg_score = round(last_month['overall_score'].mean(), 1) if not last_month.empty else '--'

    # Forms submitted
    forms_submitted = len(df)

    return render_template(
        'Review_dashboard.html',
        email=email,
        school=school,
        category=category,
        weekly_avg_score=weekly_avg_score,
        monthly_avg_score=monthly_avg_score,
        forms_submitted=forms_submitted
    )

@app.route('/reviewer_dash')
def reviewer_dash():
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')

    email = session['email']
    school = session['school']
    category = session.get('category') or session.get('dean_type')

    # Get selected academic year from query parameter or use current year
    selected_academic_year = request.args.get('academic_year', get_current_academic_year())
    
    # Get available academic years
    available_years = get_available_academic_years_noParams()
    
    # Validate selected academic year
    if selected_academic_year not in available_years:
        selected_academic_year = get_current_academic_year()


    # Determine user type and role
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    # Check if user is a dean
    cursor.execute('SELECT dean_type FROM deans WHERE email = ? AND school = ?', (email, school))
    dean_result = cursor.fetchone()
    
    # Check if user is an employee
    cursor.execute('SELECT category FROM employees WHERE email = ? AND school = ?', (email, school))
    employee_result = cursor.fetchone()
    
    conn.close()
    
    user_type = None
    user_role = None
    
    if dean_result:
        user_type = 'dean'
        user_role = dean_result[0]  # 'Dean' or 'Vice Dean'
    elif employee_result:
        user_type = 'employee'
        user_role = employee_result[0]  # 'teaching' or 'non-teaching'
    table_name = f'reviewers_review_{email.replace("@", "_").replace(".", "_")}_{school}'

    connreviewer = sqlite3.connect('reviewer.db')
    cursorRv = connreviewer.cursor()

    try:
        # Fetch all faculty data from the table
        cursorRv.execute(f'''
            SELECT id, name, subjects, subjects_code, date_of_joining
            FROM {table_name}
        ''')
        faculty_data = cursorRv.fetchall()  # This returns a list of tuples

        # Optionally convert to a list of dictionaries (for easier template use)
        faculty_list = [
            {
                'id': row[0],
                'name': row[1],
                'subjects': row[2],
                'subjects_code': row[3],
                'date_of_joining': row[4],
                'dept': row[2],  # You can customize this
                'courses': row[3],  # Subjects code
                'last': row[4],     # date_of_joining as last date for simplicity
                'status': 'pending',
                'initials': ''.join([word[0] for word in row[1].split() if word[0].isalpha()]).upper()
            } for row in faculty_data
        ]

    except sqlite3.Error as e:
        faculty_list = []
        # flash(f'Error fetching data: {str(e)}', 'error')

    finally:
        connreviewer.close()

    return render_template(
        'Reviewer_dashboard.html',
        email=email,
        school=school,
        category=category,
        faculty_list=faculty_list,
        user_type=user_type,
        user_role=user_role,
        available_academic_years=available_years,
        current_academic_year=selected_academic_year,
        selected_academic_year=selected_academic_year
    )

@app.route('/get_teachers/<school>', methods=['GET'])
def get_teachers(school):
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    print(f"Fetching teachers for school: {school}")

    cursor.execute('SELECT name FROM employees WHERE school = ?', (school,))
    employee_teachers = [row[0] for row in cursor.fetchall()]
    print("Employees:", employee_teachers)

    cursor.execute('SELECT ADname FROM deans WHERE school = ?', (school,))
    dean_teachers = [row[0] for row in cursor.fetchall()]
    print("Deans:", dean_teachers)

    conn.close()

    all_teachers = employee_teachers + dean_teachers
    return jsonify({'teachers': all_teachers})

def clean_issn(issn):
    if pd.isna(issn):
        return ''
    return str(issn).strip().replace('\t', '')

def normalize_text(text):
    """Return a lowercase, trimmed string (empty string if NaN)."""
    return str(text).strip().lower() if pd.notna(text) else ''

def search_id_and_name_match(input_id, paper_name=None):
    # File configurations
    scopus_file = 'scopus_list.xlsx'
    scopus_sheets = ['Scopus Sources Mar. 2025', 'Accepted Titles Mar. 2025']
    abdc_file = 'ABDC.xlsx'
    abdc_sheet = '2022 JQL'
    abdc_header = 8
    
    journal_found_locations = []
    paper_found_locations = []
    matching_entries = []  # Entries where both ID and name match in same row
    
    # Check if files exist
    if not os.path.exists(scopus_file):
        return {'error': f'Scopus file not found: {scopus_file}'}
    
    if not os.path.exists(abdc_file):
        return {'error': f'ABDC file not found: {abdc_file}'}
    
    # Normalize paper name for comparison
    target_paper_name = normalize_text(paper_name) if paper_name else None
    
    # Search in Scopus file
    for sheet in scopus_sheets:
        try:
            print(f"Reading sheet: {sheet}")
            df = pd.read_excel(scopus_file, sheet_name=sheet, dtype=str)
            print(f"Sheet {sheet} loaded with {len(df)} rows")
            
            if sheet == 'Scopus Sources Mar. 2025':
                # Check for journal ID matches
                issn_matches = pd.Series([False] * len(df))
                for col in ['ISSN', 'EISSN']:
                    if col in df.columns:
                        col_matches = df[col].apply(clean_issn).eq(input_id)
                        issn_matches = issn_matches | col_matches
                        if col_matches.any():
                            journal_found_locations.append(f"{scopus_file} – Sheet: '{sheet}', Column: '{col}'")
                
                # Check for paper name matches
                title_matches = pd.Series([False] * len(df))
                if target_paper_name and 'Source Title' in df.columns:
                    title_matches = df['Source Title'].apply(normalize_text) == target_paper_name
                    if title_matches.any():
                        paper_found_locations.append(f"{scopus_file} – Sheet: '{sheet}', Column: 'Source Title'")
                
                # Check for entries where BOTH match in the same row
                if target_paper_name:
                    both_match = issn_matches & title_matches
                    if both_match.any():
                        matching_entries.append(f"{scopus_file} – Sheet: '{sheet}' (Journal ID and Paper Name match in same entry)")
                        
            else:  # Accepted Titles sheet
                # Check for journal ID matches
                issn_matches = pd.Series([False] * len(df))
                for col_name, label in [('Unnamed: 2', 'ISSN'), ('Unnamed: 3', 'EISSN')]:
                    if col_name in df.columns:
                        col_matches = df[col_name].apply(clean_issn).eq(input_id)
                        issn_matches = issn_matches | col_matches
                        if col_matches.any():
                            journal_found_locations.append(f"{scopus_file} – Sheet: '{sheet}', Column: '{label}'")
                
                # Check for paper name matches
                title_matches = pd.Series([False] * len(df))
                if target_paper_name and 'Accepted titles in the process of being added to Scopus' in df.columns:
                    title_matches = df['Accepted titles in the process of being added to Scopus'].apply(normalize_text) == target_paper_name
                    if title_matches.any():
                        paper_found_locations.append(f"{scopus_file} – Sheet: '{sheet}', Column: 'Accepted titles'")
                
                # Check for entries where BOTH match in the same row
                if target_paper_name:
                    both_match = issn_matches & title_matches
                    if both_match.any():
                        matching_entries.append(f"{scopus_file} – Sheet: '{sheet}' (Journal ID and Paper Name match in same entry)")
                        
        except Exception as e:
            print(f"Error reading sheet {sheet}: {str(e)}")
            return {'error': f'Error reading sheet {sheet}: {str(e)}'}
    
    # Search in ABDC file
    try:
        print("Reading ABDC file")
        df_abdc = pd.read_excel(abdc_file, sheet_name=abdc_sheet, dtype=str, header=abdc_header)
        print(f"ABDC file loaded with {len(df_abdc)} rows")
        
        # Check for journal ID matches
        issn_matches = pd.Series([False] * len(df_abdc))
        for col in ['ISSN', 'ISSN Online']:
            if col in df_abdc.columns:
                col_matches = df_abdc[col].apply(clean_issn).eq(input_id)
                issn_matches = issn_matches | col_matches
                if col_matches.any():
                    journal_found_locations.append(f"{abdc_file} – Sheet: '{abdc_sheet}', Column: '{col}'")
        
        # Check for paper name matches
        title_matches = pd.Series([False] * len(df_abdc))
        if target_paper_name and 'Journal Title' in df_abdc.columns:
            title_matches = df_abdc['Journal Title'].apply(normalize_text) == target_paper_name
            if title_matches.any():
                paper_found_locations.append(f"{abdc_file} – Sheet: '{abdc_sheet}', Column: 'paper Title'")
        
        # Check for entries where BOTH match in the same row
        if target_paper_name:
            both_match = issn_matches & title_matches
            if both_match.any():
                matching_entries.append(f"{abdc_file} – Sheet: '{abdc_sheet}' (Journal ID and Paper Name match in same entry)")
                    
    except Exception as e:
        print(f"Error reading ABDC file: {str(e)}")
        return {'error': f'Error reading ABDC file: {str(e)}'}
    
    # Determine verification status
    journal_found = bool(journal_found_locations)
    paper_found = bool(paper_found_locations) if target_paper_name else None
    both_match_same_entry = bool(matching_entries)
    
    return {
        'journal_found': journal_found,
        'journal_locations': journal_found_locations,
        'paper_found': paper_found,
        'paper_locations': paper_found_locations,
        'both_match_same_entry': both_match_same_entry,
        'matching_entries': matching_entries,
        'paper_name_searched': target_paper_name is not None
    }

@app.route('/verify', methods=['POST'])
def verify():
    try:
        print("Verify endpoint called")
        data = request.get_json()
        
        if not data:
            return jsonify({'found': False, 'error': 'No JSON data received'}), 400
            
        input_id = data.get('journal_id', '').strip()
        paper_name = data.get('paper_name', '').strip()
        
        print(f"Searching for Journal ID: {input_id}")
        print(f"Searching for Paper Name: {paper_name}")
        
        if not input_id:
            return jsonify({'found': False, 'error': 'No Journal ID provided'}), 400
        
        result = search_id_and_name_match(input_id, paper_name if paper_name else None)
        print("✅ Search complete:", result)
        
        if 'error' in result:
            return jsonify({'found': False, 'error': result['error']}), 500
            
        return jsonify(result)
        
    except Exception as e:
        print("❌ Error in verify endpoint:", str(e))
        return jsonify({'found': False, 'error': f'Server error: {str(e)}'}), 500

@app.route('/assign_reviewer/<string:email>/<string:school>/<string:category>', methods=['POST'])
def assign_reviewer(email, school, category):
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    # Update reviewer_status to 'Reviewer'
    if category == "Vice Dean":
        cursor.execute('UPDATE deans SET reviewer_status = ? WHERE email = ? AND school = ? AND dean_type = ?', ('Reviewer', email, school, category))
    elif category == "Dean":
        cursor.execute('UPDATE deans SET reviewer_status = ? WHERE email = ? AND school = ? AND dean_type = ?', ('Reviewer', email, school, category))
    elif category == "teaching":
        cursor.execute('UPDATE employees SET reviewer_status = ? WHERE email = ? AND school = ? AND category = ?', ('Reviewer', email, school, category))
    conn.commit()
    conn.close()
    flash('Reviewer assigned successfully!', 'success')
    return redirect(url_for('admin_dashboard'))

@app.route('/remove_reviewer/<string:email>/<string:school>/<string:category>', methods=['POST'])
def remove_reviewer(email, school, category):
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    # Update reviewer_status to 'Not a reviewer'
    if category == "Vice Dean":
        cursor.execute('UPDATE deans SET reviewer_status = ? WHERE email = ? AND school = ? AND dean_type = ?', ('Not a reviewer', email, school, category))
    elif category == "Dean":
        cursor.execute('UPDATE deans SET reviewer_status = ? WHERE email = ? AND school = ? AND dean_type = ?', ('Not a reviewer', email, school, category))
    elif category == "teaching":
        cursor.execute('UPDATE employees SET reviewer_status = ? WHERE email = ? AND school = ? AND category = ?', ('Not a reviewer', email, school, category))
    conn.commit()
    conn.close()
    flash('Reviewer status removed.', 'success')
    return redirect(url_for('admin_dashboard'))



@app.route('/api/schools')
def get_schools():
    """Get list of all schools"""
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    try:
        # Get unique schools from both employees and deans tables
        cursor.execute('SELECT DISTINCT school FROM employees UNION SELECT DISTINCT school FROM deans ORDER BY school')
        schools = [row[0] for row in cursor.fetchall()]
        return jsonify(schools)
    except Exception as e:
        return jsonify({'error': str(e)}), 500
    finally:
        conn.close()

@app.route('/api/faculty_by_school/<school>')
def get_faculty_by_school(school):
    """Get faculty members by school from both employees (teaching only) and deans tables, excluding current user"""
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    # Get current user's email from session
    current_user_email = session.get('email', '')
    
    try:
        faculty_list = []
        
        # Get teaching employees from the school (excluding current user)
        cursor.execute('''
            SELECT email, name, employee_id, category as position, school, date_of_joining 
            FROM employees 
            WHERE school = ? AND category = 'teaching' AND email != ?
            ORDER BY name
        ''', (school, current_user_email))
        
        for row in cursor.fetchall():
            faculty_list.append({
                'email': row[0],
                'name': row[1],
                'employee_id': row[2],
                'position': row[3],
                'school': row[4],
                'date_of_joining': row[5]
            })
        
        # Get deans from the school (excluding current user)
        cursor.execute('''
            SELECT email, ADname as name, employee_id, dean_type as position, school, date_of_joining 
            FROM deans 
            WHERE school = ? AND email != ?
            ORDER BY ADname
        ''', (school, current_user_email))
        
        for row in cursor.fetchall():
            faculty_list.append({
                'email': row[0],
                'name': row[1],
                'employee_id': row[2],
                'position': row[3],
                'school': row[4],
                'date_of_joining': row[5]
            })
        
        return jsonify(faculty_list)
    except Exception as e:
        return jsonify({'error': str(e)}), 500
    finally:
        conn.close()

@app.route('/api/subject_end_date/<email>/<school>/<subject>')
def get_subject_end_date(email, school, subject):
    """Get the end date for a specific subject from teaching_subjects table"""
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    try:
        # Parse subject to get subject_name and subject_code
        # Subject format: "Subject Name (SUBJECT_CODE)"
        import re
        match = re.match(r'^(.+?)\s*\(([^)]+)\)$', subject.strip())
        
        if match:
            subject_name = match.group(1).strip()
            subject_code = match.group(2).strip()
        else:
            # If parsing fails, treat the whole string as subject_name
            subject_name = subject.strip()
            subject_code = ''
        
        print(f"Searching for end date - Email: {email}, School: {school}, Subject: {subject}")
        print(f"Parsed - Subject Name: {subject_name}, Subject Code: {subject_code}")
        
        # Query the teaching_subjects table to get the end_date
        if subject_code:
            cursor.execute('''
                SELECT end_date FROM teaching_subjects 
                WHERE email = ? AND school = ? AND subject_code = ?
                ORDER BY created_at DESC 
                LIMIT 1
            ''', (email, school, subject_code))
        else:
            cursor.execute('''
                SELECT end_date FROM teaching_subjects 
                WHERE email = ? AND school = ? AND subject_name = ?
                ORDER BY created_at DESC 
                LIMIT 1
            ''', (email, school, subject_name))
        
        result = cursor.fetchone()
        print(f"Database query result: {result}")
        
        if result and result[0]:  # Check if result exists AND has a value
            print(f"Fetched end date for {subject_name} ({subject_code}): {result[0]}")
            return jsonify({
                'success': True,
                'end_date': result[0],
                'subject_name': subject_name,
                'subject_code': subject_code
            })
        else:
            print(f"No end date found for {subject_name} ({subject_code})")
            return jsonify({
                'success': False,
                'message': 'No end date found for this subject',
                'subject_name': subject_name,
                'subject_code': subject_code
            })
            
    except Exception as e:
        print(f"Error fetching subject end date: {e}")
        return jsonify({
            'success': False,
            'error': str(e)
        })
    finally:
        conn.close()

        
@app.route('/api/faculty_subjects/<email>/<school>')
def get_faculty_subjects(email, school):
    """Get subjects taught by a specific faculty member"""
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    try:
        # Get teaching position from employees/deans table
        cursor.execute('SELECT category FROM employees WHERE email = ? AND school = ?', (email, school))
        employee = cursor.fetchone()
        
        if employee:
            teaching_position = employee[0]
        else:
            cursor.execute('SELECT dean_type FROM deans WHERE email = ? AND school = ?', (email, school))
            dean = cursor.fetchone()
            teaching_position = dean[0] if dean else 'Unknown'
        
        # Get subjects for this faculty
        cursor.execute('''
            SELECT subject_name, subject_code 
            FROM teaching_subjects 
            WHERE email = ? AND school = ?
            ORDER BY subject_name
        ''', (email, school))
        
        subjects = cursor.fetchall()
        
        subject_list = [
            {
                'subject_name': subject[0],
                'subject_code': subject[1]
            }
            for subject in subjects
        ]
        
        return jsonify({
            'success': True,
            'subjects': subject_list,
            'teaching_position': teaching_position
        })
        
    except Exception as e:
        print(f"Error getting faculty subjects: {e}")
        return jsonify({
            'success': False,
            'error': str(e),
            'subjects': [],
            'teaching_position': 'Unknown'
        })
    finally:
        conn.close()

@app.route('/create_faculty_assessment', methods=['POST'])
def create_faculty_assessment():
    """Create a new faculty assessment entry for reviewer"""
    if 'email' not in session:
        return jsonify({'success': False, 'error': 'Not logged in'}), 401
    
    reviewer_email = session['email']
    reviewer_school = session['school']
    
    data = request.get_json()
    faculty_email = data.get('faculty_email')
    faculty_name = data.get('faculty_name')
    employee_id = data.get('employee_id')
    position = data.get('position')
    school = data.get('school')
    subject = data.get('subject')
    assessment_date = data.get('assessment_date')
    subject_name = ''
    subject_code = ''
    
    if not all([faculty_email, faculty_name, employee_id, position, school, subject, assessment_date]):
        return jsonify({'success': False, 'error': 'Missing required fields'}), 400
    
    # Prevent users from creating assessments for themselves
    if faculty_email == reviewer_email:
        return jsonify({'success': False, 'error': 'Cannot create assessment for yourself'}), 400
    
    match = re.match(r'^(.+?)\s*\(([^)]+)\)$', subject.strip())
    
    if match:
        subject_name = match.group(1).strip()
        subject_code = match.group(2).strip()
    else:
        subject_name = subject.strip()
        subject_code = subject.strip()

    # Get teaching position from teaching_subjects if available
    conn_subjects = sqlite3.connect('database.db')
    cursor_subjects = conn_subjects.cursor()
    try:
        cursor_subjects.execute('''
            SELECT position FROM teaching_subjects 
            WHERE email = ? AND school = ?
            LIMIT 1
        ''', (faculty_email, school))
        teaching_pos = cursor_subjects.fetchone()
        teaching_position = teaching_pos[0] if teaching_pos else position
    except:
        teaching_position = position
    finally:
        conn_subjects.close()
    
    try:
        conn = sqlite3.connect('reviewer.db')
        cursor = conn.cursor()
        
        # Table names for different entities
        reviewer_table = f'reviewers_review_{reviewer_email.replace("@", "_").replace(".", "_")}_{reviewer_school}'
        faculty_table = f'faculty_reviews_{faculty_email.replace("@", "_").replace(".", "_")}_{school}'
        school_table = f'school_reviews_{school.replace(" ", "_").replace("(", "").replace(")", "")}'
        
        # Create and populate reviewer's table (existing functionality)
        cursor.execute(f'''
            CREATE TABLE IF NOT EXISTS {reviewer_table} (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL,
                subject_name TEXT NOT NULL,
                subjects_code TEXT NOT NULL,
                Sub_end_date TEXT NOT NULL,
                faculty_email TEXT,
                employee_id TEXT,
                position TEXT,
                school TEXT,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        ''')
        
        # Check if this exact combination already exists in reviewer's table
        cursor.execute(f'''
            SELECT id FROM {reviewer_table} 
            WHERE faculty_email = ? AND subject_name = ? AND subjects_code = ?
        ''', (faculty_email, subject_name, subject_code))
        
        existing = cursor.fetchone()
        
        if existing:
            return jsonify({
                'success': False, 
                'error': f'Assessment for {faculty_name} with subject "{subject}" already exists'
            }), 400
        
        # Insert into reviewer's table
        cursor.execute(f'''
            INSERT INTO {reviewer_table} 
            (name, subject_name, subjects_code, Sub_end_date, faculty_email, employee_id, position, school) 
            VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        ''', (faculty_name, subject_name, subject_code, assessment_date, faculty_email, employee_id, teaching_position, school))
        
        # # Create and populate faculty's own review table
        # cursor.execute(f'''
        #     CREATE TABLE IF NOT EXISTS {faculty_table} (
        #         id INTEGER PRIMARY KEY AUTOINCREMENT,
        #         reviewer_email TEXT NOT NULL,
        #         reviewer_school TEXT NOT NULL,
        #         subject_name TEXT NOT NULL,
        #         subject_code TEXT NOT NULL,
        #         Sub_end_date TEXT NOT NULL,
        #         status TEXT DEFAULT 'Pending',
        #         created_at DATETIME DEFAULT CURRENT_TIMESTAMP
        #     )
        # ''')
        
        # # Insert into faculty's review table
        # cursor.execute(f'''
        #     INSERT OR IGNORE INTO {faculty_table} 
        #     (reviewer_email, reviewer_school, subject_name, subject_code, Sub_end_date) 
        #     VALUES ( ?, ?, ?, ?, ?)
        # ''', (reviewer_email, reviewer_school, subject_name, subject_code, assessment_date))
        
        # # Create and populate school-wide review table
        # cursor.execute(f'''
        #     CREATE TABLE IF NOT EXISTS {school_table} (
        #         id INTEGER PRIMARY KEY AUTOINCREMENT,
        #         faculty_name TEXT NOT NULL,
        #         faculty_email TEXT NOT NULL,
        #         faculty_employee_id TEXT NOT NULL,
        #         faculty_position TEXT NOT NULL,
        #         reviewer_email TEXT NOT NULL,
        #         reviewer_school TEXT NOT NULL,
        #         subject_name TEXT NOT NULL,
        #         subject_code TEXT NOT NULL,
        #         Sub_end_date TEXT NOT NULL,
        #         status TEXT DEFAULT 'Pending',
        #         created_at DATETIME DEFAULT CURRENT_TIMESTAMP
        #     )
        # ''')
        
        # # Insert into school review table
        # cursor.execute(f'''
        #     INSERT OR IGNORE INTO {school_table} 
        #     (faculty_name, faculty_email, faculty_employee_id, faculty_position, 
        #       reviewer_email, reviewer_school, subject_name, subject_code, Sub_end_date) 
        #     VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        # ''', (faculty_name, faculty_email, employee_id, teaching_position, 
        #        reviewer_email, reviewer_school, subject_name, subject_code, assessment_date))
        
        conn.commit()
        
        return jsonify({
            'success': True, 
            'message': f'Faculty assessment created for {faculty_name} - {subject}. Review entries created in multiple tables.'
        })
        
    except sqlite3.IntegrityError as e:
        return jsonify({
            'success': False, 
            'error': f'This subject assessment already exists for {faculty_name}'
        }), 400
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)}), 500
    finally:
        if 'conn' in locals():
            conn.close()

@app.route('/api/faculty_data')
def get_faculty_data():
    if 'email' not in session:
        return jsonify({'error': 'Not logged in'}), 401
    
    email = session['email']
    school = session['school']

    # Get academic year from query parameter
    academic_year = request.args.get('academic_year', get_current_academic_year())
    
    table_name = f'reviewers_review_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    connreviewer = sqlite3.connect('reviewer.db')
    cursorRv = connreviewer.cursor()
    
    try:
        # First check if table exists
        cursorRv.execute("""
            SELECT name FROM sqlite_master 
            WHERE type='table' AND name=?
        """, (table_name,))
        
        if not cursorRv.fetchone():
            # Table doesn't exist, return empty list
            return jsonify([])
        
        # Get faculty data with additional fields if available - ORDER BY to get newest first
        cursorRv.execute(f'''
            SELECT id, name, subject_name, subjects_code, Sub_end_date, 
                   faculty_email, employee_id, position, school, created_at
            FROM {table_name}
            ORDER BY created_at DESC, id DESC
        ''')
        faculty_data = cursorRv.fetchall()
        
        faculty_list = []
        
        for row in faculty_data:
            faculty_id = row[0]
            name = row[1] if row[1] else "Unknown"
            subjects = row[2] if row[2] else "Unknown Department"  # subject_name
            subjects_code = row[3] if row[3] else "No courses"      # subjects_code
            date_of_joining = row[4] if row[4] else "Unknown"       # Sub_end_date
            
            # Additional fields if available (from new structure)
            faculty_email = row[5] if len(row) > 5 and row[5] else ""
            employee_id = row[6] if len(row) > 6 and row[6] else ""
            position = row[7] if len(row) > 7 and row[7] else ""
            faculty_school = row[8] if len(row) > 8 and row[8] else school  # fallback to reviewer's school
            
            # Generate initials
            initials = ''.join([word[0] for word in name.split() if word and word[0].isalpha()]).upper()
            if not initials:
                initials = 'NA'
            
            # Check assessment completion status
            weekly_completed = check_weekly_assessment_completed(email, school, faculty_id)
            # monthly_completed = check_monthly_assessment_completed(email, school, faculty_id)
            print(f"Weekly completed: {weekly_completed},for faculty ID: {faculty_id}")
            # Determine overall status
            if weekly_completed:
                status = 'completed'
            elif weekly_completed:
                status = 'partially-completed'
            else:
                status = 'pending'
            
            faculty_list.append({
                'id': faculty_id,
                'name': name,
                'dept': subjects,
                'courses': subjects_code,
                'last': date_of_joining,
                'initials': initials,
                'weekly_completed': weekly_completed,
                'status': status,
                'faculty_email': faculty_email,
                'employee_id': employee_id,
                'position': position,
                'school': faculty_school
            })
          # Debug log
        return jsonify(faculty_list)
        
    except sqlite3.Error as e:
        print(f"Database error in get_faculty_data: {e}")
        return jsonify({'error': 'Database error'}), 500
    except Exception as e:
        print(f"Unexpected error in get_faculty_data: {e}")
        return jsonify({'error': 'Internal server error'}), 500
    finally:
        connreviewer.close()

@app.route('/create_faculty', methods=['POST'])
def create_faculty():
    """Legacy route - kept for backward compatibility"""
    if 'email' not in session:
        return jsonify({'success': False, 'error': 'Not authenticated'}), 401
    
    email = session['email']
    school = session['school']

    data = request.get_json()
    name = data.get('name')
    subjects = data.get('subjects')
    subjects_code = data.get('subjects_code')
    date = data.get('date')

    try:
        table_name = f'reviewers_review_{email.replace("@", "_").replace(".", "_")}_{school}'

        conn = sqlite3.connect('reviewer.db')
        cursor = conn.cursor()

        # Create table with enhanced structure
        cursor.execute(f'''
            CREATE TABLE IF NOT EXISTS {table_name} (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                faculty_email TEXT,
                name TEXT NOT NULL,
                employee_id TEXT,
                position TEXT,
                school TEXT,
                subjects TEXT NOT NULL,
                subjects_code TEXT,
                date_of_joining TEXT,
                assessment_date TEXT,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        ''')

        # Insert the data with default values for missing fields
        cursor.execute(f'''
            INSERT INTO {table_name} (
                faculty_email, name, employee_id, position, school,
                subjects, subjects_code, date_of_joining, assessment_date
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', ('', name, '', 'Faculty', school, subjects, subjects_code, date, date))

        conn.commit()
        conn.close()

        return jsonify({'success': True})

    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})

@app.route('/api/save_gtrmp_scores', methods=['POST'])
def api_save_gtrmp_scores():
    """API endpoint for saving GTRMP scores"""
    if 'email' not in session:
        return jsonify({'success': False, 'error': 'User not logged in'}), 401
    
    email = session['email']
    school = session['school']
    
    try:
        data = request.get_json()
        
        if not data:
            return jsonify({'success': False, 'error': 'No data provided'}), 400
        
        # Extract scores
        overall = data.get('overall')
        grants = data.get('grants')
        teaching = data.get('teaching')
        research = data.get('research')
        media = data.get('media')
        policy = data.get('policy')
        
        if not all([overall is not None, grants is not None, teaching is not None, 
                   research is not None, media is not None, policy is not None]):
            return jsonify({'success': False, 'error': 'Missing score values'}), 400
        
        # Create table name for GTRMP scores
        table_name = f'gtrmp_scores_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        
        # Create table if it doesn't exist
        cursor.execute(f'''
            CREATE TABLE IF NOT EXISTS {table_name} (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                email TEXT NOT NULL,
                school TEXT NOT NULL,
                overall_score REAL NOT NULL,
                grants_score REAL NOT NULL,
                teaching_score REAL NOT NULL,
                research_score REAL NOT NULL,
                media_score REAL NOT NULL,
                policy_score REAL NOT NULL,
                academic_year TEXT NOT NULL,
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
            )
        ''')
        
        # Get current academic year
        current_year = get_current_academic_year()
        
        # Check if record exists for current academic year
        cursor.execute(f'''
            SELECT id FROM {table_name} 
            WHERE email = ? AND school = ? AND academic_year = ?
        ''', (email, school, current_year))
        
        existing_record = cursor.fetchone()
        
        if existing_record:
            # Update existing record
            cursor.execute(f'''
                UPDATE {table_name} 
                SET overall_score = ?, grants_score = ?, teaching_score = ?, 
                    research_score = ?, media_score = ?, policy_score = ?, 
                    updated_at = CURRENT_TIMESTAMP
                WHERE email = ? AND school = ? AND academic_year = ?
            ''', (overall, grants, teaching, research, media, policy, 
                  email, school, current_year))
        else:
            # Insert new record
            cursor.execute(f'''
                INSERT INTO {table_name} 
                (email, school, overall_score, grants_score, teaching_score, 
                 research_score, media_score, policy_score, academic_year)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (email, school, overall, grants, teaching, research, 
                  media, policy, current_year))
        
        conn.commit()
        conn.close()
        
        return jsonify({'success': True, 'message': 'GTRMP scores saved successfully'})
        
    except Exception as e:
        print(f"Error saving GTRMP scores: {e}")
        return jsonify({'success': False, 'error': str(e)}), 500
    

# Add these routes after your existing routes
@app.route('/api/user_info')
def get_user_info():
    """Get current user information - teaching position always manual entry"""
    if 'email' not in session:
        return jsonify({'success': False, 'error': 'Not logged in'})
    
    email = session['email']
    school = session['school']
    category = session.get('category') or session.get('dean_type')
    
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    try:
        # First, check if user has previously saved data in teaching_subjects table
        cursor.execute('''
            SELECT DISTINCT name, employee_id, position 
            FROM teaching_subjects 
            WHERE email = ? AND school = ? 
            ORDER BY created_at DESC
            LIMIT 1
        ''', (email, school))
        
        existing_data = cursor.fetchone()
        
        # Also get current session/profile data as fallback for name and employee ID only
        session_name = None
        session_employee_id = None
        
        if category in ['Dean', 'Vice Dean']:
            cursor.execute('SELECT ADname FROM deans WHERE email = ? AND school = ?', (email, school))
            dean_data = cursor.fetchone()
            if dean_data:
                session_name = dean_data[0]
                
            # Try to get employee ID from deans table or employees table
            cursor.execute('SELECT employee_id FROM deans WHERE email = ? AND school = ?', (email, school))
            dean_emp_id = cursor.fetchone()
            if dean_emp_id and dean_emp_id[0]:
                session_employee_id = dean_emp_id[0]
            else:
                # Fallback to employees table
                cursor.execute('SELECT employee_id FROM employees WHERE email = ? AND school = ?', (email, school))
                emp_data = cursor.fetchone()
                if emp_data:
                    session_employee_id = emp_data[0]
        else:
            cursor.execute('SELECT name, employee_id FROM employees WHERE email = ? AND school = ?', (email, school))
            employee_data = cursor.fetchone()
            if employee_data:
                session_name = employee_data[0]
                session_employee_id = employee_data[1]
        
        response_data = {
            'success': True,
            'email': email,
            'school': school
        }
        
        # If we have existing teaching subjects data, provide name and employee ID
        if existing_data:
            response_data.update({
                'existing_name': existing_data[0],
                'existing_employee_id': existing_data[1],
                'existing_position': existing_data[2]  # Include for reference but will be editable
            })
        
        # Always include session data as fallback for name and employee ID only
        response_data.update({
            'session_name': session_name,
            'session_employee_id': session_employee_id,
            'session_position': None  # Never auto-fill from session
        })
        
        return jsonify(response_data)
        
    except Exception as e:
        return jsonify({'success': False, 'error': str(e)})
    finally:
        conn.close()

@app.route('/api/teaching_subjects', methods=['GET', 'POST'])
def handle_teaching_subjects():
    """Handle teaching subjects - GET to retrieve, POST to add"""
    if 'email' not in session:
        return jsonify({'success': False, 'error': 'Not logged in'}), 401
    
    email = session['email']
    school = session['school']
    
    # Create table if it doesn't exist
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    # Create/update teaching_subjects table with new columns
    cursor.execute('''
        CREATE TABLE IF NOT EXISTS teaching_subjects (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            email TEXT NOT NULL,
            school TEXT NOT NULL,
            name TEXT NOT NULL,
            employee_id TEXT NOT NULL,
            position TEXT NOT NULL,
            subject_name TEXT NOT NULL,
            subject_code TEXT NOT NULL,
            start_date TEXT NOT NULL,
            end_date TEXT NOT NULL,
            created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
            updated_at DATETIME DEFAULT CURRENT_TIMESTAMP
        )
    ''')
    
    if request.method == 'GET':
        try:
            cursor.execute('''
                SELECT id, subject_name, subject_code, start_date, end_date, created_at
                FROM teaching_subjects 
                WHERE email = ? AND school = ? 
                ORDER BY created_at DESC
            ''', (email, school))
            
            subjects = []
            for row in cursor.fetchall():
                subjects.append({
                    'id': row[0],
                    'subject_name': row[1],
                    'subject_code': row[2],
                    'start_date': row[3],
                    'end_date': row[4],
                    'created_at': row[5]
                })
            
            conn.close()
            return jsonify({'success': True, 'subjects': subjects})
            
        except Exception as e:
            conn.close()
            return jsonify({'success': False, 'error': str(e)}), 500
    
    elif request.method == 'POST':
        data = request.get_json()
        
        # Get all required fields including new date fields
        name = data.get('name', '').strip()
        employee_id = data.get('employee_id', '').strip()
        position = data.get('position', '').strip()
        subject_name = data.get('subject_name', '').strip()
        subject_code = data.get('subject_code', '').strip()
        start_date = data.get('start_date', '').strip()
        end_date = data.get('end_date', '').strip()
        
        # Validate all required fields
        if not all([name, employee_id, position, subject_name, subject_code, start_date, end_date]):
            conn.close()
            return jsonify({'success': False, 'error': 'All fields are required'}), 400
        
        # Validate date format and logic
        try:
            from datetime import datetime
            start_dt = datetime.strptime(start_date, '%Y-%m-%d')
            end_dt = datetime.strptime(end_date, '%Y-%m-%d')
            
            if end_dt <= start_dt:
                conn.close()
                return jsonify({'success': False, 'error': 'End date must be after start date'}), 400
                
        except ValueError:
            conn.close()
            return jsonify({'success': False, 'error': 'Invalid date format'}), 400
        
        try:
            # Check for duplicate subject code for the same user
            cursor.execute('''
                SELECT COUNT(*) FROM teaching_subjects 
                WHERE email = ? AND school = ? AND subject_code = ?
            ''', (email, school, subject_code))
            
            if cursor.fetchone()[0] > 0:
                conn.close()
                return jsonify({'success': False, 'error': 'Subject code already exists'}), 400
            
            # Insert new subject with all fields
            cursor.execute('''
                INSERT INTO teaching_subjects (
                    email, school, name, employee_id, position, 
                    subject_name, subject_code, start_date, end_date
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (email, school, name, employee_id, position, subject_name, subject_code, start_date, end_date))
            
            conn.commit()
            conn.close()
            
            return jsonify({'success': True, 'message': 'Subject added successfully'})
            
        except Exception as e:
            conn.close()
            return jsonify({'success': False, 'error': str(e)}), 500


@app.route('/api/teaching_subjects/<int:subject_id>', methods=['DELETE'])
def delete_teaching_subject(subject_id):
    """Delete a teaching subject and archive it in deleted_teaching_subjects"""
    if 'email' not in session:
        return jsonify({'success': False, 'error': 'Not logged in'}), 401

    email = session['email']
    school = session['school']

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    try:
        # Fetch the subject to be deleted
        cursor.execute('SELECT * FROM teaching_subjects WHERE id = ? AND email = ? AND school = ?', (subject_id, email, school))
        row = cursor.fetchone()
        if not row:
            return jsonify({'success': False, 'error': 'Subject not found'}), 404

        # Insert into deleted_teaching_subjects
        cursor.execute('''
            INSERT INTO deleted_teaching_subjects (
                original_id, email, school, name, employee_id, position, subject_name, subject_code, start_date, end_date
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (
            row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7], row[8], row[9]
        ))

        # Delete from teaching_subjects
        cursor.execute('DELETE FROM teaching_subjects WHERE id = ? AND email = ? AND school = ?', (subject_id, email, school))
        conn.commit()
        return jsonify({'success': True})
    except Exception as e:
        conn.rollback()
        return jsonify({'success': False, 'error': str(e)}), 500
    finally:
        conn.close()


@app.route('/reviewer/faculty/<int:faculty_id>')
def reviewer_faculty_detail(faculty_id):
    # Get current reviewer info from session
    if 'email' not in session or 'school' not in session:
        return redirect('/reviewer_dash')

    reviewer_email = session['email']
    reviewer_school = session['school']

    # Helper function to get faculty data by ID
    def get_faculty_by_id(faculty_id, reviewer_email, reviewer_school):
        table_name = f'reviewers_review_{reviewer_email.replace("@", "_").replace(".", "_")}_{reviewer_school}'
        connreviewer = sqlite3.connect('reviewer.db')
        cursorRv = connreviewer.cursor()
        try:
            cursorRv.execute(f'''
                SELECT id, name, subject_name, subjects_code, Sub_end_date, 
                    faculty_email, employee_id, position, school
                FROM {table_name}
                WHERE id = ?
            ''', (faculty_id,))
            faculty_data = cursorRv.fetchone()
            if faculty_data:
                # ...existing unpacking...
                faculty = {
                    'id': faculty_data[0],
                    'name': faculty_data[1],
                    'subject_name': faculty_data[2],
                    'subjects_code': faculty_data[3],
                    'Sub_end_date': faculty_data[4],
                    'faculty_email': faculty_data[5],
                    'employee_id': faculty_data[6],
                    'position': faculty_data[7],
                    'school': faculty_data[8],
                }
                # Add initials if not present
                name = faculty.get('name', '')
                if name:
                    initials = ''.join([part[0].upper() for part in name.split() if part])
                    faculty['initials'] = initials
                else:
                    faculty['initials'] = 'NA'
                return faculty
            return None
        except sqlite3.Error as e:
            print(f"Database error: {e}")
            return None
        finally:
            connreviewer.close()

    faculty = get_faculty_by_id(faculty_id, reviewer_email, reviewer_school)
    if not faculty:
        return "Faculty not found", 404

    # Render the detail page with faculty data
    return render_template(
        'faculty_detail_reviewer.html',
        faculty=faculty,
        reviewer_email=reviewer_email
    )

@app.route('/api/check_subject_status', methods=['GET'])
def check_subject_status():
    """Check if subject is deleted or end date has passed."""
    employee_id = request.args.get('employee_id')
    subject_code = request.args.get('subject_code')
    school = request.args.get('school')

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    # Check if subject is deleted
    cursor.execute('''
        SELECT * FROM deleted_teaching_subjects
        WHERE employee_id = ? AND subject_code = ? AND school = ?
    ''', (employee_id, subject_code, school))
    deleted = cursor.fetchone()

    # Check end date in teaching_subjects (if not deleted)
    cursor.execute('''
        SELECT end_date FROM teaching_subjects
        WHERE employee_id = ? AND subject_code = ? AND school = ?
    ''', (employee_id, subject_code, school))
    row = cursor.fetchone()
    conn.close()

    is_deleted = bool(deleted)
    end_date = row[0] if row else None
    is_ended = False
    if end_date:
        try:
            from datetime import datetime
            end_dt = datetime.strptime(end_date, '%Y-%m-%d')
            is_ended = datetime.now() > end_dt
        except Exception:
            pass

    return jsonify({
        'is_deleted': is_deleted,
        'is_ended': is_ended,
        'end_date': end_date
    })

@app.route('/api/faculty_reviewed_forms/<int:employee_id>')
def api_faculty_reviewed_forms(employee_id):
    academic_year = request.args.get('academic_year')
    subject_name = request.args.get('subject_name')
    subject_code = request.args.get('subject_code')

    # Build table name (adjust as needed)
    faculty_name = request.args.get('faculty_name', '')  # Or fetch from DB if needed
    department = request.args.get('department', '')      # Or fetch from DB if needed
    reviewer_school = session.get('school', '')
    faculty_table = f'faculty_reviewed_form_{faculty_name}_{employee_id}_{reviewer_school}'

    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    try:
        query = f'''
            SELECT created_at, overall_score, assessmentScore, engagementScore,
        teachingScore, industryScore, course_name, course_code, reviewer_email
            FROM {faculty_table}
            WHERE employee_id = ?
            ORDER BY created_at DESC
        '''
        cursor.execute(query, (employee_id,))
        rows = cursor.fetchall()
        result = []
        for row in rows:
            # Academic year filter (July–June)
            created_at = row[0]
            if created_at and academic_year:
                dt = datetime.strptime(created_at[:10], "%Y-%m-%d")
                start_year, end_year = map(int, academic_year.split('-'))
                academic_start = datetime(start_year, 7, 1)
                academic_end = datetime(end_year, 6, 30, 23, 59, 59)
                if not (academic_start <= dt <= academic_end):
                    continue
            # Use course_name and course_code for filtering
            if subject_name and row[6] and row[6].strip().lower() != subject_name.strip().lower():
                continue
            if subject_code and row[7] and row[7].strip().lower() != subject_code.strip().lower():
                continue
            result.append({
                "created_at": row[0],
                "overall_score": row[1],
                "assessment_score": row[2],
                "engagement_score": row[3],
                "teaching_score": row[4],
                "industry_score": row[5],
                'reviewer_email': row[8]
            })
        return jsonify(result)
    except Exception as e:
        print("Error fetching reviewed forms:", e)
        return jsonify([])
    finally:
        conn.close()

@app.route('/reviewer/assessment/weekly/<int:faculty_id>')
def weekly_assessment_form(faculty_id):
    """Display weekly assessment form"""
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
    
    reviewer_email = session['email']
    reviewer_school = session['school']
    
    # Get faculty data
    faculty = get_faculty_by_id(faculty_id, reviewer_email, reviewer_school)
    if not faculty:
        flash('Faculty member not found.', 'error')
        return redirect('/reviewer_dash')
    
    return render_template('weekly_assessment_form.html', faculty=faculty)

@app.route('/reviewer/assessment/monthly/<int:faculty_id>')
def monthly_assessment_form(faculty_id):
    """Display monthly assessment form"""
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
    
    reviewer_email = session['email']
    reviewer_school = session['school']
    
    # Get faculty data
    faculty = get_faculty_by_id(faculty_id, reviewer_email, reviewer_school)
    if not faculty:
        flash('Faculty member not found.', 'error')
        return redirect('/reviewer_dash')
    
    return render_template('monthly_assessment_form.html', faculty=faculty)

def get_faculty_by_id(faculty_id, reviewer_email, reviewer_school):
    """Helper function to get faculty data by ID"""
    table_name = f'reviewers_review_{reviewer_email.replace("@", "_").replace(".", "_")}_{reviewer_school}'
    
    connreviewer = sqlite3.connect('reviewer.db')
    cursorRv = connreviewer.cursor()
    
    try:
        cursorRv.execute(f'''
            SELECT id, name, subject_name, subjects_code, Sub_end_date, 
                   faculty_email, employee_id, position, school
            FROM {table_name}
            WHERE id = ?
        ''', (faculty_id,))
        
        faculty_data = cursorRv.fetchone()
        
        if faculty_data:
            return {
                'id': faculty_data[0],
                'name': faculty_data[1],
                'subject_name': faculty_data[2],
                'subjects_code': faculty_data[3],
                'Sub_end_date': faculty_data[4],
                'faculty_email': faculty_data[5],
                'employee_id': faculty_data[6],
                'position': faculty_data[7],
                'school': faculty_data[8]
            }
        return None
        
    except sqlite3.Error as e:
        print(f"Database error: {e}")
        return None
    finally:
        connreviewer.close()

@app.route('/api/weekly_assessments/<int:faculty_id>')
def get_weekly_assessments(faculty_id):
    """Get weekly assessments for a faculty member"""
    if 'email' not in session:
        return jsonify({'error': 'Not logged in'}), 401
    
    reviewer_email = session['email']
    reviewer_school = session['school']
    
    # Get reviewer name for table lookup
    conn_user = sqlite3.connect('database.db')
    cursor_user = conn_user.cursor()
    
    try:
        cursor_user.execute('SELECT name FROM employees WHERE email = ? AND school = ?', 
                           (reviewer_email, reviewer_school))
        reviewer_data = cursor_user.fetchone()
        
        if not reviewer_data:
            cursor_user.execute('SELECT ADname FROM deans WHERE email = ? AND school = ?', 
                               (reviewer_email, reviewer_school))
            reviewer_data = cursor_user.fetchone()
        
        reviewer_name = reviewer_data[0] if reviewer_data else reviewer_email.split('@')[0]
        
    except Exception as e:
        reviewer_name = reviewer_email.split('@')[0]
    finally:
        conn_user.close()
    
    # Clean names for table lookup
    clean_reviewer_name = reviewer_name.replace(' ', '_').replace('@', '_').replace('.', '_')
    clean_reviewer_school = reviewer_school.replace(' ', '_').replace('@', '_').replace('.', '_')
    
    table_name = f'weekly_assessments_reviewer_{reviewer_email.replace("@", "_").replace(".", "_")}_{clean_reviewer_school}'
    
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    try:
        # Check if table exists
        cursor.execute("""
            SELECT name FROM sqlite_master 
            WHERE type='table' AND name=?
        """, (table_name,))
        
        if not cursor.fetchone():
            return jsonify({})
        
        # Get all weekly assessments for this faculty by this reviewer
        cursor.execute(f'''
            SELECT assessment_week, overall_score, created_at, faculty_subject_code
            FROM {table_name}
            WHERE reviewer_email = ? AND reviewer_school = ? AND faculty_id = ?
            ORDER BY assessment_week DESC
        ''', (reviewer_email, reviewer_school, faculty_id))
        
        assessments = cursor.fetchall()
        
        # Group by month
        monthly_weeks = {}
        for assessment in assessments:
            week_date = assessment[0]
            score = assessment[1]
            subject_code = assessment[3] if len(assessment) > 3 else 'N/A'
            
            # Parse week date
            week_obj = datetime.strptime(week_date, '%Y-%m-%d')
            month_key = f"{week_obj.year}-{str(week_obj.month).zfill(2)}"
            
            if month_key not in monthly_weeks:
                monthly_weeks[month_key] = {}
            
            monthly_weeks[month_key][week_date] = {
                'date': week_date,
                'score': score,
                'completed': True,
                'subject_code': subject_code
            }
        
        return jsonify(monthly_weeks)
        
    except Exception as e:
        print(f"Error fetching weekly assessments: {e}")
        return jsonify({})
    finally:
        conn.close()

@app.route('/api/monthly_assessments/<int:faculty_id>')
def get_monthly_assessments(faculty_id):
    """Get monthly assessments for a faculty member"""
    if 'email' not in session:
        return jsonify({'error': 'Not logged in'}), 401
    
    reviewer_email = session['email']
    reviewer_school = session['school']
    
    # Get reviewer name for table lookup
    conn_user = sqlite3.connect('database.db')
    cursor_user = conn_user.cursor()
    
    try:
        cursor_user.execute('SELECT name FROM employees WHERE email = ? AND school = ?', 
                           (reviewer_email, reviewer_school))
        reviewer_data = cursor_user.fetchone()
        
        if not reviewer_data:
            cursor_user.execute('SELECT ADname FROM deans WHERE email = ? AND school = ?', 
                               (reviewer_email, reviewer_school))
            reviewer_data = cursor_user.fetchone()
        
        reviewer_name = reviewer_data[0] if reviewer_data else reviewer_email.split('@')[0]
        
    except Exception as e:
        reviewer_name = reviewer_email.split('@')[0]
    finally:
        conn_user.close()
    
    # Clean names for table lookup
    clean_reviewer_name = reviewer_name.replace(' ', '_').replace('@', '_').replace('.', '_')
    clean_reviewer_school = reviewer_school.replace(' ', '_').replace('@', '_').replace('.', '_')
    
    table_name = f'monthly_assessments_reviewer_{reviewer_email.replace("@", "_").replace(".", "_")}_{clean_reviewer_school}'
    
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    try:
        cursor.execute(f'''
            SELECT id, faculty_id, assessment_month, created_at
            FROM {table_name}
            WHERE faculty_id = ?
            ORDER BY assessment_month DESC
        ''', (faculty_id,))
        
        assessments = cursor.fetchall()
        
        # Organize by month
        monthly_data = {}
        for assessment in assessments:
            assessment_id, fac_id, month, created_at = assessment
            if month not in monthly_data:
                monthly_data[month] = {
                    'assessment_id': assessment_id,
                    'id': assessment_id,
                    'activity_id': assessment_id,
                    'faculty_id': fac_id,
                    'assessment_month': month,
                    'created_at': created_at
                }
        
        print(f"Returning {len(monthly_data)} monthly assessments for faculty {faculty_id}")
        return jsonify(monthly_data)

        # Check if table exists
        cursor.execute("""
            SELECT name FROM sqlite_master 
            WHERE type='table' AND name=?
        """, (table_name,))
        
        if not cursor.fetchone():
            return jsonify({})
        
        # Get all monthly assessments for this faculty by this reviewer
        cursor.execute(f'''
            SELECT assessment_month, total_performance_score, created_at, faculty_subject_code
            FROM {table_name}
            WHERE reviewer_email = ? AND reviewer_school = ? AND faculty_id = ?
            ORDER BY assessment_month DESC
        ''', (reviewer_email, reviewer_school, faculty_id))
        
        assessments = cursor.fetchall()
        
        # Group by month
        monthly_assessments = {}
        for assessment in assessments:
            month_date = assessment[0]
            score = assessment[1]
            subject_code = assessment[3] if len(assessment) > 3 else 'N/A'
            
            monthly_assessments[month_date] = {
                'date': month_date,
                'score': score,
                'completed': True,
                'subject_code': subject_code
            }
        
        return jsonify(monthly_data, monthly_assessments)
        
    except Exception as e:
        print(f"Error fetching monthly assessments: {e}")
        return jsonify({})
    finally:
        conn.close()

@app.route('/delete_faculty/<int:faculty_id>', methods=['POST'])
def delete_faculty(faculty_id):
    """Delete faculty and all their assessment data"""
    if 'email' not in session:
        return jsonify({'success': False, 'error': 'Not logged in'}), 401
    
    reviewer_email = session['email']
    reviewer_school = session['school']
    
    # Get faculty details before deletion for confirmation
    table_name = f'reviewers_review_{reviewer_email.replace("@", "_").replace(".", "_")}_{reviewer_school}'
    
    connreviewer = sqlite3.connect('reviewer.db')
    cursorRv = connreviewer.cursor()
    
    try:
        # Get faculty information
        cursorRv.execute(f'''
            SELECT name, subject_name, faculty_email
            FROM {table_name}
            WHERE id = ?
        ''', (faculty_id,))
        
        faculty = cursorRv.fetchone()
        
        if not faculty:
            return jsonify({'success': False, 'error': 'Faculty not found'}), 404
        
        faculty_name, subject_name, faculty_email = faculty
        
        # Delete from reviewers table
        cursorRv.execute(f'DELETE FROM {table_name} WHERE id = ?', (faculty_id,))
        
        # Clean email and names for table operations
        clean_faculty_email = faculty_email.replace("@", "_").replace(".", "_")
        clean_reviewer_school = reviewer_school.replace(' ', '_').replace('@', '_').replace('.', '_')
        clean_faculty_school = reviewer_school.replace(' ', '_').replace('@', '_').replace('.', '_')
        
        # Delete all assessment data
        assessment_tables = [
            f'weekly_assessments_reviewer_{reviewer_email.replace("@", "_").replace(".", "_")}_{clean_reviewer_school}',
            f'monthly_assessments_reviewer_{reviewer_email.replace("@", "_").replace(".", "_")}_{clean_reviewer_school}',
            f'weekly_assessments_faculty_{clean_faculty_email}_{clean_faculty_school}',
            f'monthly_assessments_faculty_{clean_faculty_email}_{clean_faculty_school}'
        ]
        
        deleted_assessments = 0
        for table in assessment_tables:
            try:
                # Count assessments before deletion
                cursorRv.execute(f'SELECT COUNT(*) FROM {table} WHERE faculty_id = ?', (faculty_id,))
                count = cursorRv.fetchone()[0]
                deleted_assessments += count
                
                # Delete assessments
                cursorRv.execute(f'DELETE FROM {table} WHERE faculty_id = ?', (faculty_id,))
            except sqlite3.OperationalError:
                # Table might not exist, continue
                pass
        
        connreviewer.commit()
        
        return jsonify({
            'success': True, 
            'message': f'Faculty "{faculty_name}" and {deleted_assessments} assessment records deleted successfully'
        })
        
    except Exception as e:
        connreviewer.rollback()
        print(f"Error deleting faculty: {e}")
        return jsonify({'success': False, 'error': str(e)}), 500
    finally:
        connreviewer.close()


@app.route('/api/reviewer_performance_data')
def get_reviewer_performance_data():
    """Get reviewer performance data filtered by academic year (single table version)"""
    if 'email' not in session:
        return jsonify({'error': 'Not authenticated'}), 401

    faculty_email = session['email']
    faculty_school = session['school']
    academic_year = request.args.get('academic_year', get_current_academic_year())

    # Parse academic year to get date range (July to June)
    try:
        start_year, end_year = academic_year.split('-')
        start_date = f"{start_year}-07-01"
        end_date = f"{end_year}-06-30"
    except Exception:
        return jsonify({'error': 'Invalid academic year format'}), 400

    # Get reviewer's employee ID and name
    conn_user = sqlite3.connect('database.db')
    cursor_user = conn_user.cursor()
    try:
        cursor_user.execute('SELECT employee_id, name FROM employees WHERE email = ? AND school = ?', (faculty_email, faculty_school))
        employee_result = cursor_user.fetchone()
        if not employee_result:
            cursor_user.execute('SELECT employee_id, ADname FROM deans WHERE email = ? AND school = ?', (faculty_email, faculty_school))
            employee_result = cursor_user.fetchone()
        employee_id = employee_result[0] if employee_result else 'Unknown'
        employee_name = employee_result[1] if employee_result else 'Unknown'
    except Exception:
        employee_id = 'Unknown'
        employee_name = 'Unknown'
    finally:
        conn_user.close()

    # Use only the faculty_reviewed_form table
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    try:
        table_name = f'faculty_reviewed_form_{employee_name.replace(" ", "_")}_{employee_id}_{faculty_school.replace(" ", "_")}'
        print("Using table:", table_name)
        cursor.execute(f'''
            SELECT overall_score, assessmentScore, engagementScore, teachingScore, industryScore
            FROM {table_name}
            WHERE date(created_at) >= ? AND date(created_at) <= ?
        ''', (start_date, end_date))
        rows = cursor.fetchall()
        print("rows", len(rows))
        count = len(rows)
        count = len(rows)
        if count == 0:
            return jsonify({
                'employee_id': employee_id,
                'assessment_score': 0,
                'student_engagement': 0,
                'teaching_score': 0,
                'industry_engagement': 0,
                'overall_score': 0,
                'academic_year': academic_year
            })
        overall_score = sum(r[0] or 0 for r in rows) / count
        assessment_score = sum(r[1] or 0 for r in rows) / count
        student_engagement = sum(r[2] or 0 for r in rows) / count
        teaching_score = sum(r[3] or 0 for r in rows) / count
        industry_engagement = sum(r[4] or 0 for r in rows) / count
        print("Calculated scores:", employee_id, overall_score, assessment_score, student_engagement, teaching_score, industry_engagement, flush=True)
        return jsonify({
            'employee_id': employee_id,
            'assessment_score': round(assessment_score, 1),
            'student_engagement': round(student_engagement, 1),
            'teaching_score': round(teaching_score, 1),
            'industry_engagement': round(industry_engagement, 1),
            'overall_score': round(overall_score, 1),
            'academic_year': academic_year
        })
    except Exception as e:
        return jsonify({'error': f'Error fetching data: {str(e)}'}), 500
    finally:
        conn.close()

@app.route('/api/reviewer_assessment_stats')
def get_reviewer_assessment_stats():
    """Get reviewer assessment statistics filtered by academic year"""
    if 'email' not in session:
        return jsonify({'error': 'Not authenticated'}), 401
    
    faculty_email = session['email']
    faculty_school = session['school']
    academic_year = request.args.get('academic_year', get_current_academic_year())
    
    # Parse academic year to get date range (July to June)
    try:
        start_year, end_year = academic_year.split('-')
        start_date = f"{start_year}-07-01"  # July 1st
        end_date = f"{end_year}-06-30"     # June 30th
    except:
        return jsonify({'error': 'Invalid academic year format'}), 400
    
    # Get reviewer's employee ID
    conn_user = sqlite3.connect('database.db')
    cursor_user = conn_user.cursor()
    
    try:
        cursor_user.execute('SELECT name, employee_id FROM employees WHERE email = ? AND school = ?', 
                           (faculty_email, faculty_school))
        employee_result = cursor_user.fetchone()
        
        if not employee_result:
            cursor_user.execute('SELECT ADname, employee_id FROM deans WHERE email = ? AND school = ?', 
                               (faculty_email, faculty_school))
            employee_result = cursor_user.fetchone()

        employee_id = employee_result[1] if employee_result else 'Unknown'
        employee_name = employee_result[0] if employee_result else 'Unknown'
        
    except Exception as e:
        employee_id = 'Unknown'
        employee_name = 'Unknown'
    finally:
        conn_user.close()
    
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    weekly_stats = {'total': 0, 'avg_score': 0}
    try:
        # Get weekly assessment statistics for the academic year
        weekly_table = f'faculty_reviewed_form_{employee_name.replace(" ", "_")}_{employee_id}_{faculty_school.replace(" ", "_")}'
        try:
            cursor.execute(f'''
                SELECT COUNT(*), AVG(overall_score)
                FROM {weekly_table}
                WHERE date(created_at) >= ? AND date(created_at) <= ?
            ''', (start_date, end_date))
            
            result = cursor.fetchone()
            if result and result[0]:
                weekly_stats['total'] = result[0]
                weekly_stats['avg_score'] = round(result[1], 1) if result[1] else 0
        except sqlite3.OperationalError:
            pass
        
        # Always return a JSON response
        return jsonify({
            'employee_id': employee_id,
            'weekly_stats': weekly_stats,
            'academic_year': academic_year
        })
        
    except Exception as e:
        return jsonify({'error': f'Error fetching assessment stats: {str(e)}'}), 500
    finally:
        conn.close()

@app.route('/api/subject_reviews')
def get_subject_reviews():
    """Get all subjects with their calculated performance metrics for the reviewer"""
    if 'email' not in session:
        return jsonify({'error': 'Not authenticated'}), 401
    
    faculty_email = session['email']
    faculty_school = session['school']
    
    academic_year = request.args.get('academic_year', get_current_academic_year())
    
    # Get reviewer's employee ID
    conn_user = sqlite3.connect('database.db')
    cursor_user = conn_user.cursor()
    
    try:
        cursor_user.execute('SELECT employee_id FROM employees WHERE email = ? AND school = ?', 
                           (faculty_email, faculty_school))
        employee_result = cursor_user.fetchone()
        
        if not employee_result:
            cursor_user.execute('SELECT employee_id FROM deans WHERE email = ? AND school = ?', 
                               (faculty_email, faculty_school))
            employee_result = cursor_user.fetchone()

        employee_id = employee_result[0] if employee_result else 'Unknown'
        
    except Exception as e:
        employee_id = 'Unknown'
    finally:
        conn_user.close()
    
    # Get all subjects from reviewers table
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    try:
        # Find the reviewer who assessed this faculty
        weekly_table = f'weekly_assessments_faculty_{faculty_email.replace("@", "_").replace(".", "_")}_{faculty_school}'
        monthly_table = f'monthly_assessments_faculty_{faculty_email.replace("@", "_").replace(".", "_")}_{faculty_school}'
        
        reviewer_email = None
        reviewer_school = None
        
        try:
            cursor.execute(f'SELECT reviewer_email, reviewer_school FROM {weekly_table} LIMIT 1')
            reviewer_data_weekly = cursor.fetchone()
            if reviewer_data_weekly:
                reviewer_email = reviewer_data_weekly[0]
                reviewer_school = reviewer_data_weekly[1]
        except sqlite3.OperationalError:
            pass
        
        if not reviewer_email:
            try:
                cursor.execute(f'SELECT reviewer_email, reviewer_school FROM {monthly_table} LIMIT 1')
                reviewer_data_monthly = cursor.fetchone()
                if reviewer_data_monthly:
                    reviewer_email = reviewer_data_monthly[0]
                    reviewer_school = reviewer_data_monthly[1]
            except sqlite3.OperationalError:
                pass
        
        if not reviewer_email:
            return jsonify({'subjects': [], 'employee_id': employee_id, 'message': 'No assessments found'})
        
        table_name = f'reviewers_review_{reviewer_email.replace("@", "_").replace(".", "_")}_{reviewer_school}'

        cursor.execute(f'''
            SELECT DISTINCT subject_name, subjects_code
            FROM {table_name}
            WHERE faculty_email = ?
            ORDER BY subject_name
        ''', (faculty_email,))
        
        subjects_data = cursor.fetchall()
        subjects = []
        
        for subject_name, subject_code in subjects_data:
            # Calculate performance metrics for this subject
            metrics = calculate_subject_performance_by_year(faculty_email, faculty_school, subject_name, subject_code, academic_year)
            
            subject_info = {
                'subject_name': subject_name,
                'subject_code': subject_code,
                'overall_score': metrics['overall_score'],
                'student_engagement': metrics['student_engagement'],
                'policy_compliance': metrics['policy_compliance'],
                'industry_engagement': metrics['industry_engagement'],
                'weekly_assessments': metrics['weekly_assessments'],
                'monthly_assessments': metrics['monthly_assessments'],
                'weekly_count': metrics['weekly_count'],
                'monthly_count': metrics['monthly_count'],
                'has_weekly': metrics['has_weekly'],
                'has_monthly': metrics['has_monthly']
            }
            
            subjects.append(subject_info)

        # Get available academic years for this user
        available_years = get_available_academic_years_for_user(faculty_email, faculty_school)
        
        return jsonify({'subjects': subjects, 
                        'employee_id': employee_id, 
                        'academic_year': academic_year,
                        'available_years': available_years})
        
    except Exception as e:
        return jsonify({'error': f'Error fetching subjects: {str(e)}'}), 500
    finally:
        conn.close()

@app.route('/api/subject_review_details')
def get_subject_review_details():
    """Get detailed review data for a specific subject"""
    if 'email' not in session:
        return jsonify({'error': 'Not authenticated'}), 401
    
    faculty_email = session['email']
    faculty_school = session['school']
    subject_code = request.args.get('subject_code')
    academic_year = request.args.get('academic_year', get_current_academic_year())
    
    if not subject_code:
        return jsonify({'error': 'Subject code is required'}), 400
    
    # Parse academic year to get date range
    try:
        start_year, end_year = academic_year.split('-')
        start_date = f"{start_year}-07-01"  # July 1st
        end_date = f"{end_year}-06-30"     # June 30th
    except:
        return jsonify({'error': 'Invalid academic year format'}), 400
    
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    try:
        reviews = []
        
        # Get weekly reviews for the academic year
        weekly_table = f'weekly_assessments_faculty_{faculty_email.replace("@", "_").replace(".", "_")}_{faculty_school}'
        try:
            cursor.execute(f'''
                SELECT assessment_week, policy_rating, engagement_rating, teaching_rating,
                       industry_rating, overall_score, strengths, improvement, recommendations, created_at
                FROM {weekly_table}
                WHERE faculty_subject_code = ?
                AND date(created_at) >= ? AND date(created_at) <= ?
                ORDER BY assessment_week DESC
            ''', (subject_code, start_date, end_date))
            
            weekly_data = cursor.fetchall()
            for row in weekly_data:
                reviews.append({
                    'type': 'weekly',
                    'assessment_week': row[0],
                    'week': row[0],
                    'policy_rating': row[1],
                    'engagement_rating': row[2],
                    'teaching_rating': row[3],
                    'industry_rating': row[4],
                    'overall_score': row[5],
                    'score': row[5],
                    'strengths': row[6],
                    'improvement': row[7],
                    'recommendations': row[8],
                    'created_at': row[9]
                })
        except sqlite3.OperationalError:
            pass
        
        # Get monthly reviews for the academic year
        monthly_table = f'monthly_assessments_faculty_{faculty_email.replace("@", "_").replace(".", "_")}_{faculty_school}'
        try:
            cursor.execute(f'''
                SELECT assessment_month, policy_compliance_score, engagement_facilitation_score,
                       teaching_effectiveness_score, industry_engagement_score, total_performance_score,
                       appreciated_aspect, suggested_improvement, created_at
                FROM {monthly_table}
                WHERE faculty_subject_code = ?
                AND date(created_at) >= ? AND date(created_at) <= ?
                ORDER BY assessment_month DESC
            ''', (subject_code, start_date, end_date))
            
            monthly_data = cursor.fetchall()
            for row in monthly_data:
                reviews.append({
                    'type': 'monthly',
                    'assessment_month': row[0],
                    'policy_compliance_score': row[1],
                    'engagement_facilitation_score': row[2],
                    'teaching_effectiveness_score': row[3],
                    'industry_engagement_score': row[4],
                    'total_performance_score': row[5],
                    'appreciated_aspect': row[6],
                    'suggested_improvement': row[7],
                    'created_at': row[8]
                })
        except sqlite3.OperationalError:
            pass
        
        return jsonify({
            'reviews': reviews,
            'subject_code': subject_code,
            'academic_year': academic_year,
            'period': f"July {start_year} - June {end_year}"
        })
        
    except Exception as e:
        return jsonify({'error': f'Error fetching subject details: {str(e)}'}), 500
    finally:
        conn.close()

def calculate_subject_performance_by_year(faculty_email, faculty_school, subject_name, subject_code, academic_year):
    """Calculate performance metrics for a specific subject filtered by academic year"""
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    metrics = {
        'overall_score': 0.0,
        'student_engagement': 0.0,
        'policy_compliance': 0.0,
        'industry_engagement': 0.0,
        'weekly_assessments': [],
        'monthly_assessments': [],
        'weekly_count': 0,
        'monthly_count': 0,
        'has_weekly': False,
        'has_monthly': False
    }
    
    # Parse academic year to get date range (July to June)
    try:
        start_year, end_year = academic_year.split('-')
        start_date = f"{start_year}-07-01"  # July 1st
        end_date = f"{end_year}-06-30"     # June 30th
    except:
        # If academic year parsing fails, return empty metrics
        conn.close()
        return metrics

    try:
        # Calculate from weekly assessments with academic year filter
        weekly_table = f'weekly_assessments_faculty_{faculty_email.replace("@", "_").replace(".", "_")}_{faculty_school}'
        
        try:
            cursor.execute(f'''
                SELECT assessment_week, policy_rating, engagement_rating, teaching_rating, 
                       industry_rating, overall_score, strengths, improvement, recommendations, created_at
                FROM {weekly_table}
                WHERE faculty_subject_code = ? 
                AND date(created_at) >= ? AND date(created_at) <= ?
                ORDER BY assessment_week DESC
            ''', (subject_code, start_date, end_date))
            
            weekly_data = cursor.fetchall()
            metrics['weekly_count'] = len(weekly_data)
            metrics['has_weekly'] = len(weekly_data) > 0
            
            for row in weekly_data:
                week_data = {
                    'date': row[0],
                    'policy_rating': row[1],
                    'engagement_rating': row[2],
                    'teaching_rating': row[3],
                    'industry_rating': row[4],
                    'overall_score': row[5],
                    'strengths': row[6],
                    'improvement': row[7],
                    'recommendations': row[8],
                    'created_at': row[9],
                    'academic_year': academic_year
                }
                metrics['weekly_assessments'].append(week_data)
            
            # Calculate weekly averages
            if weekly_data:
                avg_policy = sum(row[1] for row in weekly_data) / len(weekly_data)
                avg_engagement = sum(row[2] for row in weekly_data) / len(weekly_data)
                avg_teaching = sum(row[3] for row in weekly_data) / len(weekly_data)
                avg_industry = sum(row[4] for row in weekly_data) / len(weekly_data)
                avg_overall = sum(row[5] for row in weekly_data) / len(weekly_data)
                
                metrics['policy_compliance'] = round((avg_policy / 5) * 100, 1)
                metrics['student_engagement'] = round((avg_engagement / 5) * 100, 1)
                metrics['industry_engagement'] = round((avg_industry / 5) * 100, 1)
                metrics['overall_score'] = round(avg_overall, 1)
                
        except sqlite3.OperationalError:
            pass
        
        # Get monthly assessments with academic year filter
        monthly_table = f'monthly_assessments_faculty_{faculty_email.replace("@", "_").replace(".", "_")}_{faculty_school}'
        
        try:
            cursor.execute(f'''
                SELECT assessment_month, policy_compliance_score, engagement_facilitation_score,
                       teaching_effectiveness_score, industry_engagement_score, total_performance_score,
                       appreciated_aspect, suggested_improvement, created_at
                FROM {monthly_table}
                WHERE faculty_subject_code = ?
                AND date(created_at) >= ? AND date(created_at) <= ?
                ORDER BY assessment_month DESC
            ''', (subject_code, start_date, end_date))
            
            monthly_data = cursor.fetchall()
            metrics['monthly_count'] = len(monthly_data)
            metrics['has_monthly'] = len(monthly_data) > 0
            
            for row in monthly_data:
                month_data = {
                    'date': row[0],
                    'policy_compliance_score': row[1],
                    'engagement_facilitation_score': row[2],
                    'teaching_effectiveness_score': row[3],
                    'industry_engagement_score': row[4],
                    'total_performance_score': row[5],
                    'appreciated_aspect': row[6],
                    'suggested_improvement': row[7],
                    'created_at': row[8],
                    'academic_year': academic_year
                }
                metrics['monthly_assessments'].append(month_data)
            
            # If we have monthly data, use it for overall metrics (more comprehensive)
            if monthly_data:
                avg_policy = sum(row[1] for row in monthly_data if row[1] is not None) / len(monthly_data)
                avg_engagement = sum(row[2] for row in monthly_data if row[2] is not None) / len(monthly_data)
                avg_industry = sum(row[4] for row in monthly_data if row[4] is not None) / len(monthly_data)
                avg_total = sum(row[5] for row in monthly_data if row[5] is not None) / len(monthly_data)
                
                metrics['policy_compliance'] = round(avg_policy, 1)
                metrics['student_engagement'] = round(avg_engagement, 1)
                metrics['industry_engagement'] = round(avg_industry, 1)
                metrics['overall_score'] = round((avg_total / 400) * 100, 1)
                
        except sqlite3.OperationalError:
            pass
    
    except Exception as e:
        print(f"Error calculating subject performance by year: {e}")
    finally:
        conn.close()
    
    return metrics


@app.route('/faculty_reviwer_form/<int:faculty_id>')
def faculty_reviwer_form(faculty_id):
    # Get reviewer info from session
    if 'email' not in session or 'school' not in session:
        return redirect('/login')
    reviewer_email = session['email']
    reviewer_school = session['school']

    # Fetch faculty details by ID from reviewers_review table
    table_name = f'reviewers_review_{reviewer_email.replace("@", "_").replace(".", "_")}_{reviewer_school}'
    import sqlite3
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    cursor.execute(f'''
        SELECT id, name, subject_name, subjects_code, Sub_end_date, 
               faculty_email, employee_id, position, school
        FROM {table_name}
        WHERE id = ?
    ''', (faculty_id,))
    row = cursor.fetchone()
    conn.close()

    faculty = None
    if row:
        faculty = {
            'id': row[0],
            'name': row[1],
            'subject_name': row[2],
            'subjects_code': row[3],
            'Sub_end_date': row[4],
            'faculty_email': row[5],
            'employee_id': row[6],
            'position': row[7],
            'school': row[8]
        }

        # Check if assessment already exists by any reviewer for this week
        from datetime import datetime
        now = datetime.now()
        current_week = now.isocalendar()[1]
        current_year = now.year
        
        conn_check = sqlite3.connect('reviewer.db')
        cursor_check = conn_check.cursor()
        
        try:
            # Get all reviewer tables
            cursor_check.execute("""
                SELECT name FROM sqlite_master 
                WHERE type='table' AND name LIKE 'reviewer_reviewed_form_%'
            """)
            reviewer_tables = cursor_check.fetchall()
            
            for table_row in reviewer_tables:
                table_name_check = table_row[0]
                try:
                    cursor_check.execute(f"""
                        SELECT reviewer_email FROM {table_name_check} 
                        WHERE employee_id = ? AND course_code = ? AND week_number = ? AND year = ?
                    """, (faculty['employee_id'], faculty['subjects_code'], current_week, current_year))
                    
                    existing_assessment = cursor_check.fetchone()
                    if existing_assessment:
                        existing_reviewer = existing_assessment[0]
                        flash(f'Assessment for {faculty["name"]} - {faculty["subject_name"]} ({faculty["subjects_code"]}) has already been submitted this week by {existing_reviewer}. Please wait for next week.', 'error')
                        return redirect(f'/reviewer/faculty/{faculty_id}')
                        
                except sqlite3.OperationalError:
                    continue
                    
        except Exception as e:
            print(f"Error checking existing assessments: {e}")
        finally:
            conn_check.close()
            
    # Fetch all schools for dropdown (if needed)
    conn2 = sqlite3.connect('database.db')
    cursor2 = conn2.cursor()
    cursor2.execute('SELECT DISTINCT school FROM employees UNION SELECT DISTINCT school FROM deans')
    schools = [r[0] for r in cursor2.fetchall()]
    conn2.close()

    return render_template(
        'Faculty_reviewer_form.html',
        faculty=faculty,
        schools=schools
    )

@app.route('/submit_faculty_reviewer_form/<int:faculty_id>', methods=['POST'])
def submit_faculty_reviewer_form(faculty_id):
    if 'email' not in session or 'school' not in session:
        return "Not logged in", 401

    reviewer_email = session['email']
    reviewer_school = session['school']

    form = request.form

    # Extract all fields from the form (use getlist for checkboxes/multi-select)
    faculty_name = form.get('facultyName')
    employee_id = form.get('employeeId')
    department = form.get('department')
    course_code = form.get('courseCode')
    course_name = form.get('courseName')
    total_students = form.get('totalStudents')
    practice_based_percent = form.get('practiceBasedPercent')
    traditional_exam_percent = form.get('traditionalExamPercent')
    field_work_percent = form.get('fieldWorkPercent')
    classroom_percent = form.get('classroomPercent')
    assessment_components = ','.join(form.getlist('assessmentComponents'))
    avg_engagement = form.get('avgEngagement')
    weekly_attendance = form.get('weeklyAttendance')
    interventions = ','.join(form.getlist('interventions'))
    practice_based_learning = form.get('practiceBasedLearning')
    industry_integration = form.get('industryIntegration')
    critical_thinking = form.get('criticalThinking')
    student_consultations = form.get('studentConsultations')
    response_time = form.get('responseTime')
    feedback_timeliness = form.get('feedbackTimeliness')
    industry_visits = form.get('industryVisits')
    guest_lectures = form.get('guestLectures')
    real_projects = form.get('realProjects')
    industry_participation = form.get('industryParticipation')
    external_examiner = ','.join(form.getlist('externalExaminer'))
    quality_standards = ','.join(form.getlist('qualityStandards'))
    internal_pass_rate = form.get('internalPassRate')
    end_term_pass_rate = form.get('endTermPassRate')
    credit_progression = form.get('creditProgression')
    student_satisfaction = form.get('studentSatisfaction')
    industry_feedback = form.get('industryFeedback')
    improvements = ','.join(form.getlist('improvements'))
    action_plan = form.get('actionPlan')
    support_needed = ','.join(form.getlist('supportNeeded'))
    certification = form.get('certification')
    overall_score = form.get('overallScore')  # If you want to save the calculated score

    # --- Add extraction for new score fields ---
    assessmentScore = form.get('assessmentScore') 
    assessmentScore_out_of = 25
    engagementScore = form.get('engagementScore') 
    engagementScore_out_of = 30
    teachingScore = form.get('teachingScore') 
    teachingScore_out_of = 25
    industryScore = form.get('industryScore') 
    industryScore_out_of =  20
    qualityScore = form.get('qualityScore') 
    qualityScore_out_of = 100
    from datetime import datetime
    now_week = datetime.now()
    week_number = now_week.isocalendar()[1]
    year = now_week.year

    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

    # Table names
    reviewer_table = f'reviewer_reviewed_form_{reviewer_email.replace("@", "_").replace(".", "_")}_{reviewer_school}'
    faculty_table = f'faculty_reviewed_form_{faculty_name.replace(" ", "_")}_{employee_id}_{department.replace(" ", "_")}'

    import sqlite3
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()

    # Create tables if not exist (add all columns you want to save)
    cursor.execute(f'''
        CREATE TABLE IF NOT EXISTS {reviewer_table} (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            faculty_id INTEGER,
            faculty_name TEXT,
            employee_id TEXT,
            department TEXT,
            course_code TEXT,
            course_name TEXT,
            total_students INTEGER,
            practice_based_percent REAL,
            traditional_exam_percent REAL,
            field_work_percent REAL,
            classroom_percent REAL,
            assessment_components TEXT,
            avg_engagement REAL,
            weekly_attendance REAL,
            interventions TEXT,
            practice_based_learning INTEGER,
            industry_integration INTEGER,
            critical_thinking INTEGER,
            student_consultations INTEGER,
            response_time REAL,
            feedback_timeliness REAL,
            industry_visits INTEGER,
            guest_lectures INTEGER,
            real_projects INTEGER,
            industry_participation REAL,
            external_examiner TEXT,
            quality_standards TEXT,
            internal_pass_rate REAL,
            end_term_pass_rate REAL,
            credit_progression REAL,
            student_satisfaction TEXT,
            industry_feedback TEXT,
            improvements TEXT,
            action_plan TEXT,
            support_needed TEXT,
            certification TEXT,
            overall_score REAL,
            assessmentScore REAL,
            assessmentScore_out_of REAL,
            engagementScore REAL,
            engagementScore_out_of REAL,
            teachingScore REAL,
            teachingScore_out_of REAL,
            industryScore REAL,
            industryScore_out_of REAL,
            qualityScore REAL,
            qualityScore_out_of REAL,
            created_at TEXT,
            reviewer_email TEXT,
            week_number INTEGER,
            year INTEGER
        )
    ''')

    cursor.execute(f'''
        CREATE TABLE IF NOT EXISTS {faculty_table} (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            faculty_id INTEGER,
            faculty_name TEXT,
            employee_id TEXT,
            department TEXT,
            course_code TEXT,
            course_name TEXT,
            total_students INTEGER,
            practice_based_percent REAL,
            traditional_exam_percent REAL,
            field_work_percent REAL,
            classroom_percent REAL,
            assessment_components TEXT,
            avg_engagement REAL,
            weekly_attendance REAL,
            interventions TEXT,
            practice_based_learning INTEGER,
            industry_integration INTEGER,
            critical_thinking INTEGER,
            student_consultations INTEGER,
            response_time REAL,
            feedback_timeliness REAL,
            industry_visits INTEGER,
            guest_lectures INTEGER,
            real_projects INTEGER,
            industry_participation REAL,
            external_examiner TEXT,
            quality_standards TEXT,
            internal_pass_rate REAL,
            end_term_pass_rate REAL,
            credit_progression REAL,
            student_satisfaction TEXT,
            industry_feedback TEXT,
            improvements TEXT,
            action_plan TEXT,
            support_needed TEXT,
            certification TEXT,
            overall_score REAL,
            assessmentScore REAL,
            assessmentScore_out_of REAL,
            engagementScore REAL,
            engagementScore_out_of REAL,
            teachingScore REAL,
            teachingScore_out_of REAL,
            industryScore REAL,
            industryScore_out_of REAL,
            qualityScore REAL,
            qualityScore_out_of REAL,
            created_at TEXT,
            reviewer_email TEXT,
            week_number INTEGER,
            year INTEGER
        )
    ''')

    values = (
        faculty_id, faculty_name, employee_id, department, course_code, course_name, total_students,
        practice_based_percent, traditional_exam_percent, field_work_percent, classroom_percent,
        assessment_components, avg_engagement, weekly_attendance,
        interventions, practice_based_learning, industry_integration, critical_thinking,
        student_consultations, response_time, feedback_timeliness, industry_visits, guest_lectures,
        real_projects, industry_participation, external_examiner, quality_standards,
        internal_pass_rate, end_term_pass_rate, credit_progression, student_satisfaction,
        industry_feedback, improvements, action_plan, support_needed, certification, overall_score,
        assessmentScore, assessmentScore_out_of, engagementScore, engagementScore_out_of,
        teachingScore, teachingScore_out_of, industryScore, industryScore_out_of,
        qualityScore, qualityScore_out_of, now, reviewer_email, week_number, year
    )

    cursor.execute(f'''
        SELECT id FROM {reviewer_table}
        WHERE employee_id=? AND course_code=? AND week_number=? AND year=?
    ''', (employee_id, course_code, week_number, year))
    existing = cursor.fetchone()
    if existing:
        conn.close()
        flash('You have already submitted a review for this faculty and subject code for this week.', 'error')
        return redirect(url_for('faculty_reviwer_form', faculty_id=faculty_id))


    cursor.execute(f'''INSERT INTO {reviewer_table} VALUES (null,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)''', values)
    cursor.execute(f'''INSERT INTO {faculty_table} VALUES (null,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)''', values)

    conn.commit()
    conn.close()

    return redirect(url_for('reviewer_faculty_detail', faculty_id=faculty_id))

@app.route('/api/check_assessment_availability/<int:faculty_id>')
def check_assessment_availability(faculty_id):
    """
    Check if the reviewer has already completed the weekly assessment for this faculty for the current week.
    Returns: { "weekly_available": true/false }
    """
    if 'email' not in session or 'school' not in session:
        return jsonify({'error': 'Not logged in'}), 401

    reviewer_email = session['email']
    reviewer_school = session['school']

    # Fetch faculty details to get employee_id and course_code
    table_name = f'reviewers_review_{reviewer_email.replace("@", "_").replace(".", "_")}_{reviewer_school}'
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    cursor.execute(f'''
        SELECT employee_id, subjects_code
        FROM {table_name}
        WHERE id = ?
    ''', (faculty_id,))
    row = cursor.fetchone()
    if not row:
        conn.close()
        return jsonify({'error': 'Faculty not found'}), 404

    employee_id, course_code = row

    # Get current week number and year
    now = datetime.now()
    week_number = now.isocalendar()[1]
    year = now.year

    # Reviewer table for assessments
    reviewer_table = f'reviewer_reviewed_form_{reviewer_email.replace("@", "_").replace(".", "_")}_{reviewer_school}'

    # --- FIX: Check if table exists before querying ---
    cursor.execute("""
        SELECT name FROM sqlite_master WHERE type='table' AND name=?
    """, (reviewer_table,))
    table_exists = cursor.fetchone()
    if not table_exists:
        conn.close()
        # Table does not exist, so no assessment has been submitted yet
        return jsonify({'weekly_available': True})

    # Check if assessment exists for this week
    cursor.execute(f'''
        SELECT id FROM {reviewer_table}
        WHERE employee_id=? AND course_code=? AND week_number=? AND year=?
    ''', (employee_id, course_code, week_number, year))
    existing = cursor.fetchone()
    conn.close()

    return jsonify({
        'weekly_available': not bool(existing)
    })


@app.route('/api/check_cross_reviewer_assessment')
def check_cross_reviewer_assessment():
    """Check if any reviewer has already submitted assessment for this faculty-subject-week"""
    employee_id = request.args.get('employee_id')
    subject_code = request.args.get('subject_code')
    subject_name = request.args.get('subject_name')
    
    if not all([employee_id, subject_code]):
        return jsonify({'error': 'Missing required parameters'}), 400
    
    # Get current week
    from datetime import datetime
    now = datetime.now()
    current_week = now.isocalendar()[1]
    current_year = now.year
    
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    try:
        # Get all reviewer tables
        cursor.execute("""
            SELECT name FROM sqlite_master 
            WHERE type='table' AND name LIKE 'reviewer_reviewed_form_%'
        """)
        reviewer_tables = cursor.fetchall()
        
        for table_row in reviewer_tables:
            table_name = table_row[0]
            try:
                # Check if assessment exists for this faculty-subject-week
                cursor.execute(f"""
                    SELECT reviewer_email, created_at, overall_score, id, faculty_name, course_name, course_code
                    FROM {table_name} 
                    WHERE employee_id = ? AND course_code = ? AND week_number = ? AND year = ?
                    ORDER BY created_at DESC
                    LIMIT 1
                """, (employee_id, subject_code, current_week, current_year))
                
                existing_assessment = cursor.fetchone()
                if existing_assessment:
                    return jsonify({
                        'assessment_exists': True,
                        'reviewer_email': existing_assessment[0],
                        'submission_date': existing_assessment[1],
                        'overall_score': existing_assessment[2],
                        'assessment_id': existing_assessment[3],
                        'faculty_name': existing_assessment[4],
                        'course_name': existing_assessment[5],
                        'course_code': existing_assessment[6],
                        'week_number': current_week,
                        'year': current_year
                    })
                    
            except sqlite3.OperationalError:
                # Table might not have required columns, skip
                continue
        
        # No assessment found
        return jsonify({
            'assessment_exists': False,
            'week_number': current_week,
            'year': current_year
        })
        
    except Exception as e:
        print(f"Error checking cross-reviewer assessment: {e}")
        return jsonify({'error': 'Database error'}), 500
    finally:
        conn.close()

@app.route('/api/view_cross_reviewer_assessment/<int:assessment_id>')
def view_cross_reviewer_assessment(assessment_id):
    """View details of existing assessment by any reviewer"""
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    try:
        # Find the assessment across all reviewer tables
        cursor.execute("""
            SELECT name FROM sqlite_master 
            WHERE type='table' AND name LIKE 'reviewer_reviewed_form_%'
        """)
        reviewer_tables = cursor.fetchall()
        
        for table_row in reviewer_tables:
            table_name = table_row[0]
            try:
                cursor.execute(f"SELECT * FROM {table_name} WHERE id = ?", (assessment_id,))
                assessment_data = cursor.fetchone()
                
                if assessment_data:
                    # Get column names
                    cursor.execute(f"PRAGMA table_info({table_name})")
                    columns = [row[1] for row in cursor.fetchall()]
                    
                    # Create assessment dictionary
                    assessment = dict(zip(columns, assessment_data))
                    return jsonify(assessment)
                    
            except sqlite3.OperationalError:
                continue
        
        return jsonify({'error': 'Assessment not found'}), 404
        
    except Exception as e:
        print(f"Error viewing assessment: {e}")
        return jsonify({'error': 'Database error'}), 500
    finally:
        conn.close()


@app.route('/api/reviewer_form_details')
def api_reviewer_form_details():
    email = request.args.get('email')
    school = request.args.get('school')
    subject_name = request.args.get('subject_name', '').strip()
    subject_code = request.args.get('subject_code', '').strip()
    academic_year = request.args.get('academic_year', '').strip()
    month = request.args.get('month', '').strip()
    if not school:
        # Try to fetch school from employees or deans table
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        cursor.execute("SELECT school FROM employees WHERE email = ?", (email,))
        row = cursor.fetchone()
        if not row:
            cursor.execute("SELECT school FROM deans WHERE email = ?", (email,))
            row = cursor.fetchone()
        conn.close()
        if row:
            school = row[0]
        else:
            return "<p>Error: School not found for this reviewer.</p>"
    
    table_name = f'reviewer_reviewed_form_{email.replace("@", "_").replace(".", "_")}_{school}'
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    try:
        query = f"SELECT * FROM {table_name}"
        filters = []
        params = []

        # Academic year filter (assumes created_at is in 'YYYY-MM-DD ...' format)
        if academic_year:
            start_year, end_year = academic_year.split('-')
            start_date = f"{start_year}-07-01"
            end_date = f"{end_year}-06-30"
            filters.append("date(created_at) >= ? AND date(created_at) <= ?")
            params += [start_date, end_date]

        if subject_name:
            filters.append("course_name = ?")
            params.append(subject_name)
        if subject_code:
            filters.append("course_code = ?")
            params.append(subject_code)
        if month:
            filters.append("strftime('%m', created_at) = ?")
            params.append(month.zfill(2))

        if filters:
            query += " WHERE " + " AND ".join(filters)
        query += " ORDER BY created_at DESC"

        cursor.execute(query, params)
        rows = cursor.fetchall()
        col_names = [desc[0] for desc in cursor.description]
        conn.close()
        if not rows:
            return "<p>No form details found for this reviewer (form not submitted yet).</p>"

        # Build HTML for all forms
        html = '<div>'
        html += '<h3>Reviewer Assessment Details</h3>'
        for idx_row, row in enumerate(rows):
            html += f'<div class="assessment-card">'
            html += f'<div class="assessment-header"><b>Assessment #{idx_row+1}</b>'
            if 'created_at' in col_names:
                date_val = row[col_names.index('created_at')]
                html += f' <span class="assessment-date">{date_val}</span>'
            html += '</div>'
            html += '<div class="assessment-details-grid">'
            for idx, col in enumerate(col_names):
                if col in ['id', 'created_at']:
                    continue
                value = row[idx]
                html += f'''
                    <div class="detail-item">
                        <span class="detail-label">{col.replace("_", " ").title()}:</span>
                        <span class="detail-value">{value if value is not None else ""}</span>
                    </div>
                '''
            html += '</div></div>'
        html += '</div>'
        return html
    except Exception as e:
        print(f"Exception in reviewer_form_details: {e}")
        conn.close()
        return "<p>No form details found for this reviewer (form not submitted yet).</p>"

@app.route('/api/reviewed_user_form_details')
def api_reviewed_user_form_details():
    email = request.args.get('email')
    subject_name = request.args.get('subject_name', '').strip()
    subject_code = request.args.get('subject_code', '').strip()
    academic_year = request.args.get('academic_year', '').strip()
    month = request.args.get('month', '').strip()

    conn_main = sqlite3.connect('database.db')
    cursor_main = conn_main.cursor()
    cursor_main.execute("SELECT name, employee_id, school FROM employees WHERE email = ?", (email,))
    user = cursor_main.fetchone()
    if not user:
        cursor_main.execute("SELECT ADname, employee_id, school FROM deans WHERE email = ?", (email,))
        user = cursor_main.fetchone()
    conn_main.close()
    if not user:
        return "<p>No form details found for this reviewed user (user not found).</p>"

    faculty_name = user[0].replace(" ", "_")
    employee_id = user[1]
    school = user[2].replace(" ", "_") if user[2] else ""
    table_name = f'faculty_reviewed_form_{faculty_name}_{employee_id}_{school}'

    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    try:
        query = f"SELECT * FROM {table_name}"
        filters = []
        params = []

        # Academic year filter (assumes created_at is in 'YYYY-MM-DD ...' format)
        if academic_year:
            start_year, end_year = academic_year.split('-')
            start_date = f"{start_year}-07-01"
            end_date = f"{end_year}-06-30"
            filters.append("date(created_at) >= ? AND date(created_at) <= ?")
            params += [start_date, end_date]

        if subject_name:
            filters.append("course_name = ?")
            params.append(subject_name)
        if subject_code:
            filters.append("course_code = ?")
            params.append(subject_code)
        if month:
            filters.append("strftime('%m', created_at) = ?")
            params.append(month.zfill(2))

        if filters:
            query += " WHERE " + " AND ".join(filters)
        query += " ORDER BY created_at DESC"

        cursor.execute(query, params)
        rows = cursor.fetchall()
        col_names = [desc[0] for desc in cursor.description]
        conn.close()
        if not rows:
            return "<p>No form details found for this reviewed user (form not submitted yet).</p>"

        # Build HTML for all forms
        html = '<div>'
        html += '<h3>Reviewed User Assessment Details</h3>'
        for idx_row, row in enumerate(rows):
            html += f'<div class="assessment-card">'
            html += f'<div class="assessment-header"><b>Assessment #{idx_row+1}</b>'
            if 'created_at' in col_names:
                date_val = row[col_names.index('created_at')]
                html += f' <span class="assessment-date">{date_val}</span>'
            html += '</div>'
            html += '<div class="assessment-details-grid">'
            for idx, col in enumerate(col_names):
                if col in ['id', 'created_at']:
                    continue
                value = row[idx]
                html += f'''
                    <div class="detail-item">
                        <span class="detail-label">{col.replace("_", " ").title()}:</span>
                        <span class="detail-value">{value if value is not None else ""}</span>
                    </div>
                '''
            html += '</div></div>'
        html += '</div>'
        return html
    except Exception as e:
        print(f"Exception in reviewed_user_form_details: {e}")
        conn.close()
        return "<p>No form details found for this reviewed user (form not submitted yet).</p>"

@app.route('/api/reviewed_user_subjects')
def api_reviewed_user_subjects():
    email = request.args.get('email')
    conn_main = sqlite3.connect('database.db')
    cursor_main = conn_main.cursor()
    cursor_main.execute("SELECT name, employee_id, school FROM employees WHERE email = ?", (email,))
    user = cursor_main.fetchone()
    if not user:
        cursor_main.execute("SELECT ADname, employee_id, school FROM deans WHERE email = ?", (email,))
        user = cursor_main.fetchone()
    conn_main.close()
    if not user:
        return jsonify({'subjects': [], 'codes': [], 'subject_code_map': {}})

    faculty_name = user[0].replace(" ", "_")
    employee_id = user[1]
    school = user[2].replace(" ", "_") if user[2] else ""
    table_name = f'faculty_reviewed_form_{faculty_name}_{employee_id}_{school}'

    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    try:
        cursor.execute(f"SELECT DISTINCT course_name, course_code FROM {table_name}")
        rows = cursor.fetchall()
        subjects = sorted({row[0] for row in rows if row[0]})
        codes = sorted({row[1] for row in rows if row[1]})
        # Build subject_code_map
        subject_code_map = {}
        for subj, code in rows:
            if subj and code:
                subject_code_map.setdefault(subj, []).append(code)
        for subj in subject_code_map:
            subject_code_map[subj] = sorted(list(set(subject_code_map[subj])))
        return jsonify({'subjects': subjects, 'codes': codes, 'subject_code_map': subject_code_map})
    except Exception as e:
        print(f"Error fetching subjects/codes: {e}")
        return jsonify({'subjects': [], 'codes': [], 'subject_code_map': {}})
    finally:
        conn.close()


@app.route('/api/reviewer_subjects')
def api_reviewer_subjects():
    email = request.args.get('email')
    school = request.args.get('school')
    if not email or not school:
        return jsonify({'subjects': [], 'codes': [], 'subject_code_map': {}})

    table_name = f'reviewer_reviewed_form_{email.replace("@", "_").replace(".", "_")}_{school}'
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    try:
        cursor.execute(f"SELECT DISTINCT course_name, course_code FROM {table_name}")
        rows = cursor.fetchall()
        subjects = sorted(set(row[0] for row in rows if row[0]))
        codes = sorted(set(row[1] for row in rows if row[1]))
        # Build subject_code_map
        subject_code_map = {}
        for subj, code in rows:
            if subj and code:
                subject_code_map.setdefault(subj, []).append(code)
        # Remove duplicates in code lists
        for subj in subject_code_map:
            subject_code_map[subj] = sorted(list(set(subject_code_map[subj])))
        return jsonify({'subjects': subjects, 'codes': codes, 'subject_code_map': subject_code_map})
    except Exception as e:
        return jsonify({'subjects': [], 'codes': [], 'subject_code_map': {}})
    finally:
        conn.close()


@app.route('/admin/download_all_reviewers_zip')
def download_all_reviewers_zip():
    academic_year = request.args.get('academic_year')
    if not academic_year:
        flash('Please select an academic year.', 'error')
        return redirect(url_for('admin_dashboard'))

    memory_file = io.BytesIO()
    with zipfile.ZipFile(memory_file, 'w', zipfile.ZIP_DEFLATED) as zf:
        conn = sqlite3.connect('reviewer.db')
        cursor = conn.cursor()
        # Get all reviewer tables
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'reviewer_reviewed_form_%'")
        reviewer_tables = [row[0] for row in cursor.fetchall()]
        for table in reviewer_tables:
            # Get reviewer email and school from table name
            parts = table.split('_')
            if len(parts) < 5:
                continue
            email = parts[3].replace('_at_', '@').replace('_dot_', '.')
            school = parts[4]
            # Fetch all forms for this reviewer in the academic year
            try:
                cursor.execute(f"PRAGMA table_info({table})")
                columns = [col[1] for col in cursor.fetchall()]
                # Try to find academic_year or created_at column
                if 'academic_year' in columns:
                    cursor.execute(f"SELECT * FROM {table} WHERE academic_year = ?", (academic_year,))
                elif 'created_at' in columns:
                    # Filter by created_at date range
                    start_year, end_year = academic_year.split('-')
                    start_date = f"{start_year}-07-01"
                    end_date = f"{end_year}-06-30"
                    cursor.execute(f"SELECT * FROM {table} WHERE created_at BETWEEN ? AND ?", (start_date, end_date))
                else:
                    cursor.execute(f"SELECT * FROM {table}")
                rows = cursor.fetchall()
                if not rows:
                    continue
                # Write to CSV
                output = io.StringIO()
                writer = csv.writer(output)
                writer.writerow(columns)
                writer.writerows(rows)
                reviewer_file = f"{email}_{school}_forms_{academic_year}.csv"
                zf.writestr(reviewer_file, output.getvalue())
            except Exception as e:
                continue
        conn.close()
    memory_file.seek(0)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    return send_file(
        memory_file,
        as_attachment=True,
        download_name=f"reviewers_forms_{academic_year}_{timestamp}.zip",
        mimetype='application/zip'
    )

@app.route('/admin/download_all_reviewed_users_zip')
def download_all_reviewed_users_zip():
    academic_year = request.args.get('academic_year')
    school = request.args.get('school', 'All')

    memory_file = io.BytesIO()
    with zipfile.ZipFile(memory_file, 'w', zipfile.ZIP_DEFLATED) as zf:
        conn = sqlite3.connect('reviewer.db')
        cursor = conn.cursor()
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'faculty_reviewed_form_%'")
        tables = [row[0] for row in cursor.fetchall()]
        for table in tables:
            if school != 'All' and f"{school}" not in table and not table.endswith(f"_{school}"):
                continue
            cursor.execute(f"SELECT * FROM {table} WHERE year=?", (int(academic_year.split('-')[0]),))
            rows = cursor.fetchall()
            if not rows:
                continue
            columns = [desc[0] for desc in cursor.description]
            df = pd.DataFrame(rows, columns=columns)
            if 'course_name' not in df.columns or 'created_at' not in df.columns:
                continue

            # Group by subject name
            subject_groups = df.groupby('course_name')
            excel_bytes = io.BytesIO()
            with pd.ExcelWriter(excel_bytes, engine='openpyxl') as writer:
                for subject_name, subject_df in subject_groups:
                    # Create a new sheet for each subject (sheet name = subject name, max 31 chars)
                    safe_sheet_name = str(subject_name)[:31] if subject_name else "Unknown"
                    # Prepare a list of DataFrames and titles for each month
                    month_groups = subject_df.copy()
                    month_groups['Month'] = pd.to_datetime(month_groups['created_at']).dt.strftime('%B')
                    months = month_groups['Month'].unique()
                    # Write to the subject sheet
                    ws = None
                    for idx, month in enumerate(sorted(months, key=lambda m: pd.to_datetime(m, format='%B').month)):
                        month_df = month_groups[month_groups['Month'] == month].drop(columns=['Month'])
                        # Write header for the first month, else append below previous table
                        startrow = 0 if idx == 0 else ws.max_row + 2
                        # Write month title
                        month_title = f"{month}"
                        # Write the month title as a merged cell
                        month_df_to_write = month_df.copy()
                        month_df_to_write.reset_index(drop=True, inplace=True)
                        # Write the table
                        month_df_to_write.to_excel(writer, sheet_name=safe_sheet_name, startrow=startrow+1, index=False)
                        # Access the worksheet
                        ws = writer.sheets[safe_sheet_name]
                        # Merge cells for the month title
                        endcol = len(month_df_to_write.columns) - 1
                        ws.merge_cells(start_row=startrow+1, start_column=1, end_row=startrow+1, end_column=endcol+1)
                        ws.cell(row=startrow+1, column=1).value = month_title
                        ws.cell(row=startrow+1, column=1).font = ws.cell(row=startrow+1, column=1).font.copy(bold=True)
                        # Calculate and write month average (for 'overall_score' column if present)
                        if 'overall_score' in month_df_to_write.columns and not month_df_to_write.empty:
                            avg = month_df_to_write['overall_score'].astype(float).mean()
                            ws.cell(row=ws.max_row+1, column=1).value = f"Month Average: {avg:.2f}"
                            ws.cell(row=ws.max_row+1, column=1).font = ws.cell(row=ws.max_row+1, column=1).font.copy(bold=True)
            excel_bytes.seek(0)
            zf.writestr(f"{table}_reviewed.xlsx", excel_bytes.read())
        conn.close()
    memory_file.seek(0)
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    return send_file(
        memory_file,
        as_attachment=True,
        download_name=f"reviewed_users_forms_{academic_year}{school}{timestamp}.zip",
        mimetype='application/zip'
    )

def is_valid_woxsen_email(email):
    return email.lower().endswith('@woxsen.edu.in')

@app.route('/student_feedback_form', methods=['GET', 'POST'])
def student_feedback_form():
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    # Get all schools
    cursor.execute('SELECT DISTINCT school FROM employees UNION SELECT DISTINCT school FROM deans')
    schools = [row[0] for row in cursor.fetchall()]
    # Get all faculty (teaching employees and deans)
    cursor.execute('SELECT name, email, school FROM employees WHERE category="teaching"')
    employee_faculty = cursor.fetchall()
    cursor.execute('SELECT ADname, email, school FROM deans')
    dean_faculty = cursor.fetchall()
    faculty_list = [
        {'name': row[0], 'email': row[1], 'school': row[2]} for row in employee_faculty + dean_faculty
    ]
    # Get all subjects and codes from teaching_subjects
    cursor.execute('SELECT DISTINCT subject_name, subject_code FROM teaching_subjects')
    subjects = cursor.fetchall()
    conn.close()

    if request.method == 'POST':
        data = request.form
        student_email = data.get('student_email').strip().lower()
        if not is_valid_woxsen_email(student_email):
            return redirect(url_for('student_feedback_form', error='invalid_email'))
        student_id = data.get('student_id').strip()
        school = data.get('school')
        faculty_email = data.get('faculty_member')
        subject_name = data.get('faculty_subject')
        subject_code = data.get('subject_code')
        month = datetime.now().strftime('%Y-%m')
        # Check for duplicate submission (one per faculty/subject code/month)
        table_name = f"student_feedback_{student_email.replace('@','_').replace('.','_')}_{student_id}"
        conn = sqlite3.connect('StudentFeedback.db')
        cursor = conn.cursor()
        cursor.execute(f'''
            CREATE TABLE IF NOT EXISTS {table_name} (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                student_email TEXT,
                student_id TEXT,
                school TEXT,
                faculty_email TEXT,
                subject_name TEXT,
                subject_code TEXT,
                month TEXT,
                q1 TEXT, q2 TEXT, q3 TEXT, q4 TEXT, q5 TEXT, q6 TEXT, q7 TEXT, q8 TEXT, q9 TEXT, q10 TEXT,
                q11 TEXT, q12 TEXT, q13 TEXT, q14 TEXT,
                strengths TEXT, effective TEXT, challenges TEXT, assessment TEXT, methods TEXT,
                created_at TEXT
            )
        ''')
        cursor.execute(f'''
            SELECT 1 FROM {table_name}
            WHERE faculty_email=? AND subject_code=? AND month=?
        ''', (faculty_email, subject_code, month))
        if cursor.fetchone():
            conn.close()
            return redirect(url_for('student_feedback_form', duplicate=1))

        # Insert feedback
        cursor.execute(f'''
            INSERT INTO {table_name} (
                student_email, student_id, school, faculty_email, subject_name, subject_code, month,
                q1, q2, q3, q4, q5, q6, q7, q8, q9, q10, q11, q12, q13, q14,
                strengths, effective, challenges, assessment, methods, created_at
            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ''', (
            student_email, student_id, school, faculty_email, subject_name, subject_code, month,
            data.get('q1'), data.get('q2'), data.get('q3'), data.get('q4'), data.get('q5'),
            data.get('q6'), data.get('q7'), data.get('q8'), data.get('q9'), data.get('q10'),
            data.get('q11'), data.get('q12'), data.get('q13'), data.get('q14'),
            data.get('strengths'), data.get('effective'), data.get('challenges'),
            data.get('assessment'), data.get('methods'), datetime.now().strftime('%Y-%m-%d %H:%M:%S')
        ))
        conn.commit()
        conn.close()
        return redirect(url_for('student_feedback_form', success=1))

    return render_template(
        'Student_feedback_form.html',
        schools=schools,
        faculty_list=faculty_list,
        subjects=subjects
    )


@app.route('/admin/download_student_feedback_excel')
def download_student_feedback_excel():
    academic_year = request.args.get('academic_year')
    month = request.args.get('month', '')
    school = request.args.get('school', 'All')

    conn = sqlite3.connect('StudentFeedback.db')
    cursor = conn.cursor()
    cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'student_feedback_%'")
    tables = [row[0] for row in cursor.fetchall()]

    # Collect all feedback data
    all_feedback = []
    
    for table in tables:
        try:
            # Get all columns from the table
            cursor.execute(f"PRAGMA table_info({table})")
            columns_info = cursor.fetchall()
            column_names = [col[1] for col in columns_info]
            
            # Build the query with filters
            query = f"SELECT * FROM {table} WHERE 1=1"
            params = []
            
            if month:
                query += " AND strftime('%m', created_at) = ?"
                params.append(month.zfill(2))
            
            if school != 'All':
                query += " AND school = ?"
                params.append(school)
            
            # Add sorting by student_email
            query += " ORDER BY student_email ASC"
            
            cursor.execute(query, params)
            rows = cursor.fetchall()
            
            for row in rows:
                feedback_dict = dict(zip(column_names, row))
                all_feedback.append(feedback_dict)
                
        except Exception as e:
            print(f"Error processing table {table}: {e}")
            continue
    
    conn.close()

    if not all_feedback:
        flash('No feedback data found for the selected criteria.', 'error')
        return redirect(url_for('admin_dashboard'))

    # Create Excel workbook
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils.dataframe import dataframe_to_rows
    import pandas as pd
    
    wb = Workbook()
    # Remove default sheet
    wb.remove(wb.active)
    
    if school == 'All':
        # Group data by school and create separate sheets
        schools_data = {}
        for feedback in all_feedback:
            feedback_school = feedback.get('school', 'Unknown')
            if feedback_school not in schools_data:
                schools_data[feedback_school] = []
            schools_data[feedback_school].append(feedback)
        
        # Create a sheet for each school
        for school_name, school_feedback in schools_data.items():
            if school_feedback:  # Only create sheet if there's data
                create_feedback_sheet(wb, school_name, school_feedback)
    else:
        # Create single sheet for selected school
        school_feedback = [f for f in all_feedback if f.get('school') == school]
        if school_feedback:
            create_feedback_sheet(wb, school, school_feedback)
    
    # If no sheets were created, add a default sheet with message
    if len(wb.worksheets) == 0:
        ws = wb.create_sheet("No Data")
        ws['A1'] = "No data found for the selected criteria"
        ws['A1'].font = Font(bold=True)
    
    # Save to memory
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    filename = f"StudentFeedback_{academic_year}_{month or 'AllMonths'}_{school}_{timestamp}.xlsx"
    
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

def create_feedback_sheet(workbook, sheet_name, feedback_data):
    """Helper function to create a sheet with feedback data"""
    from openpyxl.styles import Font, PatternFill, Alignment
    import pandas as pd
    
    # Create DataFrame and sort by student_email
    df = pd.DataFrame(feedback_data)
    if 'student_email' in df.columns:
        df = df.sort_values('student_email')
    
    if 'id' in df.columns:
        df = df.drop('id', axis=1)
        
    # Create worksheet
    ws = workbook.create_sheet(sheet_name)
    
    # Define header style
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    
    # Add headers
    if not df.empty:
        headers = list(df.columns)
        for col_num, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num, value=header)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_alignment
        
        # Add data rows
        for row_num, (_, row_data) in enumerate(df.iterrows(), 2):
            for col_num, value in enumerate(row_data, 1):
                ws.cell(row=row_num, column=col_num, value=value)
        
        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)  # Cap at 50 characters
            ws.column_dimensions[column_letter].width = adjusted_width
    else:
        # If no data, add a message
        ws['A1'] = f"No feedback data found for {sheet_name}"
        ws['A1'].font = Font(bold=True)

def get_available_academic_years_from_current():
    """Return academic years from current down to 2025-2026."""
    now = datetime.now()
    start_year = now.year if now.month >= 7 else now.year - 1
    years = []
    for y in range(start_year, 2025 - 1, -1):
        years.append(f"{y}-{y+1}")
    return years

@app.route('/api/check_self_assessment_submission', methods=['GET'])
def check_self_assessment_submission():
    """Check if self-assessment form is already submitted for current week"""
    if 'email' not in session or 'school' not in session:
        return jsonify({'error': 'Not logged in'}), 401
    
    email = session['email']
    school = session['school']
    subject_code = request.args.get('subject_code')
    subject_name = request.args.get('subject_name', '')  # Add subject name parameter
    
    if not subject_code:
        return jsonify({'submitted': False})
    
    # Get current week number and year
    from datetime import datetime
    now = datetime.now()
    week_number = now.isocalendar()[1]
    year = now.year
    
    # Table name for self-assessment forms
    sanitized_email = email.replace("@", "_").replace(".", "_")
    sanitized_school = school.replace(" ", "_")
    table_name = f'Self_assessment_form{sanitized_email}_{sanitized_school}'
    
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    try:
        # Check if table exists
        cursor.execute("""
            SELECT name FROM sqlite_master WHERE type='table' AND name=?
        """, (table_name,))
        table_exists = cursor.fetchone()
        
        if not table_exists:
            return jsonify({'submitted': False, 'week_number': week_number, 'year': year})
        
        # Check if form already submitted for this subject, week, and year
        # Also get the submission date and course name
        cursor.execute(f'''
            SELECT id, course_name, created_at FROM "{table_name}"
            WHERE course_code = ? AND week_number = ? AND year = ?
            ORDER BY created_at DESC
            LIMIT 1
        ''', (subject_code, week_number, year))
        
        existing = cursor.fetchone()
        
        if existing:
            submission_id, submitted_course_name, created_at = existing
            
            # Format the submission date
            try:
                from datetime import datetime
                if created_at:
                    # Parse the datetime string
                    submission_date = datetime.fromisoformat(created_at.replace('Z', '+00:00'))
                    formatted_date = submission_date.strftime('%B %d, %Y at %I:%M %p')
                else:
                    formatted_date = "Unknown date"
            except:
                formatted_date = "Unknown date"
            
            return jsonify({
                'submitted': True,
                'week_number': week_number,
                'year': year,
                'subject_code': subject_code,
                'subject_name': subject_name or submitted_course_name,
                'submitted_course_name': submitted_course_name,
                'submission_date': formatted_date,
                'raw_date': created_at
            })
        else:
            return jsonify({
                'submitted': False,
                'week_number': week_number,
                'year': year,
                'subject_code': subject_code,
                'subject_name': subject_name
            })
        
    except Exception as e:
        print(f"Error checking self-assessment submission: {e}")
        return jsonify({'submitted': False, 'week_number': week_number, 'year': year})
    finally:
        conn.close()

@app.route('/api/self_assessment_dashboard/<faculty_id>')
def self_assessment_dashboard(faculty_id):
    if 'email' not in session or 'school' not in session:
        return redirect('/login')
    email = session['email']
    school = session['school']
    category = session.get('category') or session.get('dean_type')
    academic_year = request.args.get('academic_year', None)
    month = request.args.get('month', None)
    available_years = get_available_academic_years_from_current()
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute(f''' SELECT * FROM teaching_subjects WHERE employee_id = ? AND email = ? AND school = ? ''', (faculty_id, email, school))
    row = cursor.fetchone()

    faculty = None
    if row:
        faculty = {
            'id': row[0],
            'name': row[3],
            'subject_name': row[6],
            'subjects_code': row[7],
            'Sub_end_date': row[9],
            'employee_id': row[4],
            'position': row[5]
        }

    cursor.execute('SELECT DISTINCT school FROM employees UNION SELECT DISTINCT school FROM deans')
    schools = [r[0] for r in cursor.fetchall()]

    conn.close()

    review_table = f'Self_assessment_form{email.replace("@", "_").replace(".", "_")}_{school}'

    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()

    try:
        cursor.execute(f'''SELECT assessmentScore, engagementScore, teachingScore, industryScore, overall_score, created_at FROM {review_table} WHERE faculty_id = ?''', (faculty_id,))
        rows = cursor.fetchall()
        import pandas as pd
        df = pd.DataFrame(rows, columns=['assessmentScore', 'engagementScore', 'teachingScore', 'industryScore', 'overall_score', 'created_at'])
        df['created_at'] = pd.to_datetime(df['created_at'])

        # Filter by academic year (July to June)
        if academic_year:
            start_year, end_year = academic_year.split('-')
            start_date = pd.Timestamp(f"{start_year}-07-01")
            end_date = pd.Timestamp(f"{end_year}-06-30")
            df = df[(df['created_at'] >= start_date) & (df['created_at'] <= end_date)]

        # Filter by month if provided
        if month and month != "All Months":
            df = df[df['created_at'].dt.strftime('%B') == month]

        # Use latest entry for dashboard (or use mean for average)
        if not df.empty:
            assessmentScore = round(df['assessmentScore'].iloc[-1], 1) if pd.notna(df['assessmentScore'].iloc[-1]) else '--'
            engagementScore = round(df['engagementScore'].iloc[-1], 1) if pd.notna(df['engagementScore'].iloc[-1]) else '--'
            teachingScore = round(df['teachingScore'].iloc[-1], 1) if pd.notna(df['teachingScore'].iloc[-1]) else '--'
            industryScore = round(df['industryScore'].iloc[-1], 1) if pd.notna(df['industryScore'].iloc[-1]) else '--'
            overall_score = round(df['overall_score'].iloc[-1], 1) if pd.notna(df['overall_score'].iloc[-1]) else '--'
            avg_score = round(df['overall_score'].mean(), 1)
        else:
            assessmentScore = engagementScore = teachingScore = industryScore = overall_score = avg_score = '--'

        forms_submitted = len(df)
    except sqlite3.OperationalError:
        conn.close()
        message = "No self-assessment data found for this faculty. Please submit a self-assessment form first."
        return render_template(
            'Self_Assesment_dashboard.html',
            faculty=faculty,
            email=email,
            schools=schools,
            category=category,
            message=message,
            assessmentScore='--',
            engagementScore='--',
            teachingScore='--',
            industryScore='--',
            overall_score='--',
            forms_submitted=0,
            avg_score='--',
        )
    conn.close()

    if not faculty:
        message = "Please fill the Ongoing Subjects before accessing Self Assessment."
        return render_template(
            'Self_Assesment_dashboard.html',
            faculty=None,
            email=email,
            schools=schools,
            category=category,
            message=message
        )

    available_months = sorted({pd.to_datetime(row[5]).strftime('%B') for row in rows if row[5]})

    return render_template(
        'Self_Assesment_dashboard.html',
        faculty=faculty,
        email=email,
        schools=schools,
        category=category,
        assessmentScore=assessmentScore,
        engagementScore=engagementScore,
        teachingScore=teachingScore,
        industryScore=industryScore,
        overall_score=overall_score,
        forms_submitted=forms_submitted,
        avg_score=avg_score,
        available_years=available_years,
        available_months=available_months,
        selected_year=academic_year,
        selected_month=month,
    )

@app.route('/self_assessment_form/<faculty_id>')
def self_assessment_form(faculty_id):
    if 'email' not in session or 'school' not in session:
        return redirect('/login')
    print(f"Accessing self assessment form for faculty_id: {faculty_id}")
    email = session['email']
    school = session['school']
    category = session.get('category') or session.get('dean_type')

    import sqlite3
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute(f''' SELECT * FROM teaching_subjects WHERE employee_id = ? AND email = ? AND school = ? ''', (faculty_id, email, school))
    row = cursor.fetchone()

    faculty = None
    if row:
        faculty = {
            'id': row[0],
            'name': row[3],
            'subject_name': row[6],
            'subjects_code': row[7],
            'Sub_end_date': row[9],
            'employee_id': row[4],
            'position': row[5],
            'school': row[2],
            'email': row[1]
        }

    cursor.execute('SELECT DISTINCT school FROM employees UNION SELECT DISTINCT school FROM deans')
    schools = [r[0] for r in cursor.fetchall()]

    conn.close()

    if not faculty:
        message = "Please fill the Ongoing Subjects before accessing Self Assessment."
        return render_template(
            'Self_Assessment_Form.html',
            faculty=None,
            email=email,
            school=school,
            schools=schools,
            category=category,
            message=message
        )
    return render_template('Self_Assessment_Form.html', faculty_id=faculty_id, 
            faculty=faculty,
            email=email,
            schools=schools,
            category=category)

@app.route('/submit_self_assessment_form/<int:faculty_id>', methods=['POST'])
def submit_self_assessment_form(faculty_id):
    if 'email' not in session or 'school' not in session:
        return "Not logged in", 401

    reviewer_email = session['email']
    reviewer_school = session['school']

    form = request.form

    # Extract all fields from the form (use getlist for checkboxes/multi-select)
    faculty_name = form.get('facultyName')
    employee_id = form.get('employeeId')
    department = form.get('department')
    course_code = form.get('courseCode')
    course_name = form.get('courseName')
    total_students = form.get('totalStudents')
    practice_based_percent = form.get('practiceBasedPercent')
    traditional_exam_percent = form.get('traditionalExamPercent')
    field_work_percent = form.get('fieldWorkPercent')
    classroom_percent = form.get('classroomPercent')
    assessment_components = ','.join(form.getlist('assessmentComponents'))
    avg_engagement = form.get('avgEngagement')
    weekly_attendance = form.get('weeklyAttendance')
    interventions = ','.join(form.getlist('interventions'))
    practice_based_learning = form.get('practiceBasedLearning')
    industry_integration = form.get('industryIntegration')
    critical_thinking = form.get('criticalThinking')
    student_consultations = form.get('studentConsultations')
    response_time = form.get('responseTime')
    feedback_timeliness = form.get('feedbackTimeliness')
    industry_visits = form.get('industryVisits')
    guest_lectures = form.get('guestLectures')
    real_projects = form.get('realProjects')
    industry_participation = form.get('industryParticipation')
    external_examiner = ','.join(form.getlist('externalExaminer'))
    quality_standards = ','.join(form.getlist('qualityStandards'))
    internal_pass_rate = form.get('internalPassRate')
    end_term_pass_rate = form.get('endTermPassRate')
    credit_progression = form.get('creditProgression')
    certification = form.get('certification')
    overall_score = form.get('overallScore')  # If you want to save the calculated score

    # --- Add extraction for new score fields ---
    assessmentScore = form.get('assessmentScore') 
    assessmentScore_out_of = 25
    engagementScore = form.get('engagementScore') 
    engagementScore_out_of = 30
    teachingScore = form.get('teachingScore') 
    teachingScore_out_of = 25
    industryScore = form.get('industryScore') 
    industryScore_out_of =  20
    qualityScore = form.get('qualityScore') 
    qualityScore_out_of = 100
    from datetime import datetime
    now_week = datetime.now()
    week_number = now_week.isocalendar()[1]
    year = now_week.year

    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')

    # Table names
    reviewer_table = f'Self_assessment_form{reviewer_email.replace("@", "_").replace(".", "_")}_{reviewer_school}'

    import sqlite3
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()

    # Create tables if not exist (add all columns you want to save)
    cursor.execute(f'''
        CREATE TABLE IF NOT EXISTS {reviewer_table} (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            faculty_id INTEGER,
            faculty_name TEXT,
            employee_id TEXT,
            department TEXT,
            course_code TEXT,
            course_name TEXT,
            total_students INTEGER,
            practice_based_percent REAL,
            traditional_exam_percent REAL,
            field_work_percent REAL,
            classroom_percent REAL,
            assessment_components TEXT,
            avg_engagement REAL,
            weekly_attendance REAL,
            interventions TEXT,
            practice_based_learning INTEGER,
            industry_integration INTEGER,
            critical_thinking INTEGER,
            student_consultations INTEGER,
            response_time REAL,
            feedback_timeliness REAL,
            industry_visits INTEGER,
            guest_lectures INTEGER,
            real_projects INTEGER,
            industry_participation REAL,
            external_examiner TEXT,
            quality_standards TEXT,
            internal_pass_rate REAL,
            end_term_pass_rate REAL,
            credit_progression REAL,
            certification TEXT,
            overall_score REAL,
            assessmentScore REAL,
            assessmentScore_out_of REAL,
            engagementScore REAL,
            engagementScore_out_of REAL,
            teachingScore REAL,
            teachingScore_out_of REAL,
            industryScore REAL,
            industryScore_out_of REAL,
            qualityScore REAL,
            qualityScore_out_of REAL,
            created_at TEXT,
            reviewer_email TEXT,
            week_number INTEGER,
            year INTEGER
        )
    ''')

    values = (
        faculty_id, faculty_name, employee_id, department, course_code, course_name, total_students,
        practice_based_percent, traditional_exam_percent, field_work_percent, classroom_percent,
        assessment_components, avg_engagement, weekly_attendance,
        interventions, practice_based_learning, industry_integration, critical_thinking,
        student_consultations, response_time, feedback_timeliness, industry_visits, guest_lectures,
        real_projects, industry_participation, external_examiner, quality_standards,
        internal_pass_rate, end_term_pass_rate, credit_progression, certification, overall_score,
        assessmentScore, assessmentScore_out_of, engagementScore, engagementScore_out_of,
        teachingScore, teachingScore_out_of, industryScore, industryScore_out_of,
        qualityScore, qualityScore_out_of, now, reviewer_email, week_number, year
    )

    cursor.execute(f'''
        SELECT id FROM {reviewer_table}
        WHERE employee_id=? AND course_code=? AND week_number=? AND year=?
    ''', (employee_id, course_code, week_number, year))
    existing = cursor.fetchone()
    if existing:
        conn.close()
        flash('You have already submitted a review for this faculty and subject code for this week.', 'error')
        return redirect(url_for('self_assessment_form', faculty_id=faculty_id))


    cursor.execute(f'''INSERT INTO {reviewer_table} VALUES (null,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)''', values)

    conn.commit()
    conn.close()

    return redirect(url_for('self_assessment_dashboard', faculty_id=faculty_id))


@app.route('/admin/download_self_assessment_zip')
def download_self_assessment_zip():
    academic_year = request.args.get('academic_year')
    school = request.args.get('school', 'All')
    
    if not academic_year:
        return jsonify({'error': 'Academic year is required'}), 400

    # Parse academic year to get date range
    try:
        start_year, end_year = academic_year.split('-')
        start_date = f"{start_year}-07-01"
        end_date = f"{end_year}-06-30"
    except:
        return jsonify({'error': 'Invalid academic year format'}), 400

    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    # Get all self-assessment tables
    cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'Self_assessment_form%'")
    tables = [row[0] for row in cursor.fetchall()]
    
    # Collect all forms data
    all_forms = []
    for table in tables:
        try:
            cursor.execute(f"SELECT * FROM {table} WHERE created_at BETWEEN ? AND ?", (start_date, end_date))
            columns = [description[0] for description in cursor.description]
            rows = cursor.fetchall()
            
            for row in rows:
                form_data = dict(zip(columns, row))
                # Extract school from department field or from form data
                if 'department' in form_data:
                    form_data['school'] = form_data['department']
                # SANITIZE ALL STRING FIELDS
                for key, value in form_data.items():
                    if isinstance(value, str):
                        form_data[key] = sanitize_string(value)
                all_forms.append(form_data)
        except:
            continue
    
    conn.close()

    if not all_forms:
        return jsonify({'error': 'No self-assessment data found for the specified criteria'}), 404

    # Create Excel workbook
    wb = Workbook()
    wb.remove(wb.active)  # Remove default sheet

    if school == 'All':
        # NEW FORMAT: Single sheet with Month and School columns
        ws = wb.create_sheet(title="All_Schools_Self_Assessment")
        create_all_schools_single_sheet(ws, all_forms, academic_year)
    else:
        # Format 2: For specific school - SINGLE SHEET with month-wise segregation
        school_forms = [form for form in all_forms if form.get('school') == school]
        
        if not school_forms:
            # Create empty sheet if no data
            ws = wb.create_sheet(title="No Data")
            ws['A1'] = f"No self-assessment data found for {sanitize_string(school)} in {sanitize_string(academic_year)}"
        else:
            # Group by month
            months_data = {}
            for form in school_forms:
                created_at = form.get('created_at', '')
                if created_at:
                    try:
                        form_date = datetime.strptime(created_at.split()[0], '%Y-%m-%d')
                        month_key = form_date.strftime('%B_%Y')
                    except:
                        month_key = 'Unknown_Month'
                else:
                    month_key = 'Unknown_Month'
                
                if month_key not in months_data:
                    months_data[month_key] = {}
                
                # Group by user within month
                user_key = f"{form.get('faculty_name', 'Unknown')}_{form.get('employee_id', 'Unknown')}"
                if user_key not in months_data[month_key]:
                    months_data[month_key][user_key] = []
                
                months_data[month_key][user_key].append(form)
            
            # Create SINGLE sheet with all months within it
            ws = wb.create_sheet(title=clean_sheet_name(school))
            create_school_with_months_sheet(ws, months_data, school, academic_year)

    # Save to memory
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    
    timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
    filename = f"SelfAssessment_{academic_year}{school}{timestamp}.xlsx"
    
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

def sanitize_string(value):
    """Sanitize a string by removing or replacing illegal characters for openpyxl."""
    if not isinstance(value, str):
        return value  # Return non-string values unchanged
    # Remove control characters that are invalid in Excel
    invalid_chars = {
        '\x00', '\x01', '\x02', '\x03', '\x04', '\x05', '\x06', '\x07',
        '\x08', '\x0b', '\x0c', '\x0e', '\x0f', '\x10', '\x11', '\x12',
        '\x13', '\x14', '\x15', '\x16', '\x17', '\x18', '\x19', '\x1a',
        '\x1b', '\x1c', '\x1d', '\x1e', '\x1f'
    }
    for char in invalid_chars:
        value = value.replace(char, '')  # Remove invalid characters
    return value

def create_all_schools_single_sheet(worksheet, all_forms, academic_year):
    """Create a single sheet for all schools with Month and School columns"""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    
    # Header styling
    header_font = Font(bold=True, color="FFFFFF", size=12)
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    
    # Border style
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Title
    worksheet['A1'] = f"Self Assessment Report - All Schools ({sanitize_string(academic_year)})"
    worksheet['A1'].font = Font(bold=True, size=16, color="2F4F4F")
    worksheet.merge_cells('A1:Q1')  # Extended to Q to accommodate new columns
    worksheet['A1'].alignment = Alignment(horizontal="center", vertical="center")
    
    # Define headers with Month and School columns after Week
    headers = [
        'Week', 'Month', 'School', 'Faculty Name', 'Employee ID', 'Course Name', 'Course Code',
        'Assessment Score (/25)', 'Engagement Score (/30)', 'Teaching Score (/25)', 
        'Industry Score (/20)', 'Overall Score (/100)', 'Submission Date'
    ]
    
    # Add headers at row 3
    current_row = 3
    for col, header in enumerate(headers, 1):
        cell = worksheet.cell(row=current_row, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
        cell.border = border
    
    current_row += 1
    
    # Group forms by user and month to assign sequential week numbers
    user_month_weeks = {}
    
    # First pass: organize forms by user and month
    for form in all_forms:
        created_at = form.get('created_at', '')
        if created_at:
            try:
                form_date = datetime.strptime(created_at.split()[0], '%Y-%m-%d')
                month_key = form_date.strftime('%B_%Y')
            except:
                month_key = 'Unknown_Month'
        else:
            month_key = 'Unknown_Month'
        
        user_key = f"{sanitize_string(form.get('faculty_name', 'Unknown'))}_{sanitize_string(form.get('employee_id', 'Unknown'))}"
        user_month_key = f"{user_key}_{month_key}"
        
        if user_month_key not in user_month_weeks:
            user_month_weeks[user_month_key] = []
        
        user_month_weeks[user_month_key].append(form)
    
    # Second pass: sort forms within each user-month group and assign week numbers
    processed_forms = []
    
    for user_month_key, forms in user_month_weeks.items():
        forms.sort(key=lambda x: x.get('created_at', ''))
        for week_num, form in enumerate(forms, 1):
            form['user_month_week'] = week_num
            processed_forms.append(form)
    
    # Sort all processed forms by creation date for final display
    processed_forms.sort(key=lambda x: x.get('created_at', ''))
    
    # Third pass: add rows to worksheet with proper week numbering
    for form in processed_forms:
        created_at = form.get('created_at', '')
        if created_at:
            try:
                form_date = datetime.strptime(created_at.split()[0], '%Y-%m-%d')
                month_name = form_date.strftime('%B %Y')
            except:
                month_name = 'Unknown Month'
        else:
            month_name = 'Unknown Month'
        
        school_name = form.get('school', 'Unknown School')
        week_label = f"Week {form['user_month_week']}"
        
        # Create data row with sanitized values
        data_row = [
            week_label,
            month_name,
            sanitize_string(school_name),
            sanitize_string(form.get('faculty_name', '')),
            sanitize_string(form.get('employee_id', '')),
            sanitize_string(form.get('course_name', '')),
            sanitize_string(form.get('course_code', '')),
            form.get('assessmentScore', 0) or 0,
            form.get('engagementScore', 0) or 0,
            form.get('teachingScore', 0) or 0,
            form.get('industryScore', 0) or 0,
            form.get('overall_score', 0) or 0,
            sanitize_string(form.get('created_at', ''))
        ]
        
        # Add row to worksheet
        for col, value in enumerate(data_row, 1):
            cell = worksheet.cell(row=current_row, column=col, value=value)
            cell.border = border
            if col in [8, 9, 10, 11, 12]:
                cell.fill = PatternFill(start_color="E8F4FD", end_color="E8F4FD", fill_type="solid")
        
        current_row += 1
    
    # Auto-adjust column widths
    for col_num in range(1, len(headers) + 1):
        column_letter = get_column_letter(col_num)
        max_length = 0
        max_length = max(max_length, len(str(headers[col_num - 1])))
        for row in worksheet.iter_rows(min_col=col_num, max_col=col_num):
            for cell in row:
                if cell.value is not None:
                    max_length = max(max_length, len(str(cell.value)))
        adjusted_width = min(max_length + 3, 50)
        worksheet.column_dimensions[column_letter].width = adjusted_width

def create_school_with_months_sheet(worksheet, school_months, school_name, academic_year):
    """Create a single sheet for a school with all months organized within it"""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    
    # Header styling
    header_font = Font(bold=True, color="FFFFFF", size=12)
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    
    # Month header styling
    month_header_font = Font(bold=True, color="FFFFFF", size=14)
    month_header_fill = PatternFill(start_color="8B0000", end_color="8B0000", fill_type="solid")
    
    # User header styling
    user_header_font = Font(bold=True, color="FFFFFF", size=11)
    user_header_fill = PatternFill(start_color="4CAF50", end_color="4CAF50", fill_type="solid")
    
    # Average styling
    average_font = Font(bold=True, color="FF6600", size=10)
    average_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    
    # Border style
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Title
    worksheet['A1'] = f"Self Assessment Report - {sanitize_string(school_name)} ({sanitize_string(academic_year)})"
    worksheet['A1'].font = Font(bold=True, size=16, color="2F4F4F")
    worksheet.merge_cells('A1:L1')
    worksheet['A1'].alignment = Alignment(horizontal="center", vertical="center")
    
    current_row = 3
    
    # Define headers for weekly data
    weekly_headers = [
        'Week', 'Faculty Name', 'Employee ID', 'Course Name', 'Course Code',
        'Assessment Score (/25)', 'Engagement Score (/30)', 'Teaching Score (/25)', 
        'Industry Score (/20)', 'Overall Score (/100)', 'Submission Date'
    ]
    
    # Sort months chronologically
    sorted_months = sorted(school_months.keys(), key=lambda x: parse_month_year(x))
    
    for month_name in sorted_months:
        month_user_data = school_months[month_name]
        
        # Month header
        month_header_row = current_row
        worksheet[f'A{month_header_row}'] = f"MONTH: {sanitize_string(month_name.replace('_', ' '))}"
        worksheet.merge_cells(f'A{month_header_row}:K{month_header_row}')
        worksheet[f'A{month_header_row}'].font = month_header_font
        worksheet[f'A{month_header_row}'].fill = month_header_fill
        worksheet[f'A{month_header_row}'].alignment = Alignment(horizontal="center", vertical="center")
        worksheet[f'A{month_header_row}'].border = border
        
        current_row += 2
        
        # Sort users alphabetically
        sorted_users = sorted(month_user_data.keys())
        
        for user_key in sorted_users:
            user_forms = month_user_data[user_key]
            user_forms.sort(key=lambda x: (x.get('week_number', 0), x.get('created_at', '')))
            
            if not user_forms:
                continue
                
            first_form = user_forms[0]
            faculty_name = first_form.get('faculty_name', 'Unknown')
            employee_id = first_form.get('employee_id', 'Unknown')
            
            # User header row
            user_header_row = current_row
            worksheet[f'A{user_header_row}'] = f"Faculty: {sanitize_string(faculty_name)} (ID: {sanitize_string(employee_id)})"
            worksheet.merge_cells(f'A{user_header_row}:K{user_header_row}')
            worksheet[f'A{user_header_row}'].font = user_header_font
            worksheet[f'A{user_header_row}'].fill = user_header_fill
            worksheet[f'A{user_header_row}'].alignment = Alignment(horizontal="center", vertical="center")
            worksheet[f'A{user_header_row}'].border = border
            
            current_row += 1
            
            # Column headers
            for col, header in enumerate(weekly_headers, 1):
                cell = worksheet.cell(row=current_row, column=col, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_alignment
                cell.border = border
            
            current_row += 1
            
            # Weekly data for this user
            weekly_scores = []
            for week_num, form in enumerate(user_forms, 1):
                data_row = [
                    f"Week {week_num}",
                    sanitize_string(form.get('faculty_name', '')),
                    sanitize_string(form.get('employee_id', '')),
                    sanitize_string(form.get('course_name', '')),
                    sanitize_string(form.get('course_code', '')),
                    form.get('assessmentScore', 0) or 0,
                    form.get('engagementScore', 0) or 0,
                    form.get('teachingScore', 0) or 0,
                    form.get('industryScore', 0) or 0,
                    form.get('overall_score', 0) or 0,
                    sanitize_string(form.get('created_at', ''))
                ]
                
                overall_score = form.get('overall_score', 0) or 0
                if isinstance(overall_score, (int, float)) and overall_score > 0:
                    weekly_scores.append(float(overall_score))
                
                for col, value in enumerate(data_row, 1):
                    cell = worksheet.cell(row=current_row, column=col, value=value)
                    cell.border = border
                    if col in [6, 7, 8, 9, 10]:
                        cell.alignment = Alignment(horizontal="center")
                        if isinstance(value, (int, float)) and value > 0:
                            cell.font = Font(bold=True)
                
                current_row += 1
            
            # Monthly average row
            if weekly_scores:
                monthly_average = sum(weekly_scores) / len(weekly_scores)
                avg_row = [
                    'Monthly Average:', '', '', '', '',
                    '', '', '', '', f'{monthly_average:.2f}', f'{len(weekly_scores)} weeks'
                ]
                
                # Sanitize string values in the average row
                avg_row = [sanitize_string(val) if isinstance(val, str) else val for val in avg_row]
                
                for col, value in enumerate(avg_row, 1):
                    cell = worksheet.cell(row=current_row, column=col, value=value)
                    cell.font = average_font
                    cell.fill = average_fill
                    cell.border = border
                    if col in [1, 10]:
                        cell.alignment = Alignment(horizontal="center", vertical="center")
            
            current_row += 2
        
        current_row += 3
    
    # Auto-adjust column widths
    for col_num in range(1, len(weekly_headers) + 1):
        column_letter = get_column_letter(col_num)
        max_length = 0
        max_length = max(max_length, len(str(weekly_headers[col_num - 1])))
        for row in worksheet.iter_rows(min_col=col_num, max_col=col_num):
            for cell in row:
                if cell.value is not None:
                    max_length = max(max_length, len(str(cell.value)))
        adjusted_width = min(max_length + 3, 50)
        worksheet.column_dimensions[column_letter].width = adjusted_width

def parse_month_year(month_key):
    """Helper function to parse month_year string for sorting"""
    try:
        month_name, year = month_key.split('_')
        month_num = datetime.strptime(month_name, '%B').month
        return (int(year), month_num)
    except:
        return (0, 0)

def clean_sheet_name(name):
    """Clean sheet name to be valid for Excel"""
    invalid_chars = ['[', ']', '*', '?', ':', '/', '\\']
    name = sanitize_string(name)  # Sanitize sheet name as well
    for char in invalid_chars:
        name = name.replace(char, '_')
    return name[:31]  # Excel sheet names max 31 characters

def create_self_assessment_sheet(worksheet, forms_data, title):
    """Create a formatted sheet with self-assessment data"""
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    
    # Header styling
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    
    # Title
    worksheet['A1'] = f"Self Assessment Report - {sanitize_string(title)}"
    worksheet['A1'].font = Font(bold=True, size=14)
    worksheet.merge_cells('A1:L1')
    
    # Headers
    headers = [
        'Faculty Name', 'Employee ID', 'Department', 'Course Name', 'Course Code',
        'Assessment Score', 'Engagement Score', 'Teaching Score', 'Industry Score',
        'Overall Score', 'Submission Date'
    ]
    
    row = 3
    for col, header in enumerate(headers, 1):
        cell = worksheet.cell(row=row, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
    
    # Data rows
    for form in forms_data:
        row += 1
        data_row = [
            sanitize_string(form.get('faculty_name', '')),
            sanitize_string(form.get('employee_id', '')),
            sanitize_string(form.get('department', '')),
            sanitize_string(form.get('course_name', '')),
            sanitize_string(form.get('course_code', '')),
            form.get('assessmentScore', 0),
            form.get('engagementScore', 0),
            form.get('teachingScore', 0),
            form.get('industryScore', 0),
            form.get('overall_score', 0),
            sanitize_string(form.get('created_at', ''))
        ]
        
        for col, value in enumerate(data_row, 1):
            worksheet.cell(row=row, column=col, value=value)
    
    # Auto-adjust column widths
    for col_num in range(1, len(headers) + 1):
        column_letter = get_column_letter(col_num)
        max_length = 0
        max_length = max(max_length, len(str(headers[col_num - 1])))
        for row_num in range(4, row + 1):
            cell_value = worksheet.cell(row=row_num, column=col_num).value
            if cell_value is not None:
                max_length = max(max_length, len(str(cell_value)))
        adjusted_width = min(max_length + 2, 50)
        worksheet.column_dimensions[column_letter].width = adjusted_width
        
def create_school_with_months_sheet(worksheet, school_months, school_name, academic_year):
    """Create a single sheet for a school with all months organized within it"""
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    
    # Header styling
    header_font = Font(bold=True, color="FFFFFF", size=12)
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    
    # Month header styling
    month_header_font = Font(bold=True, color="FFFFFF", size=14)
    month_header_fill = PatternFill(start_color="8B0000", end_color="8B0000", fill_type="solid")
    
    # User header styling
    user_header_font = Font(bold=True, color="FFFFFF", size=11)
    user_header_fill = PatternFill(start_color="4CAF50", end_color="4CAF50", fill_type="solid")
    
    # Average styling
    average_font = Font(bold=True, color="FF6600", size=10)
    average_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
    
    # Border style
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    # Title
    worksheet['A1'] = f"Self Assessment Report - {school_name} ({academic_year})"
    worksheet['A1'].font = Font(bold=True, size=16, color="2F4F4F")
    worksheet.merge_cells('A1:L1')  # Changed from P1 to L1
    worksheet['A1'].alignment = Alignment(horizontal="center", vertical="center")
    
    current_row = 3
    
    # Define headers for weekly data - REMOVED 'Week Number'
    weekly_headers = [
        'Week', 'Faculty Name', 'Employee ID', 'Course Name', 'Course Code',
        'Assessment Score (/25)', 'Engagement Score (/30)', 'Teaching Score (/25)', 
        'Industry Score (/20)', 'Overall Score (/100)', 'Submission Date'
    ]
    
    # Sort months chronologically
    sorted_months = sorted(school_months.keys(), key=lambda x: parse_month_year(x))
    
    for month_name in sorted_months:
        month_user_data = school_months[month_name]
        
        # Month header
        month_header_row = current_row
        worksheet[f'A{month_header_row}'] = f"MONTH: {month_name.replace('_', ' ')}"
        worksheet.merge_cells(f'A{month_header_row}:K{month_header_row}')  # Changed from L to K
        worksheet[f'A{month_header_row}'].font = month_header_font
        worksheet[f'A{month_header_row}'].fill = month_header_fill
        worksheet[f'A{month_header_row}'].alignment = Alignment(horizontal="center", vertical="center")
        worksheet[f'A{month_header_row}'].border = border
        
        current_row += 2  # Space after month header
        
        # Sort users alphabetically
        sorted_users = sorted(month_user_data.keys())
        
        for user_key in sorted_users:
            user_forms = month_user_data[user_key]
            
            # Sort forms by week number or date
            user_forms.sort(key=lambda x: (x.get('week_number', 0), x.get('created_at', '')))
            
            if not user_forms:
                continue
                
            # Get user info from first form
            first_form = user_forms[0]
            faculty_name = first_form.get('faculty_name', 'Unknown')
            employee_id = first_form.get('employee_id', 'Unknown')
            
            # User header row
            user_header_row = current_row
            worksheet[f'A{user_header_row}'] = f"Faculty: {faculty_name} (ID: {employee_id})"
            worksheet.merge_cells(f'A{user_header_row}:K{user_header_row}')  # Changed from L to K
            worksheet[f'A{user_header_row}'].font = user_header_font
            worksheet[f'A{user_header_row}'].fill = user_header_fill
            worksheet[f'A{user_header_row}'].alignment = Alignment(horizontal="center", vertical="center")
            worksheet[f'A{user_header_row}'].border = border
            
            current_row += 1
            
            # Column headers
            for col, header in enumerate(weekly_headers, 1):
                cell = worksheet.cell(row=current_row, column=col, value=header)
                cell.font = header_font
                cell.fill = header_fill
                cell.alignment = header_alignment
                cell.border = border
            
            current_row += 1
            
            # Weekly data for this user
            weekly_scores = []
            for week_num, form in enumerate(user_forms, 1):
                # REMOVED form.get('week_number', '') from data_row
                data_row = [
                    f"Week {week_num}",
                    sanitize_string(form.get('faculty_name', '')),
                    sanitize_string(form.get('employee_id', '')),
                    sanitize_string(form.get('course_name', '')),
                    sanitize_string(form.get('course_code', '')),
                    form.get('assessmentScore', 0) or 0,
                    form.get('engagementScore', 0) or 0,
                    form.get('teachingScore', 0) or 0,
                    form.get('industryScore', 0) or 0,
                    form.get('overall_score', 0) or 0,
                    sanitize_string(form.get('created_at', ''))
                ]
                
                # Track scores for average calculation
                overall_score = form.get('overall_score', 0) or 0
                if isinstance(overall_score, (int, float)) and overall_score > 0:
                    weekly_scores.append(float(overall_score))
                
                for col, value in enumerate(data_row, 1):
                    cell = worksheet.cell(row=current_row, column=col, value=value)
                    cell.border = border
                    # Highlight score columns - Updated column numbers
                    if col in [6, 7, 8, 9, 10]:  # Score columns (adjusted)
                        cell.alignment = Alignment(horizontal="center")
                        if isinstance(value, (int, float)) and value > 0:
                            cell.font = Font(bold=True)
                
                current_row += 1
            
            # Monthly average row - REMOVED the last empty cell for week number
            if weekly_scores:
                monthly_average = sum(weekly_scores) / len(weekly_scores)
                avg_row = [
                    'Monthly Average:', '', '', '', '',
                    '', '', '', '', f'{monthly_average:.2f}', f'{len(weekly_scores)} weeks'
                ]
                
                for col, value in enumerate(avg_row, 1):
                    cell = worksheet.cell(row=current_row, column=col, value=value)
                    cell.font = average_font
                    cell.fill = average_fill
                    cell.border = border
                    if col in [1, 10]:  # Average label and value
                        cell.alignment = Alignment(horizontal="center", vertical="center")
            
            current_row += 2  # Add space between users
        
        current_row += 3  # Add extra space between months
    
    # Auto-adjust column widths
    for col_num in range(1, len(weekly_headers) + 1):
        column_letter = get_column_letter(col_num)
        max_length = 0
        
        # Check header length
        max_length = max(max_length, len(str(weekly_headers[col_num - 1])))
        
        # Check data lengths in the sheet
        for row in worksheet.iter_rows(min_col=col_num, max_col=col_num):
            for cell in row:
                if cell.value is not None:
                    max_length = max(max_length, len(str(cell.value)))
        
        # Set column width with some padding and maximum limit
        adjusted_width = min(max_length + 3, 50)
        worksheet.column_dimensions[column_letter].width = adjusted_width

# Keep existing helper functions
def parse_month_year(month_key):
    """Helper function to parse month_year string for sorting"""
    try:
        month_name, year = month_key.split('_')
        month_num = datetime.strptime(month_name, '%B').month
        return (int(year), month_num)
    except:
        return (0, 0)

def clean_sheet_name(name):
    """Clean sheet name to be valid for Excel"""
    # Remove invalid characters and limit length
    invalid_chars = ['[', ']', '*', '?', ':', '/', '\\']
    for char in invalid_chars:
        name = name.replace(char, '_')
    return name[:31]  # Excel sheet names max 31 characters

def create_self_assessment_sheet(worksheet, forms_data, title):
    """Create a formatted sheet with self-assessment data"""
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter
    
    # Header styling
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
    header_alignment = Alignment(horizontal="center", vertical="center")
    
    # Title
    worksheet['A1'] = f"Self Assessment Report - {title}"
    worksheet['A1'].font = Font(bold=True, size=14)
    worksheet.merge_cells('A1:L1')
    
    # Headers
    headers = [
        'Faculty Name', 'Employee ID', 'Department', 'Course Name', 'Course Code',
        'Assessment Score', 'Engagement Score', 'Teaching Score', 'Industry Score',
        'Overall Score', 'Submission Date'
    ]
    
    row = 3
    for col, header in enumerate(headers, 1):
        cell = worksheet.cell(row=row, column=col, value=header)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = header_alignment
    
    # Data rows
    for form in forms_data:
        row += 1
        data_row = [
            sanitize_string(form.get('faculty_name', '')),
            sanitize_string(form.get('employee_id', '')),
            sanitize_string(form.get('department', '')),
            sanitize_string(form.get('course_name', '')),
            sanitize_string(form.get('course_code', '')),
            form.get('assessmentScore', 0),
            form.get('engagementScore', 0),
            form.get('teachingScore', 0),
            form.get('industryScore', 0),
            form.get('overall_score', 0),
            sanitize_string(form.get('created_at', ''))
        ]
        
        for col, value in enumerate(data_row, 1):
            worksheet.cell(row=row, column=col, value=value)
    
    # Auto-adjust column widths - FIXED VERSION
    for col_num in range(1, len(headers) + 1):
        column_letter = get_column_letter(col_num)
        max_length = 0
        
        # Check header length
        max_length = max(max_length, len(str(headers[col_num - 1])))
        
        # Check data lengths
        for row_num in range(4, row + 1):  # Start from data rows
            cell_value = worksheet.cell(row=row_num, column=col_num).value
            if cell_value is not None:
                max_length = max(max_length, len(str(cell_value)))
        
        # Set column width with some padding and maximum limit
        adjusted_width = min(max_length + 2, 50)
        worksheet.column_dimensions[column_letter].width = adjusted_width

@app.route('/download_my_self_assessment')
def download_my_self_assessment():
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
    
    email = session['email']
    school = session['school']
    academic_year = request.args.get('academic_year', get_current_academic_year())
    
    # Create table name for current user
    table_name = f'Self_assessment_form{email.replace("@", "_").replace(".", "_")}_{school}'
    
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    try:
        # Check if table exists
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (table_name,))
        if not cursor.fetchone():
            flash('No self-assessment data found.', 'warning')
            return redirect(request.referrer or url_for('self_assessment_dashboard', faculty_id=request.args.get('faculty_id', '')))
        
        # Query data with academic year filter
        query = f"SELECT * FROM {table_name}"
        params = []
        if academic_year:
            start_year, end_year = academic_year.split('-')
            start_date = f"{start_year}-07-01"
            end_date = f"{end_year}-06-30"
            query += " WHERE created_at BETWEEN ? AND ?"
            params = [start_date, end_date]
        
        cursor.execute(query, params)
        rows = cursor.fetchall()
        columns = [desc[0] for desc in cursor.description]
        
        if not rows:
            flash('No self-assessment data found for the selected academic year.', 'warning')
            return redirect(request.referrer or url_for('self_assessment_dashboard', faculty_id=request.args.get('faculty_id', '')))
        
        # SANITIZE ALL STRING FIELDS BEFORE CREATING DATAFRAME
        sanitized_rows = []
        for row in rows:
            sanitized_row = []
            for value in row:
                if isinstance(value, str):
                    sanitized_row.append(sanitize_string(value))
                else:
                    sanitized_row.append(value)
            sanitized_rows.append(sanitized_row)
        
        df = pd.DataFrame(sanitized_rows, columns=columns)
        
        # Create Excel file
        excel_bytes = io.BytesIO()
        
        if 'course_name' in df.columns and 'created_at' in df.columns:
            # Group by subject name and month
            with pd.ExcelWriter(excel_bytes, engine='openpyxl') as writer:
                subject_groups = df.groupby('course_name')
                
                for subject_name, subject_df in subject_groups:
                    # Sanitize sheet name
                    safe_sheet_name = sanitize_string(str(subject_name))[:31] if subject_name else "Unknown"
                    safe_sheet_name = clean_sheet_name(safe_sheet_name)
                    
                    # Group by month
                    month_groups = subject_df.copy()
                    month_groups['Month'] = pd.to_datetime(month_groups['created_at']).dt.strftime('%B')
                    months = month_groups['Month'].unique()
                    
                    ws = None
                    for idx, month in enumerate(sorted(months, key=lambda m: pd.to_datetime(m, format='%B').month)):
                        month_df = month_groups[month_groups['Month'] == month].drop(columns=['Month'])
                        startrow = 0 if idx == 0 else ws.max_row + 2
                        
                        # Write month title - sanitized
                        month_title = sanitize_string(f"{month} {academic_year}")
                        month_df_to_write = month_df.copy()
                        month_df_to_write.reset_index(drop=True, inplace=True)
                        
                        # Write data to Excel
                        month_df_to_write.to_excel(writer, sheet_name=safe_sheet_name, startrow=startrow+1, index=False)
                        ws = writer.sheets[safe_sheet_name]
                        
                        # Format month title
                        endcol = len(month_df_to_write.columns)
                        ws.merge_cells(start_row=startrow+1, start_column=1, end_row=startrow+1, end_column=endcol)
                        ws.cell(row=startrow+1, column=1).value = month_title
                        ws.cell(row=startrow+1, column=1).font = ws.cell(row=startrow+1, column=1).font.copy(bold=True)
                        
                        # Add month average for 'overall_score'
                        if 'overall_score' in month_df_to_write.columns and not month_df_to_write.empty:
                            try:
                                avg = month_df_to_write['overall_score'].astype(float).mean()
                                avg_text = sanitize_string(f"Month Average: {avg:.2f}")
                                ws.cell(row=ws.max_row+1, column=1).value = avg_text
                                ws.cell(row=ws.max_row, column=1).font = ws.cell(row=ws.max_row, column=1).font.copy(bold=True)
                            except (ValueError, TypeError):
                                # Handle case where overall_score cannot be converted to float
                                pass
        else:
            # Simple export if no course_name or created_at
            with pd.ExcelWriter(excel_bytes, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name='Self Assessment Data', index=False)
        
        excel_bytes.seek(0)
        
        # Create filename with sanitized components
        timestamp = pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')
        safe_email = sanitize_string(email.replace('@', '_').replace('.', '_'))
        safe_academic_year = sanitize_string(academic_year)
        filename = f"MyAssessment_{safe_email}_{safe_academic_year}_{timestamp}.xlsx"
        
        return send_file(
            excel_bytes,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        flash(f'Error generating download: {str(e)}', 'error')
        return redirect(request.referrer or url_for('self_assessment_dashboard', faculty_id=request.args.get('faculty_id', '')))
    finally:
        conn.close()

@app.route('/api/self_assessment_form_details')
def api_self_assessment_form_details():
    email = request.args.get('email')
    school = request.args.get('school')
    subject_name = request.args.get('subject_name', '').strip()
    subject_code = request.args.get('subject_code', '').strip()
    academic_year = request.args.get('academic_year', '').strip()
    month = request.args.get('month', '').strip()
    
    table_name = f'Self_assessment_form{email.replace("@", "_").replace(".", "_")}_{school}'
    print(f"Fetching self assessment form details for table: {table_name}")
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    query = f"SELECT * FROM {table_name} WHERE 1=1"
    
    params = []

    if subject_name:
        query += " AND course_name = ?"
        params.append(subject_name)
    if subject_code:
        query += " AND course_code = ?"
        params.append(subject_code)
    if academic_year:
        start_year, end_year = academic_year.split('-')
        start_date = f"{start_year}-07-01"
        end_date = f"{end_year}-06-30"
        query += " AND created_at BETWEEN ? AND ?"
        params.extend([start_date, end_date])
    if month and month != "All Months":
        query += " AND strftime('%m', created_at) = ?"
        params.append(month.zfill(2))
    print(f"Initial query: {query}")
    print(f"Parameters: {params}")
    try:
        cursor.execute(query, params)
        rows = cursor.fetchall()
        columns = [desc[0] for desc in cursor.description]
    except Exception:
        rows, columns = [], []
    conn.close()
    print(f"Fetched {len(rows)} {rows} rows with columns: {columns}")
    return jsonify({'rows': rows, 'columns': columns})

@app.route('/api/self_assessment_filters')
def api_self_assessment_filters():
    email = request.args.get('email')
    school = request.args.get('school')
    table_name = f'Self_assessment_form{email.replace("@", "_").replace(".", "_")}_{school}'
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    subjects = set()
    codes = set()
    years = set()
    subject_code_map = {}
    try:
        cursor.execute(f"SELECT course_name, course_code, year FROM {table_name}")
        for row in cursor.fetchall():
            subjects.add(row[0])
            codes.add(row[1])
            if row[0] not in subject_code_map:
                subject_code_map[row[0]] = set()
            subject_code_map[row[0]].add(row[1])
            if row[2]:
                years.add(f"{int(row[2])-1}-{row[2]}")
    except Exception:
        pass
    conn.close()
    # Convert sets to lists for JSON
    subject_code_map = {k: list(v) for k, v in subject_code_map.items()}
    return jsonify({
        "subjects": sorted(subjects),
        "codes": sorted(codes),
        "years": sorted(years),
        "subject_code_map": subject_code_map
    })


@app.route('/student_engagement_form')
def student_engagement_form():
    if 'email' not in session:
        return redirect('/login')
    subject_name = request.args.get('subject_name')
    subject_code = request.args.get('subject_code')
    email = session['email']
    school = session['school']
    return render_template('Student_Engagement_Form.html',
                           subject_name=subject_name,
                           subject_code=subject_code,
                           email=email,
                           school=school)

@app.route('/download_demo_excel')
def download_demo_excel():
    # Sample data from the JSON artifact
    data = [
        {"Student ID": "STU001", "Student Name": "John Doe"},
        {"Student ID": "STU002", "Student Name": "Jane Smith"},
        {"Student ID": "STU003", "Student Name": "Alice Johnson"},
        {"Student ID": "STU004", "Student Name": "Bob Williams"},
        {"Student ID": "STU005", "Student Name": "Emma Brown"}
    ]
    
    # Convert to DataFrame
    df = pd.DataFrame(data)
    
    # Create Excel file in memory
    output = BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Students', index=False)
    
    output.seek(0)
    
    return send_file(
        output,
        download_name='student_details_demo.xlsx',
        as_attachment=True,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
    )

@app.route('/api/get_student_count', methods=['GET'])
def get_student_count():
    """Get student count for a specific faculty, subject, and code"""
    try:
        email = request.args.get('email')
        school = request.args.get('school')
        subject_name = request.args.get('subject_name')
        subject_code = request.args.get('subject_code')
        
        if not all([email, school, subject_name, subject_code]):
            return jsonify({'count': 0, 'manual': True})
        
        # Create table name for this user's students
        table_name = f"{email.replace('@','_').replace('.','_')}_{school}_students_list"
        
        conn = sqlite3.connect('Faculty_Student_Review.db')
        cursor = conn.cursor()
        
        try:
            # Check if table exists
            cursor.execute("""
                SELECT name FROM sqlite_master 
                WHERE type='table' AND name=?
            """, (table_name,))
            
            if not cursor.fetchone():
                conn.close()
                return jsonify({'count': 0, 'manual': True})
            
            # Get count of students for this specific subject and code
            cursor.execute(f'''
                SELECT COUNT(*) FROM "{table_name}" 
                WHERE subject_name = ? AND subject_code = ?
            ''', (subject_name, subject_code))
            
            count = cursor.fetchone()[0]
            conn.close()
            
            return jsonify({
                'count': count,
                'manual': count == 0,  # If no students, allow manual entry
                'success': True
            })
            
        except sqlite3.Error as e:
            conn.close()
            return jsonify({'count': 0, 'manual': True})
            
    except Exception as e:
        print(f"Error getting student count: {e}")
        return jsonify({'count': 0, 'manual': True})

@app.route('/upload_students_excel', methods=['POST'])
def upload_students_excel():
    file = request.files.get('file')
    if not file:
        return jsonify({'error': 'No file uploaded'}), 400

    try:
        subject_name = request.form.get('subject_name', '')
        subject_code = request.form.get('subject_code', '')
        email = session.get('email')
        school = session.get('school')
        
        if not email or not school:
            return jsonify({'error': 'User session invalid'}), 401

        # Read Excel file
        df = pd.read_excel(file)
        
        # Validate required columns
        required_columns = ['Student ID', 'Student Name']
        missing_columns = [col for col in required_columns if col not in df.columns]
        
        if missing_columns:
            return jsonify({
                'error': f'Missing required columns: {", ".join(missing_columns)}. Please check the Excel format.'
            }), 400

        # Clean and validate data
        df = df.dropna(subset=['Student ID', 'Student Name'])
        df['Student ID'] = df['Student ID'].astype(str).str.strip()
        df['Student Name'] = df['Student Name'].astype(str).str.strip()
        
        # Remove empty rows
        df = df[(df['Student ID'] != '') & (df['Student Name'] != '')]
        
        if df.empty:
            return jsonify({'error': 'No valid student data found in the Excel file'}), 400

        # Create table for this user's students
        table_name = f"{email.replace('@','_').replace('.','_')}_{school}_students_list"
        
        conn = sqlite3.connect('Faculty_Student_Review.db')
        cursor = conn.cursor()
        
        # Create table if it doesn't exist
        cursor.execute(f'''
            CREATE TABLE IF NOT EXISTS "{table_name}" (
                id TEXT NOT NULL,
                name TEXT NOT NULL,
                subject_name TEXT NOT NULL,
                subject_code TEXT NOT NULL,
                email TEXT DEFAULT '',
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                PRIMARY KEY (id, subject_name, subject_code)
            )
        ''')
        
        # Get existing student IDs for THIS SPECIFIC SUBJECT COMBINATION
        cursor.execute(f'''
            SELECT id FROM "{table_name}" 
            WHERE subject_name = ? AND subject_code = ?
        ''', (subject_name, subject_code))
        existing_ids = {row[0] for row in cursor.fetchall()}
        
        # Process students from Excel and filter out duplicates
        new_students = []
        duplicate_count = 0
        invalid_count = 0
        
        for _, row in df.iterrows():
            student_id = str(row['Student ID']).strip()
            student_name = str(row['Student Name']).strip()
            
            # Skip invalid entries
            if not student_id or student_id.lower() in ['nan', 'none', ''] or not student_name or student_name.lower() in ['nan', 'none', '']:
                invalid_count += 1
                continue
                
            # Check if student ID already exists
            if student_id in existing_ids:
                duplicate_count += 1
                continue
            
            # Add new student to database
            try:
                cursor.execute(f'''
                    INSERT INTO "{table_name}" (id, name, subject_name, subject_code)
                    VALUES (?, ?, ?, ?)
                ''', (student_id, student_name, subject_name, subject_code))
                
                new_students.append({
                    'id': student_id,
                    'name': student_name
                })
                
                # Add to existing_ids set to prevent duplicates within the same file
                existing_ids.add(student_id)
                
            except sqlite3.IntegrityError:
                # Handle unique constraint violation (shouldn't happen with our check, but just in case)
                duplicate_count += 1
                continue
        
        conn.commit()
        conn.close()
        
        # Prepare response with detailed information
        response = {
            'students': new_students,
            'added_count': len(new_students),
            'duplicate_count': duplicate_count,
            'invalid_count': invalid_count
        }
        
        # Add appropriate message
        if len(new_students) > 0:
            response['message'] = f'{len(new_students)} new students added successfully'
            if duplicate_count > 0:
                response['message'] += f', {duplicate_count} duplicates skipped'
            if invalid_count > 0:
                response['message'] += f', {invalid_count} invalid entries skipped'
        else:
            if duplicate_count > 0 and invalid_count > 0:
                response['message'] = f'No new students added. {duplicate_count} duplicates and {invalid_count} invalid entries found'
            elif duplicate_count > 0:
                response['message'] = f'No new students added. All {duplicate_count} students already exist'
            elif invalid_count > 0:
                response['message'] = f'No new students added. All {invalid_count} entries were invalid'
            else:
                response['message'] = 'No valid students found in the Excel file'
        
        return jsonify(response)
        
    except Exception as e:
        print(f"Error uploading Excel file: {e}")
        return jsonify({'error': f'Failed to process Excel file: {str(e)}'}), 500

@app.route('/add_single_student', methods=['POST'])
def add_single_student():
    """Add a single student to the database"""
    try:
        data = request.get_json()
        student_id = data.get('student_id')
        student_name = data.get('student_name')
        subject_name = data.get('subject_name')
        subject_code = data.get('subject_code')
        
        # Validate input
        if not all([student_id, student_name, subject_name, subject_code]):
            return jsonify({'error': 'All fields are required'}), 400
        
        # Get current user info
        email = session.get('email')
        school = session.get('school')
        
        if not email or not school:
            return jsonify({'error': 'User session invalid'}), 401
        
        # Create table name for this user's students
        table_name = f"{email.replace('@','_').replace('.','_')}_{school}_students_list"
        
        conn = sqlite3.connect('Faculty_Student_Review.db')
        cursor = conn.cursor()
        
        # Create table if it doesn't exist
        cursor.execute(f'''
            CREATE TABLE IF NOT EXISTS "{table_name}" (
                id TEXT NOT NULL,
                name TEXT NOT NULL,
                subject_name TEXT NOT NULL,
                subject_code TEXT NOT NULL,
                email TEXT DEFAULT '',
                created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
                PRIMARY KEY (id, subject_name, subject_code)
            )
        ''')
        
        # Check if student already exists for this subject
        cursor.execute(f'''
            SELECT id FROM "{table_name}" 
            WHERE id = ? AND subject_name = ? AND subject_code = ?
        ''', (student_id, subject_name, subject_code))
        
        existing = cursor.fetchone()
        if existing:
            conn.close()
            return jsonify({'error': 'Student ID already exists for this subject'}), 400
        
        # Insert new student
        cursor.execute(f'''
            INSERT INTO "{table_name}" (id, name, subject_name, subject_code, email)
            VALUES (?, ?, ?, ?, ?)
        ''', (student_id, student_name, subject_name, subject_code, ''))
        
        conn.commit()
        conn.close()
        
        return jsonify({
            'success': True,
            'message': 'Student added successfully',
            'student': {
                'id': student_id,
                'name': student_name
            }
        })
        
    except Exception as e:
        print(f"Error adding single student: {e}")
        return jsonify({'error': 'Failed to add student'}), 500
    
@app.route('/get_students_list', methods=['GET'])
def get_students_list():
    email = session.get('email')
    school = session.get('school')
    subject_name = request.args.get('subject_name', '')
    subject_code = request.args.get('subject_code', '')
    table_name = f"{email.replace('@','_').replace('.','_')}_{school}_students_list"
    conn = sqlite3.connect('Faculty_Student_Review.db')
    cursor = conn.cursor()
    cursor.execute(f"SELECT id, name FROM {table_name} WHERE subject_name=? AND subject_code=?", (subject_name, subject_code))
    students = [{'id': row[0], 'name': row[1]} for row in cursor.fetchall()]
    conn.close()
    return jsonify({'students': students})

@app.route('/delete_student', methods=['POST'])
def delete_student():
    email = session.get('email')
    school = session.get('school')
    student_id = request.json.get('id')
    subject_name = request.json.get('subject_name', '')
    subject_code = request.json.get('subject_code', '')
    table_name = f"{email.replace('@','_').replace('.','_')}_{school}_students_list"
    conn = sqlite3.connect('Faculty_Student_Review.db')
    cursor = conn.cursor()
    cursor.execute(f"DELETE FROM {table_name} WHERE id=? AND subject_name=? AND subject_code=?", (student_id, subject_name, subject_code))
    conn.commit()
    conn.close()
    return jsonify({'success': True})

@app.route('/delete_all_students', methods=['POST'])
def delete_all_students():
    email = session.get('email')
    school = session.get('school')
    subject_name = request.json.get('subject_name', '')
    subject_code = request.json.get('subject_code', '')
    table_name = f"{email.replace('@','_').replace('.','_')}_{school}_students_list"
    conn = sqlite3.connect('Faculty_Student_Review.db')
    cursor = conn.cursor()
    cursor.execute(f"DELETE FROM {table_name} WHERE subject_name=? AND subject_code=?", (subject_name, subject_code))
    conn.commit()
    conn.close()
    return jsonify({'success': True})

@app.route('/api/all_teaching_subjects')
def api_all_teaching_subjects():
    """Return both current and deleted teaching subjects for the logged-in user.
    Automatically move subjects to deleted if end_date is over."""
    if 'email' not in session or 'school' not in session:
        return jsonify({'success': False, 'error': 'Not logged in'}), 401

    email = session['email']
    school = session['school']

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()

    # 1. Find subjects whose end_date is over
    today = datetime.now().date()
    cursor.execute('''
        SELECT * FROM teaching_subjects
        WHERE email = ? AND school = ? AND end_date < ?
    ''', (email, school, today.strftime('%Y-%m-%d')))
    ended_subjects = cursor.fetchall()

    # 2. Move ended subjects to deleted_teaching_subjects if not already there
    for row in ended_subjects:
        # Check if already in deleted_teaching_subjects
        cursor.execute('''
            SELECT 1 FROM deleted_teaching_subjects
            WHERE original_id = ? AND email = ? AND school = ?
        ''', (row[0], email, school))
        already_deleted = cursor.fetchone()
        if not already_deleted:
            cursor.execute('''
                INSERT INTO deleted_teaching_subjects (
                    original_id, email, school, name, employee_id, position,
                    subject_name, subject_code, start_date, end_date
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            ''', (
                row[0], row[1], row[2], row[3], row[4], row[5],
                row[6], row[7], row[8], row[9]
            ))
            # Remove from teaching_subjects
            cursor.execute('DELETE FROM teaching_subjects WHERE id = ?', (row[0],))

    conn.commit()

    # Current subjects (after moving ended ones)
    cursor.execute('''
        SELECT id, subject_name, subject_code, start_date, end_date
        FROM teaching_subjects
        WHERE email = ? AND school = ?
        ORDER BY end_date DESC
    ''', (email, school))
    current_subjects = [
        {
            'id': row[0],
            'subject_name': row[1],
            'subject_code': row[2],
            'start_date': row[3],
            'end_date': row[4]
        }
        for row in cursor.fetchall()
    ]

    # Deleted subjects (including auto-archived)
    cursor.execute('''
        SELECT id, subject_name, subject_code, start_date, end_date
        FROM deleted_teaching_subjects
        WHERE email = ? AND school = ?
        ORDER BY deleted_at DESC
    ''', (email, school))
    deleted_subjects = [
        {
            'id': row[0],
            'subject_name': row[1],
            'subject_code': row[2],
            'start_date': row[3],
            'end_date': row[4]
        }
        for row in cursor.fetchall()
    ]

    conn.close()
    return jsonify({
        'success': True,
        'current_subjects': current_subjects,
        'deleted_subjects': deleted_subjects
    })

@app.route('/api/deleted_teaching_subjects/<int:subject_id>', methods=['DELETE'])
def delete_previous_subject(subject_id):
    """Delete a previous (deleted) subject from deleted_teaching_subjects."""
    if 'email' not in session or 'school' not in session:
        return jsonify({'success': False, 'error': 'Not logged in'}), 401

    email = session['email']
    school = session['school']

    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute('DELETE FROM deleted_teaching_subjects WHERE id = ? AND email = ? AND school = ?', (subject_id, email, school))
    conn.commit()
    conn.close()
    return jsonify({'success': True})

def create_faculty_student_table(table_name):
    conn = sqlite3.connect('Faculty_Student_Review.db')
    cursor = conn.cursor()
    cursor.execute(f'''
        CREATE TABLE IF NOT EXISTS "{table_name}" (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id TEXT,
            student_name TEXT,
            submitted_date TEXT,
            attendance_label TEXT,
            attendance_score INTEGER,
            participation_label TEXT,
            participation_score INTEGER,
            deliverables_label TEXT,
            deliverables_score INTEGER,
            documentation_label TEXT,
            documentation_score INTEGER,
            progress_label TEXT,
            progress_score INTEGER,
            industry_activities TEXT, -- comma separated labels
            industry_score INTEGER,
            teamwork_label TEXT,
            teamwork_score INTEGER,
            communication_label TEXT,
            communication_score INTEGER,
            collaboration_label TEXT,
            collaboration_score INTEGER,
            learning_score INTEGER,
            thinking_score INTEGER,
            attitude_score INTEGER,
            innovation_score INTEGER,
            adaptability_score INTEGER,
            commskills_score INTEGER,
            qualitative_total INTEGER,
            quantitative_total INTEGER,
            final_score INTEGER,
            status TEXT,
            faculty_comments TEXT,
            create_date TEXT
        )
    ''')
    conn.commit()
    conn.close()

def get_week_start(date_str):
    dt = datetime.strptime(date_str, '%Y-%m-%d %H:%M:%S')
    week_start = dt - timedelta(days=dt.weekday())
    return week_start.strftime('%Y-%m-%d')

@app.route('/save_student_engagement', methods=['POST'])
def save_student_engagement():
    data = request.json
    email = session.get('email')
    school = session.get('school')
    subject_name = data.get('subject_name')
    subject_code = data.get('subject_code')
    table_name = f"{email.replace('@', '_').replace('.', '_')}_{school.replace(' ', '_')}_{subject_name.replace(' ', '_')}_{subject_code}".replace('-', '_')

    create_faculty_student_table(table_name)

    # Prepare values, set to None if section disabled or not present
    def get_val(key, default=None):
        return data.get(key) if data.get(key) is not None else default
    
    now = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    week_start = get_week_start(now)

    conn = sqlite3.connect('Faculty_Student_Review.db')
    cursor = conn.cursor()
    print(f"Checking for existing submission in {table_name} for student {get_val('studentId')} and for week starting {week_start}")
    print(f"Current date: {now}, Week start: {week_start} {(datetime.strptime(week_start, '%Y-%m-%d') + timedelta(days=7)).strftime('%Y-%m-%d')}")
    cursor.execute(f'''
        SELECT 1 FROM "{table_name}"
        WHERE student_id=? AND create_date >= ? AND create_date < ?
    ''', (
        get_val('studentId'),
        week_start,
        (datetime.strptime(week_start, '%Y-%m-%d') + timedelta(days=7)).strftime('%Y-%m-%d')
    ))
    if cursor.fetchone():
        conn.close()
        return jsonify({'success': False, 'error': 'Assessment already submitted for this student this week.'})
    
    cursor.execute(f'''
        INSERT INTO "{table_name}" (
            student_id, student_name, submitted_date,
            attendance_label, attendance_score,
            participation_label, participation_score,
            deliverables_label, deliverables_score,
            documentation_label, documentation_score,
            progress_label, progress_score,
            industry_activities, industry_score,
            teamwork_label, teamwork_score,
            communication_label, communication_score,
            collaboration_label, collaboration_score,
            learning_score, thinking_score, attitude_score,
            innovation_score, adaptability_score, commskills_score,
            qualitative_total, quantitative_total, final_score,
            status, faculty_comments, create_date
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    ''', (
        get_val('studentId'),
        get_val('studentName'),
        datetime.now().strftime('%Y-%m-%d %H:%M:%S'),
        get_val('attendance_label'),
        get_val('attendance'),
        get_val('participation_label'),
        get_val('participation'),
        get_val('deliverables_label'),
        get_val('deliverables'),
        get_val('documentation_label'),
        get_val('documentation'),
        get_val('progress_label'),
        get_val('progress'),
        ', '.join(get_val('industry_activities', [])) if get_val('industry_activities') else None,
        get_val('industryEngagement'),
        get_val('teamwork_label'),
        get_val('teamwork'),
        get_val('communication_label'),
        get_val('communication'),
        get_val('collaboration_label'),
        get_val('collaboration'),
        get_val('learning'),
        get_val('thinking'),
        get_val('attitude'),
        get_val('innovation'),
        get_val('adaptability'),
        get_val('commskills'),
        get_val('qualitativeScore'),
        get_val('quantitativeScore'),
        get_val('finalScore'),
        get_val('status'),
        get_val('comments'),
        now
    ))
    conn.commit()
    conn.close()
    return jsonify({'success': True})

@app.route('/download_student_engagement_form')
def download_student_engagement_form():
    import pandas as pd

    email = session.get('email')
    school = session.get('school')
    subject_name = request.args.get('subject_name')
    subject_code = request.args.get('subject_code')
    if not subject_name or not subject_code:
        return "Missing subject name or code", 400

    # Get number of students for this subject from students list table
    students_table = f"{email.replace('@','_').replace('.','_')}_{school}_students_list"
    conn_students = sqlite3.connect('Faculty_Student_Review.db')
    cursor_students = conn_students.cursor()
    cursor_students.execute(
        f"SELECT COUNT(*) FROM {students_table} WHERE subject_name=? AND subject_code=?",
        (subject_name, subject_code)
    )
    num_students = cursor_students.fetchone()[0]
    conn_students.close()

    # Engagement table
    table_name = f"{email.replace('@', '_').replace('.', '_')}_{school.replace(' ', '_')}_{subject_name.replace(' ', '_')}_{subject_code}".replace('-', '_')
    conn = sqlite3.connect('Faculty_Student_Review.db')
    cursor = conn.cursor()
    try:
        cursor.execute(f'SELECT * FROM "{table_name}"')
        rows = cursor.fetchall()
        columns = [desc[0] for desc in cursor.description]
    except Exception as e:
        conn.close()
        return f"Error: {str(e)}", 500
    conn.close()

    df = pd.DataFrame(rows, columns=columns)
    if 'submitted_date' not in df.columns or 'student_name' not in df.columns or 'final_score' not in df.columns:
        return "Required columns missing in data", 500

    df['month'] = pd.to_datetime(df['submitted_date']).dt.strftime('%B_%Y')
    month_groups = df.groupby('month')

    zip_buffer = io.BytesIO()
    with zipfile.ZipFile(zip_buffer, 'w', zipfile.ZIP_DEFLATED) as zipf:
        for month, month_df in month_groups:
            student_groups = month_df.groupby('student_name')
            csv_rows = []
            # Add summary at the top
            csv_rows.append([f"Subject Name: {subject_name}"])
            csv_rows.append([f"Subject Code: {subject_code}"])
            csv_rows.append([f"Number of Students: {num_students}"])
            csv_rows.append([])  # Empty row for spacing

            # Prepare header (exclude 'id' and 'month')
            data_columns = [col for col in month_df.columns if col not in ('id', 'month')]
            header = data_columns  # Only data columns

            for student, student_df in student_groups:
                monthly_avg = round(student_df['final_score'].mean(), 2)
                # Show only one row for student name and monthly average above the data
                csv_rows.append(['Student Name', 'Monthly Average'])
                csv_rows.append([student, monthly_avg])
                # Add header row for data
                csv_rows.append(header)
                # Add each assessment row for this student (exclude 'id' and 'month')
                for idx, row in student_df.iterrows():
                    csv_rows.append([
                        row[col] if pd.notna(row[col]) else ''  # Replace nan/None with empty string
                        for col in data_columns
                    ])
                # Add an empty row for spacing
                csv_rows.append([''] * len(header))

            csv_buffer = io.StringIO()
            writer = csv.writer(csv_buffer)
            writer.writerows(csv_rows)
            zipf.writestr(f"{subject_name}_{subject_code}_{month}.csv", csv_buffer.getvalue())

    zip_buffer.seek(0)
    filename = f"{subject_name}_{subject_code}_Student_Assessments.zip"
    return send_file(
        zip_buffer,
        mimetype='application/zip',
        as_attachment=True,
        download_name=filename
    )

@app.route('/get_assessed_students', methods=['GET'])
def get_assessed_students():
    email = session.get('email')
    school = session.get('school')
    subject_name = request.args.get('subject_name', '')
    subject_code = request.args.get('subject_code', '')
    table_name = f"{email.replace('@','_').replace('.','_')}_{school.replace(' ', '_')}_{subject_name.replace(' ', '_')}_{subject_code}".replace('-', '_')
    from datetime import datetime, timedelta
    today = datetime.now()
    week_start = today - timedelta(days=today.weekday())
    week_start_str = week_start.strftime('%Y-%m-%d')
    week_end_str = (week_start + timedelta(days=7)).strftime('%Y-%m-%d')
    conn = sqlite3.connect('Faculty_Student_Review.db')
    cursor = conn.cursor()
    try:
        cursor.execute(f'''
            SELECT student_id FROM "{table_name}"
            WHERE create_date >= ? AND create_date < ?
        ''', (week_start_str, week_end_str))
        rows = cursor.fetchall()
        assessed_ids = [row[0] for row in rows]
    except Exception:
        assessed_ids = []
    conn.close()
    return jsonify({'assessed_ids': assessed_ids})

@app.route('/api/get_user_data')
def get_user_data():
    """Get user data for editing"""
    if 'email' not in session or session.get('dean_type') != 'Admin':
        return jsonify({'success': False, 'message': 'Unauthorized'})
    
    email = request.args.get('email')
    school = request.args.get('school')
    category = request.args.get('category')
    
    if not all([email, school, category]):
        return jsonify({'success': False, 'message': 'Missing required parameters'})
    
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    try:
        if category in ['Dean', 'Vice Dean']:
            cursor.execute('SELECT * FROM deans WHERE email = ? AND school = ? AND dean_type = ?', 
                         (email, school, category))
            row = cursor.fetchone()
            if row:
                user = {
                    'email': row[1],
                    'name': row[7] if len(row) > 7 else '',  # ADname
                    'employee_id': row[4] if len(row) > 4 else '',
                    'school': row[6] if len(row) > 6 else '',
                    'date_of_joining': row[3] if len(row) > 3 else '',
                    'category': row[5] if len(row) > 5 else '',  # dean_type
                    'password': ''  # Don't send password
                }
        else:
            cursor.execute('SELECT * FROM employees WHERE email = ? AND school = ? AND category = ?', 
                         (email, school, category))
            row = cursor.fetchone()
            if row:
                user = {
                    'email': row[1],
                    'name': row[7] if len(row) > 7 else '',
                    'employee_id': row[4] if len(row) > 4 else '',
                    'school': row[5] if len(row) > 5 else '',
                    'date_of_joining': row[3] if len(row) > 3 else '',
                    'category': row[6] if len(row) > 6 else '',
                    'password': ''  # Don't send password
                }
        
        if 'user' not in locals():
            return jsonify({'success': False, 'message': 'User not found'})
            
        return jsonify({'success': True, 'user': user})
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)})
    finally:
        conn.close()

# @app.route('/api/update_user', methods=['POST'])
# def update_user():
#     """Update user data"""
#     if 'email' not in session or session.get('dean_type') != 'Admin':
#         return jsonify({'success': False, 'message': 'Unauthorized'})
    
#     data = request.get_json()
    
#     original_email = data.get('original_email')
#     original_school = data.get('original_school')
#     original_category = data.get('original_category')
    
#     new_email = data.get('email')
#     new_name = data.get('name')
#     new_employee_id = data.get('employee_id')
#     new_school = data.get('school')
#     new_date_of_joining = data.get('date_of_joining')
#     new_category = data.get('category')
#     new_password = data.get('password')
    
#     if not all([original_email, original_school, original_category, new_email, new_name, 
#                 new_employee_id, new_school, new_date_of_joining, new_category]):
#         return jsonify({'success': False, 'message': 'Missing required fields'})
    
#     # Check if school is being changed
#     school_changed = original_school != new_school

#     conn = sqlite3.connect('database.db')
#     cursor = conn.cursor()
    
#     try:
#         # Check if new email already exists (if email is being changed)
#         if new_email != original_email:
#             # Check in both tables
#             cursor.execute('SELECT email FROM employees WHERE email = ?', (new_email,))
#             if cursor.fetchone():
#                 return jsonify({'success': False, 'message': 'Email already exists in employees'})
            
#             cursor.execute('SELECT email FROM deans WHERE email = ?', (new_email,))
#             if cursor.fetchone():
#                 return jsonify({'success': False, 'message': 'Email already exists in deans'})
        
#         # Check if we need to move between tables
#         original_is_dean = original_category in ['Dean', 'Vice Dean']
#         new_is_dean = new_category in ['Dean', 'Vice Dean']
        
#         if original_is_dean and not new_is_dean:
#             # Moving from deans table to employees table
#             # First, get the current record from deans table
#             cursor.execute('SELECT * FROM deans WHERE email = ? AND school = ? AND dean_type = ?', 
#                          (original_email, original_school, original_category))
#             dean_record = cursor.fetchone()
            
#             if not dean_record:
#                 return jsonify({'success': False, 'message': 'Original dean record not found'})
            
#             # Insert into employees table
#             cursor.execute('''
#                 INSERT INTO employees (email, password, date_of_joining, employee_id, school, category, name, reviewer_status)
#                 VALUES (?, ?, ?, ?, ?, ?, ?, ?)
#             ''', (new_email, new_password or dean_record[2], new_date_of_joining, 
#                   new_employee_id, new_school, new_category, new_name, dean_record[8] if len(dean_record) > 8 else None))
            
#             # Delete from deans table
#             cursor.execute('DELETE FROM deans WHERE email = ? AND school = ? AND dean_type = ?', 
#                          (original_email, original_school, original_category))
            
#         elif not original_is_dean and new_is_dean:
#             # Moving from employees table to deans table
#             # First, get the current record from employees table
#             cursor.execute('SELECT * FROM employees WHERE email = ? AND school = ? AND category = ?', 
#                          (original_email, original_school, original_category))
#             employee_record = cursor.fetchone()
            
#             if not employee_record:
#                 return jsonify({'success': False, 'message': 'Original employee record not found'})
            
#             # Insert into deans table
#             cursor.execute('''
#                 INSERT INTO deans (email, password, date_of_joining, employee_id, dean_type, school, ADname, reviewer_status)
#                 VALUES (?, ?, ?, ?, ?, ?, ?, ?)
#             ''', (new_email, new_password or employee_record[2], new_date_of_joining, 
#                   new_employee_id, new_category, new_school, new_name, employee_record[8] if len(employee_record) > 8 else None))
            
#             # Delete from employees table
#             cursor.execute('DELETE FROM employees WHERE email = ? AND school = ? AND category = ?', 
#                          (original_email, original_school, original_category))
            
#         elif original_is_dean and new_is_dean:
#             # Update within deans table
#             if new_password:
#                 cursor.execute('''
#                     UPDATE deans 
#                     SET email = ?, password = ?, date_of_joining = ?, employee_id = ?, dean_type = ?, school = ?, ADname = ?
#                     WHERE email = ? AND school = ? AND dean_type = ?
#                 ''', (new_email, new_password, new_date_of_joining, new_employee_id, new_category, 
#                       new_school, new_name, original_email, original_school, original_category))
#             else:
#                 cursor.execute('''
#                     UPDATE deans 
#                     SET email = ?, date_of_joining = ?, employee_id = ?, dean_type = ?, school = ?, ADname = ?
#                     WHERE email = ? AND school = ? AND dean_type = ?
#                 ''', (new_email, new_date_of_joining, new_employee_id, new_category, 
#                       new_school, new_name, original_email, original_school, original_category))
                
#         else:
#             # Update within employees table
#             if new_password:
#                 cursor.execute('''
#                     UPDATE employees 
#                     SET email = ?, password = ?, date_of_joining = ?, employee_id = ?, school = ?, category = ?, name = ?
#                     WHERE email = ? AND school = ? AND category = ?
#                 ''', (new_email, new_password, new_date_of_joining, new_employee_id, 
#                       new_school, new_category, new_name, original_email, original_school, original_category))
#             else:
#                 cursor.execute('''
#                     UPDATE employees 
#                     SET email = ?, date_of_joining = ?, employee_id = ?, school = ?, category = ?, name = ?
#                     WHERE email = ? AND school = ? AND category = ?
#                 ''', (new_email, new_date_of_joining, new_employee_id, 
#                       new_school, new_category, new_name, original_email, original_school, original_category))
        
#         # If email or school changed, we need to rename database tables
#         if new_email != original_email or new_school != original_school:
#             update_user_related_tables(original_email, original_school, new_email, new_school)
        
#         conn.commit()
#         return jsonify({'success': True, 'message': 'User updated successfully'})
        
#     except Exception as e:
#         conn.rollback()
#         return jsonify({'success': False, 'message': str(e)})
#     finally:
#         conn.close()

@app.route('/api/update_user', methods=['POST'])
def update_user():
    try:
        data = request.get_json()
        original_email = data.get('original_email')
        original_school = data.get('original_school')
        original_category = data.get('original_category')
        
        new_email = data.get('email')
        new_name = data.get('name')
        new_employee_id = data.get('employee_id')
        new_school = data.get('school')  # This can now be different from original
        new_date_of_joining = data.get('date_of_joining')
        new_category = data.get('category')
        
        if not all([original_email, original_school, original_category, new_email, new_name, 
                   new_employee_id, new_school, new_date_of_joining, new_category]):
            return jsonify({'success': False, 'message': 'Missing required fields'})
        
        # Check if school is being changed
        school_changed = original_school != new_school
        
        # Update user in appropriate table
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        
        if original_category in ['Dean', 'Vice Dean']:
            # Update deans table
            cursor.execute('''
                UPDATE deans 
                SET email = ?, ADname = ?, employee_id = ?, school = ?, 
                    date_of_joining = ?, dean_type = ?
                WHERE email = ? AND school = ? AND dean_type = ?
            ''', (new_email, new_name, new_employee_id, new_school, 
                  new_date_of_joining, new_category, original_email, 
                  original_school, original_category))
        else:
            # Update employees table
            cursor.execute('''
                UPDATE employees 
                SET email = ?, name = ?, employee_id = ?, school = ?, 
                    date_of_joining = ?, category = ?
                WHERE email = ? AND school = ? AND category = ?
            ''', (new_email, new_name, new_employee_id, new_school, 
                  new_date_of_joining, new_category, original_email, 
                  original_school, original_category))
        
        # Update teaching_subjects table
        cursor.execute('''
            UPDATE teaching_subjects 
            SET email = ?, school = ?, name = ?, employee_id = ?
            WHERE email = ? AND school = ?
        ''', (new_email, new_school, new_name, new_employee_id, 
              original_email, original_school))
        
        conn.commit()
        conn.close()
        
        # If school changed or other identifiers changed, update all related tables
        if school_changed or original_email != new_email:
            update_all_user_tables_comprehensive(
                original_email, original_school, original_category,
                new_email, new_school, new_category
            )
        
        return jsonify({'success': True, 'message': 'User updated successfully'})
        
    except Exception as e:
        print(f"Error updating user: {e}")
        return jsonify({'success': False, 'message': str(e)})

def update_all_user_tables_comprehensive(old_email, old_school, old_category, 
                                        new_email, new_school, new_category):
    """Update all tables across all databases when user info changes"""
    old_safe_email = old_email.replace("@", "_").replace(".", "_")
    new_safe_email = new_email.replace("@", "_").replace(".", "_")
    old_safe_school = old_school.replace(" ", "_")
    new_safe_school = new_school.replace(" ", "_")
    
    # 1. Update main database tables
    update_main_database_tables(old_email, old_school, old_safe_email, old_safe_school,
                                new_email, new_school, new_safe_email, new_safe_school)
    
    # 2. Update activity status database tables
    update_activity_status_tables(old_safe_email, old_safe_school, 
                                  new_safe_email, new_safe_school,
                                  old_email, new_email, old_school, new_school)
    
    # 3. Update reviewer database tables
    update_reviewer_database_tables(old_email, old_school, old_safe_email, old_safe_school,
                                    new_email, new_school, new_safe_email, new_safe_school)
    
    # 4. Update student feedback database tables
    update_student_feedback_tables(old_email, old_school, new_email, new_school)
    
    # 5. Update faculty student review database tables
    update_faculty_student_review_tables(old_email, old_school, old_safe_email, old_safe_school,
                                         new_email, new_school, new_safe_email, new_safe_school)

def update_main_database_tables(old_email, old_school, old_safe_email, old_safe_school,
                               new_email, new_school, new_safe_email, new_safe_school):
    """Update tables in main database"""
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    try:
        # Get list of all tables
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
        tables = cursor.fetchall()
        
        for table_tuple in tables:
            table_name = table_tuple[0]
            
            # Handle activities tables
            if table_name.startswith(f'activities_{old_safe_email}_{old_safe_school}'):
                new_table_name = f'activities_{new_safe_email}_{new_safe_school}'
                rename_and_update_table(cursor, table_name, new_table_name, 
                                       old_email, new_email, old_school, new_school)
            
            # Handle goals tables
            elif table_name.startswith(f'goals_{old_safe_email}_{old_safe_school}'):
                new_table_name = f'goals_{new_safe_email}_{new_safe_school}'
                rename_and_update_table(cursor, table_name, new_table_name,
                                       old_email, new_email, old_school, new_school)
            
            # Handle gtrmp_scores tables
            elif table_name.startswith(f'gtrmp_scores_{old_safe_email}_{old_safe_school}'):
                new_table_name = f'gtrmp_scores_{new_safe_email}_{new_safe_school}'
                rename_and_update_table(cursor, table_name, new_table_name,
                                       old_email, new_email, old_school, new_school)
        
        # Update teaching_subjects table (already done in main update function)
        
        conn.commit()
        print(f"Updated main database tables for user: {old_email} -> {new_email}")
        
    except Exception as e:
        print(f"Error updating main database tables: {e}")
        conn.rollback()
    finally:
        conn.close()

def update_activity_status_tables(old_safe_email, old_safe_school, 
                                 new_safe_email, new_safe_school,
                                 old_email, new_email, old_school, new_school):
    """Update tables in activity status database"""
    conn = sqlite3.connect('Activitystatus.db')
    cursor = conn.cursor()
    
    try:
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
        tables = cursor.fetchall()
        
        for table_tuple in tables:
            table_name = table_tuple[0]
            
            # Handle approved_activities tables
            if table_name.startswith(f'approved_activities_{old_safe_email}_{old_safe_school}'):
                new_table_name = f'approved_activities_{new_safe_email}_{new_safe_school}'
                rename_and_update_table(cursor, table_name, new_table_name,
                                       old_email, new_email, old_school, new_school)
            
            # Handle pending_activities tables
            elif table_name.startswith(f'pending_activities_{old_safe_email}_{old_safe_school}'):
                new_table_name = f'pending_activities_{new_safe_email}_{new_safe_school}'
                rename_and_update_table(cursor, table_name, new_table_name,
                                       old_email, new_email, old_school, new_school)
            
            # Handle rejected_activities tables
            elif table_name.startswith(f'rejected_activities_{old_safe_email}_{old_safe_school}'):
                new_table_name = f'rejected_activities_{new_safe_email}_{new_safe_school}'
                rename_and_update_table(cursor, table_name, new_table_name,
                                       old_email, new_email, old_school, new_school)
        
        conn.commit()
        print(f"Updated activity status database tables for user: {old_email} -> {new_email}")
        
    except Exception as e:
        print(f"Error updating activity status database: {e}")
        conn.rollback()
    finally:
        conn.close()

def update_reviewer_database_tables(old_email, old_school, old_safe_email, old_safe_school,
                                   new_email, new_school, new_safe_email, new_safe_school):
    """Update tables in reviewer database"""
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    try:
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
        tables = cursor.fetchall()
        
        for table_tuple in tables:
            table_name = table_tuple[0]
            
            # Handle reviewer tables
            if old_safe_email in table_name and old_safe_school in table_name:
                # Determine new table name based on pattern
                if table_name.startswith(f'reviewers_review_{old_safe_email}_{old_safe_school}'):
                    new_table_name = f'reviewers_review_{new_safe_email}_{new_safe_school}'
                elif table_name.startswith(f'reviewer_reviewed_form_{old_safe_email}_{old_safe_school}'):
                    new_table_name = f'reviewer_reviewed_form_{new_safe_email}_{new_safe_school}'
                elif table_name.startswith(f'Self_assessment_form{old_safe_email}_{old_safe_school}'):
                    new_table_name = f'Self_assessment_form{new_safe_email}_{new_safe_school}'
                elif 'faculty_reviewed_form' in table_name:
                    # For faculty reviewed form tables, update the records but keep table name
                    update_faculty_reviewed_records(cursor, table_name, old_email, new_email, old_school, new_school)
                    continue
                else:
                    continue
                
                rename_and_update_table(cursor, table_name, new_table_name,
                                       old_email, new_email, old_school, new_school)
        
        conn.commit()
        print(f"Updated reviewer database tables for user: {old_email} -> {new_email}")
        
    except Exception as e:
        print(f"Error updating reviewer database: {e}")
        conn.rollback()
    finally:
        conn.close()

def update_student_feedback_tables(old_email, old_school, new_email, new_school):
    """Update tables in student feedback database"""
    conn = sqlite3.connect('StudentFeedback.db')
    cursor = conn.cursor()
    
    try:
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
        tables = cursor.fetchall()
        
        for table_tuple in tables:
            table_name = table_tuple[0]
            
            if table_name.startswith('student_feedback_'):
                # Update records in feedback tables
                try:
                    cursor.execute(f'''
                        UPDATE "{table_name}" 
                        SET faculty_email = ?, school = ?
                        WHERE faculty_email = ? AND school = ?
                    ''', (new_email, new_school, old_email, old_school))
                except sqlite3.OperationalError:
                    # Table might not have school column, try without it
                    try:
                        cursor.execute(f'''
                            UPDATE "{table_name}" 
                            SET faculty_email = ?
                            WHERE faculty_email = ?
                        ''', (new_email, old_email))
                    except sqlite3.OperationalError:
                        print(f"Could not update table {table_name}")
        
        conn.commit()
        print(f"Updated student feedback database for user: {old_email} -> {new_email}")
        
    except Exception as e:
        print(f"Error updating student feedback database: {e}")
        conn.rollback()
    finally:
        conn.close()

def update_faculty_student_review_tables(old_email, old_school, old_safe_email, old_safe_school,
                                        new_email, new_school, new_safe_email, new_safe_school):
    """Update tables in faculty student review database"""
    conn = sqlite3.connect('Faculty_Student_Review.db')
    cursor = conn.cursor()
    
    try:
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
        tables = cursor.fetchall()
        
        for table_tuple in tables:
            table_name = table_tuple[0]
            
            # Check if table contains old user information
            if old_safe_email in table_name or old_safe_school in table_name:
                # This is a user-specific table, rename it
                new_table_name = table_name.replace(old_safe_email, new_safe_email).replace(old_safe_school, new_safe_school)
                rename_and_update_table(cursor, table_name, new_table_name,
                                       old_email, new_email, old_school, new_school)
        
        conn.commit()
        print(f"Updated faculty student review database for user: {old_email} -> {new_email}")
        
    except Exception as e:
        print(f"Error updating faculty student review database: {e}")
        conn.rollback()
    finally:
        conn.close()

def rename_and_update_table(cursor, old_table_name, new_table_name, 
                           old_email, new_email, old_school, new_school):
    """Helper function to rename table and update records"""
    try:
        # Check if old table exists
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (old_table_name,))
        if not cursor.fetchone():
            return
        
        # If new table name is different, rename the table
        if old_table_name != new_table_name:
            # Check if new table already exists
            cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (new_table_name,))
            if cursor.fetchone():
                # New table exists, merge data instead of renaming
                merge_table_data(cursor, old_table_name, new_table_name, 
                               old_email, new_email, old_school, new_school)
                cursor.execute(f'DROP TABLE IF EXISTS "{old_table_name}"')
            else:
                # Rename table
                cursor.execute(f'ALTER TABLE "{old_table_name}" RENAME TO "{new_table_name}"')
                old_table_name = new_table_name
        
        # Update email and school fields in the table
        update_table_records(cursor, old_table_name, old_email, new_email, old_school, new_school)
        
    except Exception as e:
        print(f"Error renaming/updating table {old_table_name}: {e}")

def merge_table_data(cursor, source_table, target_table, old_email, new_email, old_school, new_school):
    """Merge data from source table to target table"""
    try:
        # Get all columns from source table
        cursor.execute(f'PRAGMA table_info("{source_table}")')
        columns = [row[1] for row in cursor.fetchall()]
        
        # Get all data from source table
        cursor.execute(f'SELECT * FROM "{source_table}"')
        rows = cursor.fetchall()
        
        # Update and insert each row
        for row in rows:
            # Convert row to dict for easier manipulation
            row_dict = dict(zip(columns, row))
            
            # Update email and school if they exist
            if 'email' in row_dict and row_dict['email'] == old_email:
                row_dict['email'] = new_email
            if 'school' in row_dict and row_dict['school'] == old_school:
                row_dict['school'] = new_school
            if 'schoolname' in row_dict and row_dict['schoolname'] == old_school:
                row_dict['schoolname'] = new_school
            
            # Insert into target table
            placeholders = ','.join(['?' for _ in columns])
            cursor.execute(f'INSERT INTO "{target_table}" ({",".join(columns)}) VALUES ({placeholders})', 
                          list(row_dict.values()))
        
    except Exception as e:
        print(f"Error merging table data: {e}")

def update_table_records(cursor, table_name, old_email, new_email, old_school, new_school):
    """Update email and school fields in table records"""
    try:
        # Get table schema
        cursor.execute(f'PRAGMA table_info("{table_name}")')
        columns = [row[1] for row in cursor.fetchall()]
        
        # Update email field if exists
        if 'email' in columns:
            cursor.execute(f'UPDATE "{table_name}" SET email = ? WHERE email = ?', 
                          (new_email, old_email))
        
        # Update school field if exists
        if 'school' in columns:
            cursor.execute(f'UPDATE "{table_name}" SET school = ? WHERE school = ?', 
                          (new_school, old_school))
        
        # Update schoolname field if exists (some tables use this)
        if 'schoolname' in columns:
            cursor.execute(f'UPDATE "{table_name}" SET schoolname = ? WHERE schoolname = ?', 
                          (new_school, old_school))
        
        # Update reviewer_school field if exists
        if 'reviewer_school' in columns:
            cursor.execute(f'UPDATE "{table_name}" SET reviewer_school = ? WHERE reviewer_school = ?', 
                          (new_school, old_school))
        
        # Update department field if exists (in some tables, school is stored as department)
        if 'department' in columns:
            cursor.execute(f'UPDATE "{table_name}" SET department = ? WHERE department = ?', 
                          (new_school, old_school))
        
    except Exception as e:
        print(f"Error updating records in table {table_name}: {e}")

def update_faculty_reviewed_records(cursor, table_name, old_email, new_email, old_school, new_school):
    """Update faculty reviewed form records"""
    try:
        # Update reviewer_email if it matches
        cursor.execute(f'''
            UPDATE "{table_name}" 
            SET reviewer_email = ?
            WHERE reviewer_email = ?
        ''', (new_email, old_email))
        
        # Update department field
        cursor.execute(f'''
            UPDATE "{table_name}" 
            SET department = ?
            WHERE department = ?
        ''', (new_school, old_school))
        
    except Exception as e:
        print(f"Error updating faculty reviewed records in {table_name}: {e}")

@app.route('/api/delete_user', methods=['POST'])
def delete_user():
    """Delete user and all associated data"""
    if 'email' not in session or session.get('dean_type') != 'Admin':
        return jsonify({'success': False, 'message': 'Unauthorized'})
    
    data = request.get_json()
    email = data.get('email')
    school = data.get('school')
    category = data.get('category')
    
    if not all([email, school, category]):
        return jsonify({'success': False, 'message': 'Missing required parameters'})
    
    try:
        # Delete all user-related data
        delete_all_user_data(email, school, category)
        return jsonify({'success': True, 'message': 'User and all associated data deleted successfully'})
        
    except Exception as e:
        return jsonify({'success': False, 'message': str(e)})

def update_user_related_tables(old_email, old_school, new_email, new_school):
    """Update all tables that reference the user when email/school changes"""
    old_safe_email = old_email.replace("@", "_").replace(".", "_")
    new_safe_email = new_email.replace("@", "_").replace(".", "_")
    old_safe_school = old_school.replace(" ", "_")
    new_safe_school = new_school.replace(" ", "_")
    
    # List of table patterns to update
    table_patterns = [
        'activities_{}_{}',
        'goals_{}_{}',
        'gtrmp_scores_{}_{}',
        'teaching_subjects'  # This one needs special handling
    ]
    
    # Update main database tables
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    try:
        # Get all table names
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
        all_tables = [row[0] for row in cursor.fetchall()]
        
        for table_name in all_tables:
            # Check if this table belongs to the user
            old_table_suffix = f"{old_safe_email}_{old_safe_school}"
            if old_table_suffix in table_name:
                new_table_name = table_name.replace(old_table_suffix, f"{new_safe_email}_{new_safe_school}")
                
                # Rename the table
                cursor.execute(f"ALTER TABLE {table_name} RENAME TO {new_table_name}")
                
                # Update email references within the table if it has an email column
                try:
                    cursor.execute(f"UPDATE {new_table_name} SET email = ? WHERE email = ?", (new_email, old_email))
                    cursor.execute(f"UPDATE {new_table_name} SET schoolname = ? WHERE schoolname = ?", (new_school, old_school))
                except sqlite3.OperationalError:
                    # Column might not exist, continue
                    pass
        
        # Update teaching_subjects table specifically
        cursor.execute('''
            UPDATE teaching_subjects 
            SET email = ?, school = ? 
            WHERE email = ? AND school = ?
        ''', (new_email, new_school, old_email, old_school))
        
        conn.commit()
    except Exception as e:
        conn.rollback()
        raise e
    finally:
        conn.close()
    
    # Update activity status database tables
    try:
        conn_status = sqlite3.connect('Activitystatus.db')
        cursor_status = conn_status.cursor()
        
        cursor_status.execute("SELECT name FROM sqlite_master WHERE type='table'")
        status_tables = [row[0] for row in cursor_status.fetchall()]
        
        for table_name in status_tables:
            old_table_suffix = f"{old_safe_email}_{old_safe_school}"
            if old_table_suffix in table_name:
                new_table_name = table_name.replace(old_table_suffix, f"{new_safe_email}_{new_safe_school}")
                
                # Rename the table
                cursor_status.execute(f"ALTER TABLE {table_name} RENAME TO {new_table_name}")
                
                # Update email references within the table
                try:
                    cursor_status.execute(f"UPDATE {new_table_name} SET email = ? WHERE email = ?", (new_email, old_email))
                    cursor_status.execute(f"UPDATE {new_table_name} SET schoolname = ? WHERE schoolname = ?", (new_school, old_school))
                except sqlite3.OperationalError:
                    pass
        
        conn_status.commit()
    except Exception as e:
        if 'conn_status' in locals():
            conn_status.rollback()
        # Continue even if status DB update fails
        pass
    finally:
        if 'conn_status' in locals():
            conn_status.close()
    
    # Update reviewer database tables
    try:
        conn_reviewer = sqlite3.connect('reviewer.db')
        cursor_reviewer = conn_reviewer.cursor()
        
        cursor_reviewer.execute("SELECT name FROM sqlite_master WHERE type='table'")
        reviewer_tables = [row[0] for row in cursor_reviewer.fetchall()]
        
        for table_name in reviewer_tables:
            old_table_suffix = f"{old_safe_email}_{old_safe_school}"
            if old_table_suffix in table_name:
                new_table_name = table_name.replace(old_table_suffix, f"{new_safe_email}_{new_safe_school}")
                
                # Rename the table
                cursor_reviewer.execute(f"ALTER TABLE {table_name} RENAME TO {new_table_name}")
                
                # Update email references within the table
                try:
                    cursor_reviewer.execute(f"UPDATE {new_table_name} SET reviewer_email = ? WHERE reviewer_email = ?", (new_email, old_email))
                    cursor_reviewer.execute(f"UPDATE {new_table_name} SET faculty_email = ? WHERE faculty_email = ?", (new_email, old_email))
                    cursor_reviewer.execute(f"UPDATE {new_table_name} SET department = ? WHERE department = ?", (new_school, old_school))
                except sqlite3.OperationalError:
                    pass
        
        conn_reviewer.commit()
    except Exception as e:
        if 'conn_reviewer' in locals():
            conn_reviewer.rollback()
        # Continue even if reviewer DB update fails
        pass
    finally:
        if 'conn_reviewer' in locals():
            conn_reviewer.close()

def delete_all_user_data(email, school, category):
    """Delete all data associated with a user"""
    safe_email = email.replace("@", "_").replace(".", "_")
    safe_school = school.replace(" ", "_")
    
    # Delete from main users table
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    try:
        if category in ['Dean', 'Vice Dean']:
            cursor.execute('DELETE FROM deans WHERE email = ? AND school = ? AND dean_type = ?', 
                         (email, school, category))
        else:
            cursor.execute('DELETE FROM employees WHERE email = ? AND school = ? AND category = ?', 
                         (email, school, category))
        
        # Delete teaching subjects
        cursor.execute('DELETE FROM teaching_subjects WHERE email = ? AND school = ?', (email, school))
        cursor.execute('DELETE FROM deleted_teaching_subjects WHERE email = ? AND school = ?', (email, school))
        
        # Delete activity notifications
        cursor.execute('DELETE FROM activity_notifications WHERE sender_email = ? AND sender_school = ?', 
                     (email, school))
        
        # Get all tables and delete user-specific tables
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table'")
        all_tables = [row[0] for row in cursor.fetchall()]
        
        for table_name in all_tables:
            table_suffix = f"{safe_email}_{safe_school}"
            if table_suffix in table_name:
                cursor.execute(f"DROP TABLE IF EXISTS {table_name}")
        
        conn.commit()
    except Exception as e:
        conn.rollback()
        raise e
    finally:
        conn.close()
    
    # Delete from activity status database
    try:
        conn_status = sqlite3.connect('Activitystatus.db')
        cursor_status = conn_status.cursor()
        
        cursor_status.execute("SELECT name FROM sqlite_master WHERE type='table'")
        status_tables = [row[0] for row in cursor_status.fetchall()]
        
        for table_name in status_tables:
            table_suffix = f"{safe_email}_{safe_school}"
            if table_suffix in table_name:
                cursor_status.execute(f"DROP TABLE IF EXISTS {table_name}")
        
        conn_status.commit()
    except Exception as e:
        if 'conn_status' in locals():
            conn_status.rollback()
        # Continue even if this fails
        pass
    finally:
        if 'conn_status' in locals():
            conn_status.close()
    
    # Delete from reviewer database
    try:
        conn_reviewer = sqlite3.connect('reviewer.db')
        cursor_reviewer = conn_reviewer.cursor()
        
        cursor_reviewer.execute("SELECT name FROM sqlite_master WHERE type='table'")
        reviewer_tables = [row[0] for row in cursor_reviewer.fetchall()]
        
        for table_name in reviewer_tables:
            table_suffix = f"{safe_email}_{safe_school}"
            if table_suffix in table_name:
                cursor_reviewer.execute(f"DROP TABLE IF EXISTS {table_name}")
            else:
                # Remove user from other reviewer tables
                try:
                    cursor_reviewer.execute(f"DELETE FROM {table_name} WHERE faculty_email = ? OR reviewer_email = ?", 
                                          (email, email))
                except sqlite3.OperationalError:
                    # Table might not have these columns
                    pass
        
        conn_reviewer.commit()
    except Exception as e:
        if 'conn_reviewer' in locals():
            conn_reviewer.rollback()
        # Continue even if this fails
        pass
    finally:
        if 'conn_reviewer' in locals():
            conn_reviewer.close()
    
    # Delete from student feedback database
    try:
        conn_feedback = sqlite3.connect('StudentFeedback.db')
        cursor_feedback = conn_feedback.cursor()
        
        cursor_feedback.execute("SELECT name FROM sqlite_master WHERE type='table'")
        feedback_tables = [row[0] for row in cursor_feedback.fetchall()]
        
        for table_name in feedback_tables:
            try:
                cursor_feedback.execute(f"DELETE FROM {table_name} WHERE faculty_email = ?", (email,))
            except sqlite3.OperationalError:
                # Table might not have faculty_email column
                pass
        
        conn_feedback.commit()
    except Exception as e:
        if 'conn_feedback' in locals():
            conn_feedback.rollback()
        # Continue even if this fails
        pass
    finally:
        if 'conn_feedback' in locals():
            conn_feedback.close()
    
    # Delete from faculty student review database
    try:
        conn_fsr = sqlite3.connect('Faculty_Student_Review.db')
        cursor_fsr = conn_fsr.cursor()
        
        cursor_fsr.execute("SELECT name FROM sqlite_master WHERE type='table'")
        fsr_tables = [row[0] for row in cursor_fsr.fetchall()]
        
        for table_name in fsr_tables:
            if safe_email in table_name:
                cursor_fsr.execute(f"DROP TABLE IF EXISTS {table_name}")
        
        conn_fsr.commit()
    except Exception as e:
        if 'conn_fsr' in locals():
            conn_fsr.rollback()
        # Continue even if this fails
        pass
    finally:
        if 'conn_fsr' in locals():
            conn_fsr.close()
    
    # Delete user files
    try:
        import shutil
        user_folder = os.path.join(app.config['UPLOAD_FOLDER'], sanitize_email(email))
        if os.path.exists(user_folder):
            shutil.rmtree(user_folder)
    except Exception as e:
        # Continue even if file deletion fails
        pass

@app.route('/download_self_assessment_excel/<email>/<school>')
def download_self_assessment_excel(email, school):
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
    
    academic_year = request.args.get('academic_year', get_current_academic_year())
    
    # Create table name for current user
    table_name = f'Self_assessment_form{email.replace("@", "_").replace(".", "_")}_{school}'
    
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    try:
        # Check if table exists
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (table_name,))
        if not cursor.fetchone():
            flash('No self-assessment data found.', 'warning')
            return redirect('/dashboard/dean')
        
        # Query data with academic year filter
        query = f"SELECT * FROM {table_name}"
        params = []
        if academic_year:
            start_year, end_year = academic_year.split('-')
            start_date = f"{start_year}-07-01"
            end_date = f"{end_year}-06-30"
            query += " WHERE created_at BETWEEN ? AND ?"
            params = [start_date, end_date]
        
        cursor.execute(query, params)
        rows = cursor.fetchall()
        columns = [desc[0] for desc in cursor.description]
        
        if not rows:
            flash('No self-assessment data found for the selected academic year.', 'warning')
            return redirect('/dashboard/dean')
        
        df = pd.DataFrame(rows, columns=columns)
        
        # Create Excel file
        excel_bytes = io.BytesIO()
        
        if 'course_name' in df.columns and 'created_at' in df.columns:
            # Group by subject name and month
            with pd.ExcelWriter(excel_bytes, engine='openpyxl') as writer:
                subject_groups = df.groupby('course_name')
                
                for subject_name, subject_df in subject_groups:
                    safe_sheet_name = str(subject_name)[:31] if subject_name else "Unknown"
                    
                    # Group by month
                    month_groups = subject_df.copy()
                    month_groups['Month'] = pd.to_datetime(month_groups['created_at']).dt.strftime('%B')
                    months = month_groups['Month'].unique()
                    
                    ws = None
                    for idx, month in enumerate(sorted(months, key=lambda m: pd.to_datetime(m, format='%B').month)):
                        month_df = month_groups[month_groups['Month'] == month].drop(columns=['Month'])
                        startrow = 0 if idx == 0 else ws.max_row + 2
                        
                        # Write month title
                        month_title = f"{month} {academic_year}"
                        month_df_to_write = month_df.copy()
                        month_df_to_write.reset_index(drop=True, inplace=True)
                        
                        # Write data to Excel
                        month_df_to_write.to_excel(writer, sheet_name=safe_sheet_name, startrow=startrow+1, index=False)
                        ws = writer.sheets[safe_sheet_name]
                        
                        # Format month title
                        endcol = len(month_df_to_write.columns)
                        ws.merge_cells(start_row=startrow+1, start_column=1, end_row=startrow+1, end_column=endcol)
                        ws.cell(row=startrow+1, column=1).value = month_title
                        ws.cell(row=startrow+1, column=1).font = ws.cell(row=startrow+1, column=1).font.copy(bold=True)
                        
                        # Add month average for 'overall_score'
                        if 'overall_score' in month_df_to_write.columns and not month_df_to_write.empty:
                            avg = month_df_to_write['overall_score'].astype(float).mean()
                            ws.cell(row=ws.max_row+1, column=1).value = f"Month Average: {avg:.2f}"
                            ws.cell(row=ws.max_row+1, column=1).font = ws.cell(row=ws.max_row+1, column=1).font.copy(bold=True)
        else:
            # Simple export if no course_name or created_at
            with pd.ExcelWriter(excel_bytes, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name='Self Assessment Data', index=False)
        
        excel_bytes.seek(0)
        
        # Create filename
        timestamp = pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')
        safe_email = email.replace('@', '_').replace('.', '_')
        filename = f"Self_Assessment_{safe_email}_{academic_year}_{timestamp}.xlsx"
        
        return send_file(
            excel_bytes,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        flash(f'Error generating download: {str(e)}', 'error')
        return redirect('/dashboard/dean')
    finally:
        conn.close()

@app.route('/download_self_assessment_excel_Vice/<email>/<school>')
def download_self_assessment_excel_Vice(email, school):
    if 'email' not in session:
        flash('Please log in first.', 'error')
        return redirect('/login')
    
    academic_year = request.args.get('academic_year', get_current_academic_year())
    
    # Create table name for current user
    table_name = f'Self_assessment_form{email.replace("@", "_").replace(".", "_")}_{school}'
    
    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    
    try:
        # Check if table exists
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name=?", (table_name,))
        if not cursor.fetchone():
            flash('No self-assessment data found.', 'warning')
            return redirect('/dashboard/associate_dean')
        
        # Query data with academic year filter
        query = f"SELECT * FROM {table_name}"
        params = []
        if academic_year:
            start_year, end_year = academic_year.split('-')
            start_date = f"{start_year}-07-01"
            end_date = f"{end_year}-06-30"
            query += " WHERE created_at BETWEEN ? AND ?"
            params = [start_date, end_date]
        
        cursor.execute(query, params)
        rows = cursor.fetchall()
        columns = [desc[0] for desc in cursor.description]
        
        if not rows:
            flash('No self-assessment data found for the selected academic year.', 'warning')
            return redirect('/dashboard/associate_dean')
        
        df = pd.DataFrame(rows, columns=columns)
        
        # Create Excel file
        excel_bytes = io.BytesIO()
        
        if 'course_name' in df.columns and 'created_at' in df.columns:
            # Group by subject name and month
            with pd.ExcelWriter(excel_bytes, engine='openpyxl') as writer:
                subject_groups = df.groupby('course_name')
                
                for subject_name, subject_df in subject_groups:
                    safe_sheet_name = str(subject_name)[:31] if subject_name else "Unknown"
                    
                    # Group by month
                    month_groups = subject_df.copy()
                    month_groups['Month'] = pd.to_datetime(month_groups['created_at']).dt.strftime('%B')
                    months = month_groups['Month'].unique()
                    
                    ws = None
                    for idx, month in enumerate(sorted(months, key=lambda m: pd.to_datetime(m, format='%B').month)):
                        month_df = month_groups[month_groups['Month'] == month].drop(columns=['Month'])
                        startrow = 0 if idx == 0 else ws.max_row + 2
                        
                        # Write month title
                        month_title = f"{month} {academic_year}"
                        month_df_to_write = month_df.copy()
                        month_df_to_write.reset_index(drop=True, inplace=True)
                        
                        # Write data to Excel
                        month_df_to_write.to_excel(writer, sheet_name=safe_sheet_name, startrow=startrow+1, index=False)
                        ws = writer.sheets[safe_sheet_name]
                        
                        # Format month title
                        endcol = len(month_df_to_write.columns)
                        ws.merge_cells(start_row=startrow+1, start_column=1, end_row=startrow+1, end_column=endcol)
                        ws.cell(row=startrow+1, column=1).value = month_title
                        ws.cell(row=startrow+1, column=1).font = ws.cell(row=startrow+1, column=1).font.copy(bold=True)
                        
                        # Add month average for 'overall_score'
                        if 'overall_score' in month_df_to_write.columns and not month_df_to_write.empty:
                            avg = month_df_to_write['overall_score'].astype(float).mean()
                            ws.cell(row=ws.max_row+1, column=1).value = f"Month Average: {avg:.2f}"
                            ws.cell(row=ws.max_row+1, column=1).font = ws.cell(row=ws.max_row+1, column=1).font.copy(bold=True)
        else:
            # Simple export if no course_name or created_at
            with pd.ExcelWriter(excel_bytes, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name='Self Assessment Data', index=False)
        
        excel_bytes.seek(0)
        
        # Create filename
        timestamp = pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')
        safe_email = email.replace('@', '_').replace('.', '_')
        filename = f"Self_Assessment_{safe_email}_{academic_year}_{timestamp}.xlsx"
        
        return send_file(
            excel_bytes,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        flash(f'Error generating download: {str(e)}', 'error')
        return redirect('/dashboard/associate_dean')
    finally:
        conn.close()

@app.route('/download_self_assessment_zip_DV')
def download_self_assessment_zip_DV():
    from flask import send_file, request

    academic_year = request.args.get('academic_year')
    school = request.args.get('school', 'All')
    print(f"Downloading self assessment forms for academic year: {academic_year}, school: {school}")

    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'Self_assessment_form%'")
    tables = [row[0] for row in cursor.fetchall()]
    conn.close()

    memory_file = io.BytesIO()
    with zipfile.ZipFile(memory_file, 'w', zipfile.ZIP_DEFLATED) as zf:
        for table in tables:
            if school != 'All' and not table.endswith(f"_{school}"):
                continue
            conn = sqlite3.connect('reviewer.db')
            cursor = conn.cursor()
            query = f"SELECT * FROM {table}"
            params = []
            if academic_year:
                start_year, end_year = academic_year.split('-')
                start_date = f"{start_year}-07-01"
                end_date = f"{end_year}-06-30"
                query += " WHERE created_at BETWEEN ? AND ?"
                params = [start_date, end_date]
            cursor.execute(query, params)
            rows = cursor.fetchall()
            columns = [desc[0] for desc in cursor.description]
            conn.close()
            if not rows:
                continue
                
            # SANITIZE ALL STRING FIELDS
            sanitized_rows = []
            for row in rows:
                sanitized_row = []
                for value in row:
                    if isinstance(value, str):
                        sanitized_row.append(sanitize_string(value))
                    else:
                        sanitized_row.append(value)
                sanitized_rows.append(sanitized_row)
            
            df = pd.DataFrame(sanitized_rows, columns=columns)
            if 'course_name' in df.columns and 'created_at' in df.columns:
                # Group by subject name
                subject_groups = df.groupby('course_name')
                excel_bytes = io.BytesIO()
                with pd.ExcelWriter(excel_bytes, engine='openpyxl') as writer:
                    for subject_name, subject_df in subject_groups:
                        # SANITIZE subject name for sheet name
                        safe_sheet_name = sanitize_string(str(subject_name)) if subject_name else "Unknown"
                        safe_sheet_name = safe_sheet_name[:31]  # Excel sheet name limit
                        # Clean sheet name for Excel compatibility
                        safe_sheet_name = clean_sheet_name(safe_sheet_name)
                        
                        month_groups = subject_df.copy()
                        month_groups['Month'] = pd.to_datetime(month_groups['created_at']).dt.strftime('%B')
                        months = month_groups['Month'].unique()
                        ws = None
                        for idx, month in enumerate(sorted(months, key=lambda m: pd.to_datetime(m, format='%B').month)):
                            month_df = month_groups[month_groups['Month'] == month].drop(columns=['Month'])
                            startrow = 0 if idx == 0 else ws.max_row + 2
                            month_title = sanitize_string(f"{month}")  # SANITIZE month title
                            month_df_to_write = month_df.copy()
                            month_df_to_write.reset_index(drop=True, inplace=True)
                            
                            # SANITIZE ALL CELL VALUES BEFORE WRITING TO EXCEL
                            for col in month_df_to_write.columns:
                                month_df_to_write[col] = month_df_to_write[col].apply(
                                    lambda x: sanitize_string(x) if isinstance(x, str) else x
                                )
                            
                            month_df_to_write.to_excel(writer, sheet_name=safe_sheet_name, startrow=startrow+1, index=False)
                            ws = writer.sheets[safe_sheet_name]
                            endcol = len(month_df_to_write.columns) - 1
                            ws.merge_cells(start_row=startrow+1, start_column=1, end_row=startrow+1, end_column=endcol+1)
                            ws.cell(row=startrow+1, column=1).value = month_title
                            ws.cell(row=startrow+1, column=1).font = ws.cell(row=startrow+1, column=1).font.copy(bold=True)
                            # Month average for 'overall_score'
                            if 'overall_score' in month_df_to_write.columns and not month_df_to_write.empty:
                                avg = month_df_to_write['overall_score'].astype(float).mean()
                                ws.cell(row=ws.max_row+1, column=1).value = f"Month Average: {avg:.2f}"
                                ws.cell(row=ws.max_row, column=1).font = ws.cell(row=ws.max_row, column=1).font.copy(bold=True)
                excel_bytes.seek(0)
                # SANITIZE table name for filename
                safe_table_name = sanitize_string(table)
                zf.writestr(f"{safe_table_name}_SelfAssessment.xlsx", excel_bytes.read())
            else:
                # If no course_name or created_at, just write all to one sheet
                excel_bytes = io.BytesIO()
                with pd.ExcelWriter(excel_bytes, engine='openpyxl') as writer:
                    # SANITIZE ALL CELL VALUES
                    for col in df.columns:
                        df[col] = df[col].apply(
                            lambda x: sanitize_string(x) if isinstance(x, str) else x
                        )
                    df.to_excel(writer, index=False)
                excel_bytes.seek(0)
                # SANITIZE table name for filename
                safe_table_name = sanitize_string(table)
                zf.writestr(f"{safe_table_name}_SelfAssessment.xlsx", excel_bytes.read())

    memory_file.seek(0)
    # SANITIZE filename components
    safe_academic_year = sanitize_string(academic_year) if academic_year else "Unknown"
    safe_school = sanitize_string(school) if school else "Unknown"
    timestamp = pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')
    filename = f"SelfAssessmentReports_{safe_academic_year}_{safe_school}_{timestamp}.zip"
    return send_file(memory_file, as_attachment=True, download_name=filename, mimetype='application/zip')


@app.route('/download_self_assessment_zip_ViceD')
def download_self_assessment_zip_ViceD():
    from flask import send_file, request

    academic_year = request.args.get('academic_year')
    school = request.args.get('school', 'All')
    print(f"Downloading self assessment forms for academic year: {academic_year}, school: {school}")

    # Get all teaching faculty emails for the school (exclude Vice Deans)
    conn_users = sqlite3.connect('database.db')
    cursor_users = conn_users.cursor()
    
    # Get only teaching employees for the specified school
    cursor_users.execute('SELECT email FROM employees WHERE school = ? AND category = "teaching"', (school,))
    teaching_emails = [row[0] for row in cursor_users.fetchall()]
    conn_users.close()
    
    print(f"Found {len(teaching_emails)} teaching faculty in school {school}")

    conn = sqlite3.connect('reviewer.db')
    cursor = conn.cursor()
    cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE 'Self_assessment_form%'")
    all_tables = [row[0] for row in cursor.fetchall()]
    
    # Filter tables to only include teaching faculty from the specified school
    tables = []
    for table in all_tables:
        # Extract email from table name: Self_assessment_form{email}_{school}
        # Table format: Self_assessment_form{sanitized_email}_{sanitized_school}
        table_parts = table.replace('Self_assessment_form', '').split('_')
        if len(table_parts) >= 2:
            # Reconstruct email from sanitized format
            sanitized_email_part = '_'.join(table_parts[:-1])  # Everything except last part (school)
            
            # Convert back from sanitized format to actual email
            for teaching_email in teaching_emails:
                sanitized_teaching_email = teaching_email.replace("@", "_").replace(".", "_")
                if sanitized_email_part == sanitized_teaching_email:
                    tables.append(table)
                    break
    
    print(f"Filtered to {len(tables)} tables for teaching faculty")
    conn.close()

    memory_file = io.BytesIO()
    with zipfile.ZipFile(memory_file, 'w', zipfile.ZIP_DEFLATED) as zf:
        for table in tables:
            try:
                # Extract email from table name for filename
                table_parts = table.replace('Self_assessment_form', '').split('_')
                sanitized_email_part = '_'.join(table_parts[:-1])
                
                # Find the actual email for this table
                actual_email = None
                for teaching_email in teaching_emails:
                    sanitized_teaching_email = teaching_email.replace("@", "_").replace(".", "_")
                    if sanitized_email_part == sanitized_teaching_email:
                        actual_email = teaching_email
                        break
                
                if not actual_email:
                    continue
                
                # Get faculty name for better filename
                conn_name = sqlite3.connect('database.db')
                cursor_name = conn_name.cursor()
                cursor_name.execute('SELECT name FROM employees WHERE email = ? AND school = ?', (actual_email, school))
                name_result = cursor_name.fetchone()
                faculty_name = name_result[0] if name_result else actual_email.split('@')[0]
                conn_name.close()
                
                # Generate Excel file for this faculty
                output = io.BytesIO()
                
                conn_data = sqlite3.connect('reviewer.db')
                cursor_data = conn_data.cursor()
                
                # Parse academic year for filtering
                if academic_year and academic_year != 'All':
                    try:
                        start_year, end_year = academic_year.split('-')
                        start_date = f"{start_year}-07-01"
                        end_date = f"{end_year}-06-30"
                        
                        cursor_data.execute(f'''
                            SELECT * FROM {table} 
                            WHERE created_at >= ? AND created_at <= ?
                            ORDER BY created_at DESC
                        ''', (start_date, end_date))
                    except:
                        cursor_data.execute(f'SELECT * FROM {table} ORDER BY created_at DESC')
                else:
                    cursor_data.execute(f'SELECT * FROM {table} ORDER BY created_at DESC')
                
                rows = cursor_data.fetchall()
                
                if rows:
                    # Get column names
                    cursor_data.execute(f"PRAGMA table_info({table})")
                    columns = [row[1] for row in cursor_data.fetchall()]
                    
                    # SANITIZE ALL STRING FIELDS IN ROWS
                    sanitized_rows = []
                    for row in rows:
                        sanitized_row = []
                        for value in row:
                            if isinstance(value, str):
                                sanitized_row.append(sanitize_string(value))
                            else:
                                sanitized_row.append(value)
                        sanitized_rows.append(sanitized_row)
                    
                    # Create DataFrame and Excel file with sanitized data
                    df = pd.DataFrame(sanitized_rows, columns=columns)
                    
                    # SANITIZE ALL CELL VALUES AGAIN
                    for col in df.columns:
                        df[col] = df[col].apply(
                            lambda x: sanitize_string(x) if isinstance(x, str) else x
                        )
                    
                    # Format created_at column if it exists
                    if 'created_at' in df.columns:
                        df['created_at'] = pd.to_datetime(df['created_at']).dt.strftime('%Y-%m-%d %H:%M:%S')
                    
                    with pd.ExcelWriter(output, engine='openpyxl') as writer:
                        df.to_excel(writer, sheet_name='Self Assessment Data', index=False)
                        
                        # Add summary sheet
                        if not df.empty and 'overall_score' in df.columns:
                            summary_data = {
                                'Metric': ['Total Submissions', 'Average Overall Score', 'Highest Score', 'Lowest Score'],
                                'Value': [
                                    len(df),
                                    round(df['overall_score'].mean(), 2) if 'overall_score' in df.columns else 'N/A',
                                    df['overall_score'].max() if 'overall_score' in df.columns else 'N/A',
                                    df['overall_score'].min() if 'overall_score' in df.columns else 'N/A'
                                ]
                            }
                            summary_df = pd.DataFrame(summary_data)
                            summary_df.to_excel(writer, sheet_name='Summary', index=False)
                    
                    output.seek(0)
                    
                    # Add to ZIP with proper filename - SANITIZE NAMES
                    safe_faculty_name = sanitize_string("".join(c for c in faculty_name if c.isalnum() or c in (' ', '-', '_')).rstrip())
                    safe_email = sanitize_string(actual_email.split('@')[0])
                    safe_academic_year = sanitize_string(academic_year) if academic_year else "Unknown"
                    filename = f"{safe_faculty_name}_{safe_email}_SelfAssessment_{safe_academic_year}.xlsx"
                    
                    zf.writestr(filename, output.getvalue())
                    print(f"Added {filename} to ZIP")
                
                conn_data.close()
                
            except Exception as e:
                print(f"Error processing table {table}: {str(e)}")
                continue

    memory_file.seek(0)
    
    if len(tables) == 0:
        flash(f'No self-assessment data found for teaching faculty in {school} for academic year {academic_year}', 'warning')
        return redirect(request.referrer)
    
    # SANITIZE final filename components
    safe_school = sanitize_string(school) if school else "Unknown"
    safe_academic_year = sanitize_string(academic_year) if academic_year else "Unknown"
    timestamp = pd.Timestamp.now().strftime('%Y%m%d_%H%M%S')
    filename = f"TeachingFaculty_SelfAssessmentReports_{safe_school}_{safe_academic_year}_{timestamp}.zip"
    return send_file(memory_file, as_attachment=True, download_name=filename, mimetype='application/zip')


@app.route('/download_student_engagement_reports/<email>/<school>')
def download_student_engagement_reports(email, school):
    """Download all student engagement reports for a specific faculty member"""
    if 'email' not in session:
        flash('Please log in to access this feature.', 'error')
        return redirect('/login')
    
    academic_year = request.args.get('academic_year', get_current_academic_year())
    
    # Validate academic year
    if academic_year < "2025-2026":
        flash('Academic year must be 2025-2026 or later.', 'error')
        return redirect(request.referrer or '/')
    
    try:
        # Get all teaching subjects for this faculty member
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        
        # Parse academic year to get date range
        start_year, end_year = academic_year.split('-')
        start_date = f"{start_year}-07-01"
        end_date = f"{end_year}-06-30"
        
        # Get subjects taught by this faculty during the academic year
        cursor.execute('''
            SELECT DISTINCT subject_name, subject_code 
            FROM teaching_subjects 
            WHERE email = ? AND school = ? 
            AND ((start_date <= ? AND end_date >= ?) OR 
                 (start_date >= ? AND start_date <= ?))
            ORDER BY subject_name
        ''', (email, school, end_date, start_date, start_date, end_date))
        
        subjects = cursor.fetchall()
        conn.close()
        
        if not subjects:
            flash('No teaching subjects found for this faculty member in the specified academic year.', 'warning')
            return redirect(request.referrer or '/')
        
        # Create ZIP file in memory
        memory_file = io.BytesIO()
        
        with zipfile.ZipFile(memory_file, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for subject_name, subject_code in subjects:
                # Generate student engagement report for each subject
                try:
                    report_data = generate_student_engagement_report(email, school, subject_name, subject_code, academic_year)
                    
                    if report_data:
                        # Create filename for this subject
                        safe_subject_name = subject_name.replace(' ', '_').replace('/', '_')
                        safe_subject_code = subject_code.replace(' ', '_').replace('/', '_')
                        filename = f"{safe_subject_name}_{safe_subject_code}_StudentEngagement.xlsx"
                        
                        # Add to ZIP
                        zipf.writestr(filename, report_data)
                        
                except Exception as e:
                    print(f"Error generating report for {subject_name} ({subject_code}): {e}")
                    continue
        
        memory_file.seek(0)
        
        # Create download filename
        safe_email = email.replace('@', '_').replace('.', '_')
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        download_filename = f"StudentEngagement_{safe_email}_{academic_year}_{timestamp}.zip"
        
        return send_file(
            memory_file,
            as_attachment=True,
            download_name=download_filename,
            mimetype='application/zip'
        )
        
    except Exception as e:
        print(f"Error generating student engagement reports: {e}")
        flash('Error generating student engagement reports. Please try again.', 'error')
        return redirect(request.referrer or '/')

def generate_student_engagement_report(email, school, subject_name, subject_code, academic_year):
    """Generate Excel report for student engagement for a specific subject in the exact format shown"""
    try:
        # Parse academic year to get date range
        start_year, end_year = academic_year.split('-')
        start_date = f"{start_year}-07-01"
        end_date = f"{end_year}-06-30"
        
        # Create table name that matches the actual database structure
        safe_email = email.replace('@', '_').replace('.', '_')
        safe_school = school.replace(' ', '_')
        safe_subject_name = subject_name.replace(' ', '_').replace('/', '_').replace('-', '_')
        safe_subject_code = subject_code.replace('-', '_').replace(' ', '_')
        
        # Get student engagement data
        conn = sqlite3.connect('Faculty_Student_Review.db')
        cursor = conn.cursor()
        
        # Find the exact table name by searching
        cursor.execute("SELECT name FROM sqlite_master WHERE type='table' AND name LIKE ?", 
                      (f"%{safe_email}%{safe_school}%",))
        existing_tables = [row[0] for row in cursor.fetchall()]
        
        print(f"Looking for tables matching email: {email}, school: {school}")
        print(f"Subject: {subject_name} ({subject_code})")
        print(f"Found existing tables: {existing_tables}")
        
        # Find the matching table
        matching_table = None
        for table in existing_tables:
            if (safe_subject_name.lower() in table.lower() or 
                safe_subject_code.lower() in table.lower() or
                subject_name.replace(' ', '').lower() in table.replace('_', '').lower()):
                matching_table = table
                print(f"Found matching table: {matching_table}")
                break
        
        if not matching_table:
            print(f"No matching table found for {subject_name} ({subject_code})")
            conn.close()
            return None
        
        # Get data within academic year date range
        cursor.execute(f'''
            SELECT * FROM "{matching_table}"
            WHERE submitted_date >= ? AND submitted_date <= ?
            ORDER BY student_name, submitted_date DESC
        ''', (start_date, end_date))
        
        rows = cursor.fetchall()
        
        if not rows:
            print(f"No student engagement data found for {subject_name} ({subject_code}) in academic year {academic_year}")
            conn.close()
            return None
        
        # Get column names
        cursor.execute(f'PRAGMA table_info("{matching_table}")')
        columns = [row[1] for row in cursor.fetchall()]
        
        # Get student count from students list table
        students_table = f"{safe_email}_{safe_school}_students_list"
        try:
            cursor.execute(f'SELECT COUNT(*) FROM "{students_table}" WHERE subject_name = ? AND subject_code = ?', 
                         (subject_name, subject_code))
            total_students = cursor.fetchone()[0]
        except:
            total_students = len(set(row[columns.index('student_name')] for row in rows if 'student_name' in columns))
        
        conn.close()
        
        # Create DataFrame
        df = pd.DataFrame(rows, columns=columns)
        
        # Create Excel file in memory
        from openpyxl import Workbook
        from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
        
        wb = Workbook()
        ws = wb.active
        ws.title = f"{subject_name}_{subject_code}_{datetime.now().strftime('%B_%Y')}"
        
        # Set up styles
        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="0066CC", end_color="0066CC", fill_type="solid")
        student_name_font = Font(bold=True)
        border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )
        
        current_row = 1
        
        # Add subject information header
        ws.cell(row=current_row, column=1, value=f"Subject Name: {subject_name}")
        ws.cell(row=current_row, column=1).font = Font(bold=True)
        current_row += 1
        
        ws.cell(row=current_row, column=1, value=f"Subject Code: {subject_code}")
        ws.cell(row=current_row, column=1).font = Font(bold=True)
        current_row += 1
        
        ws.cell(row=current_row, column=1, value=f"Number of Students: {total_students}")
        ws.cell(row=current_row, column=1).font = Font(bold=True)
        current_row += 2  # Extra space
        
        # Group data by student
        df['submitted_month'] = pd.to_datetime(df['submitted_date']).dt.strftime('%B_%Y')
        student_groups = df.groupby('student_name')
        
        # Define the column headers for the data (exclude id and calculated fields)
        data_columns = [col for col in df.columns if col not in ['id', 'student_name', 'submitted_month']]
        
        for student_name, student_df in student_groups:
            # Calculate monthly average for this student
            if 'final_score' in student_df.columns:
                monthly_avg = round(student_df['final_score'].mean(), 0)
            else:
                monthly_avg = 0
            
            # Student Name row
            ws.cell(row=current_row, column=1, value="Student Name")
            ws.cell(row=current_row, column=1).font = student_name_font
            ws.cell(row=current_row, column=2, value="Monthly Average")
            ws.cell(row=current_row, column=2).font = student_name_font
            current_row += 1
            
            # Student name and monthly average
            ws.cell(row=current_row, column=1, value=student_name)
            ws.cell(row=current_row, column=2, value=monthly_avg)
            current_row += 1
            
            # Add data headers
            for col_idx, column_name in enumerate(data_columns, 1):
                cell = ws.cell(row=current_row, column=col_idx, value=column_name)
                cell.font = header_font
                cell.fill = header_fill
                cell.border = border
            current_row += 1
            
            # Add student's assessment data
            for _, row_data in student_df.iterrows():
                for col_idx, column_name in enumerate(data_columns, 1):
                    value = row_data[column_name] if pd.notna(row_data[column_name]) else ''
                    cell = ws.cell(row=current_row, column=col_idx, value=value)
                    cell.border = border
                current_row += 1
            
            # Add empty row for spacing between students
            current_row += 1
        
        # Auto-adjust column widths
        for column in ws.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            # Set width with reasonable bounds
            adjusted_width = min(max(max_length + 2, 10), 50)
            ws.column_dimensions[column_letter].width = adjusted_width
        
        # Save to bytes
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        
        return output.getvalue()
        
    except Exception as e:
        print(f"Error generating student engagement report: {e}")
        return None
    
@app.route('/download_all_student_engagement_zip')
def download_all_student_engagement_zip():
    """Download all student engagement reports for all faculty in a school"""
    if 'email' not in session:
        flash('Please log in to access this feature.', 'error')
        return redirect('/login')
    
    academic_year = request.args.get('academic_year', get_current_academic_year())
    school = request.args.get('school')
    
    if not school:
        flash('School parameter is required.', 'error')
        return redirect(request.referrer or '/')
    
    try:
        # Get all faculty members in the school
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        
        # Get teaching employees
        cursor.execute('SELECT email, name FROM employees WHERE school = ? AND category = "teaching"', (school,))
        teaching_faculty = cursor.fetchall()
        
        # Get deans (if they teach)
        cursor.execute('SELECT email, ADname FROM deans WHERE school = ?', (school,))
        dean_faculty = cursor.fetchall()
        
        conn.close()
        
        all_faculty = teaching_faculty + dean_faculty
        
        if not all_faculty:
            flash('No faculty found in the specified school.', 'warning')
            return redirect(request.referrer or '/')
        
        # Create ZIP file in memory
        memory_file = io.BytesIO()
        
        with zipfile.ZipFile(memory_file, 'w', zipfile.ZIP_DEFLATED) as zipf:
            for faculty_email, faculty_name in all_faculty:
                # Get all subjects for this faculty
                conn = sqlite3.connect('database.db')
                cursor = conn.cursor()
                
                # Parse academic year to get date range
                start_year, end_year = academic_year.split('-')
                start_date = f"{start_year}-07-01"
                end_date = f"{end_year}-06-30"
                
                cursor.execute('''
                    SELECT DISTINCT subject_name, subject_code 
                    FROM teaching_subjects 
                    WHERE email = ? AND school = ? 
                    AND ((start_date <= ? AND end_date >= ?) OR 
                         (start_date >= ? AND start_date <= ?))
                ''', (faculty_email, school, end_date, start_date, start_date, end_date))
                
                subjects = cursor.fetchall()
                conn.close()
                
                for subject_name, subject_code in subjects:
                    try:
                        report_data = generate_student_engagement_report(faculty_email, school, subject_name, subject_code, academic_year)
                        
                        if report_data:
                            # Create folder structure: Faculty_Name/Subject_Code_StudentEngagement.xlsx
                            safe_faculty_name = faculty_name.replace(' ', '_').replace('/', '_')
                            safe_subject_name = subject_name.replace(' ', '_').replace('/', '_')
                            safe_subject_code = subject_code.replace(' ', '_').replace('/', '_')
                            
                            filename = f"{safe_faculty_name}/{safe_subject_name}_{safe_subject_code}_StudentEngagement.xlsx"
                            zipf.writestr(filename, report_data)
                            
                    except Exception as e:
                        print(f"Error generating report for {faculty_email} - {subject_name}: {e}")
                        continue
        
        memory_file.seek(0)
        
        # Create download filename
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        download_filename = f"StudentEngagement_All_{school}_{academic_year}_{timestamp}.zip"
        
        return send_file(
            memory_file,
            as_attachment=True,
            download_name=download_filename,
            mimetype='application/zip'
        )
        
    except Exception as e:
        print(f"Error generating all student engagement reports: {e}")
        flash('Error generating student engagement reports. Please try again.', 'error')
        return redirect(request.referrer or '/')
    
@app.route('/download_kra_report/<email>/<school>/<category>')
def download_kra_report(email, school, category):
    """Download KRA report for a specific employee"""
    if 'email' not in session:
        return redirect('/login')
    
    academic_year = request.args.get('academic_year', get_current_academic_year())
    
    # Validate academic year
    if academic_year < "2025-2026":
        flash('Academic year must be 2025-2026 or later.', 'error')
        return redirect(request.referrer or '/dashboard/dean')
    
    try:
        # Generate Excel report
        output = io.BytesIO()
        workbook = openpyxl.Workbook()
        worksheet = workbook.active
        worksheet.title = f"KRA Report {academic_year}"
        
        # Add header information
        worksheet['A1'] = 'Woxsen University - KRA Report'
        worksheet['A1'].font = openpyxl.styles.Font(bold=True, size=16)
        worksheet['A3'] = f'Employee Email: {email}'
        worksheet['A4'] = f'School: {school}'
        worksheet['A5'] = f'Category: {category}'
        worksheet['A6'] = f'Academic Year: {academic_year}'
        worksheet['A7'] = f'Generated On: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}'
        
        # Get activities data
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        try:
            cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? AND academic_Year = ? ORDER BY submit_date DESC',
                          (email, academic_year))
            activities = cursor.fetchall()
            
            # Get column names
            cursor.execute(f"PRAGMA table_info({table_name})")
            columns = [row[1] for row in cursor.fetchall()]
        except sqlite3.OperationalError:
            activities = []
            columns = []
        
        conn.close()
        
        # Get activity status information
        conn = sqlite3.connect('Activitystatus.db')
        cursor = conn.cursor()
        
        table_name_approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        table_name_pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        table_name_rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        # Get activity IDs for filtering
        activity_ids = [str(activity[0]) for activity in activities]
        
        approved = []
        pending = []
        rejected = []
        
        if activity_ids:
            placeholders = ','.join(['?'] * len(activity_ids))
            
            try:
                cursor.execute(f'SELECT * FROM {table_name_approved} WHERE activity_id IN ({placeholders})', activity_ids)
                approved = cursor.fetchall()
            except sqlite3.OperationalError:
                pass
            
            try:
                cursor.execute(f'SELECT * FROM {table_name_pending} WHERE activity_id IN ({placeholders})', activity_ids)
                pending = cursor.fetchall()
            except sqlite3.OperationalError:
                pass
            
            try:
                cursor.execute(f'SELECT * FROM {table_name_rejected} WHERE activity_id IN ({placeholders})', activity_ids)
                rejected = cursor.fetchall()
            except sqlite3.OperationalError:
                pass
        
        conn.close()
        
        # Calculate totals
        total_activities = len(activities)
        approved_count = len(approved)
        pending_count = len(pending)
        rejected_count = len(rejected)
        approved_points = sum(row[6] for row in approved if row[6] is not None)
        
        # Add summary section
        worksheet['A9'] = 'SUMMARY'
        worksheet['A9'].font = openpyxl.styles.Font(bold=True, size=14)
        worksheet['A10'] = f'Total Activities Submitted: {total_activities}'
        worksheet['A11'] = f'Approved Activities: {approved_count}'
        worksheet['A12'] = f'Pending Activities: {pending_count}'
        worksheet['A13'] = f'Rejected Activities: {rejected_count}'
        worksheet['A14'] = f'Total Approved Points: {approved_points}'
        
        # Calculate category-wise points based on employee type
        if category.lower() == 'teaching':
            teaching_points = sum(a[6] for a in approved if a[5] == 'Teaching' and a[6] is not None)
            research_points = sum(a[6] for a in approved if a[5] == 'Research' and a[6] is not None)
            admin_points = sum(a[6] for a in approved if a[5] == 'Administration' and a[6] is not None)
            executive_points = sum(a[6] for a in approved if a[5] == 'Executive Education & Consulting' and a[6] is not None)
            ers_points = sum(a[6] for a in approved if a[5] == 'ERS' and a[6] is not None)
            
            worksheet['A16'] = 'CATEGORY-WISE POINTS'
            worksheet['A16'].font = openpyxl.styles.Font(bold=True, size=12)
            worksheet['A17'] = f'Teaching: {teaching_points}'
            worksheet['A18'] = f'Research: {research_points}'
            worksheet['A19'] = f'Administration: {admin_points}'
            worksheet['A20'] = f'Executive Education & Consulting: {executive_points}'
            worksheet['A21'] = f'ERS: {ers_points}'
            
            start_row = 23
        else:  # non-teaching
            projects_points = sum(a[6] for a in approved if a[5] == 'Projects' and a[6] is not None)
            patents_points = sum(a[6] for a in approved if a[5] == 'Patents' and a[6] is not None)
            admin_points = sum(a[6] for a in approved if a[5] == 'Administration (AI Research Centre)' and a[6] is not None)
            
            worksheet['A16'] = 'CATEGORY-WISE POINTS'
            worksheet['A16'].font = openpyxl.styles.Font(bold=True, size=12)
            worksheet['A17'] = f'Projects: {projects_points}'
            worksheet['A18'] = f'Patents: {patents_points}'
            worksheet['A19'] = f'Administration (AI Research Centre): {admin_points}'
            
            start_row = 21
        
        # Add activities details
        if activities:
            worksheet[f'A{start_row}'] = 'ACTIVITY DETAILS'
            worksheet[f'A{start_row}'].font = openpyxl.styles.Font(bold=True, size=12)
            
            # Add headers
            header_row = start_row + 1
            important_columns = ['ID', 'Title', 'Category', 'Subcategory', 'Points', 'Submit Date', 'Status']
            for col, header in enumerate(important_columns, 1):
                cell = worksheet.cell(row=header_row, column=col)
                cell.value = header
                cell.font = openpyxl.styles.Font(bold=True)
                cell.fill = openpyxl.styles.PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
            
            # Add activity data
            for row_idx, activity in enumerate(activities, header_row + 1):
                # Determine status
                activity_id = activity[0]
                status = "Submitted"
                if any(a[2] == str(activity_id) for a in approved):
                    status = "Approved"
                elif any(p[2] == str(activity_id) for p in pending):
                    status = "Pending"
                elif any(r[2] == str(activity_id) for r in rejected):
                    status = "Rejected"
                
                # Add row data
                worksheet.cell(row=row_idx, column=1, value=activity[0])  # ID
                worksheet.cell(row=row_idx, column=2, value=activity[10])  # Title
                worksheet.cell(row=row_idx, column=3, value=activity[5])   # Category
                worksheet.cell(row=row_idx, column=4, value=activity[6])   # Subcategory
                worksheet.cell(row=row_idx, column=5, value=activity[15])  # Points
                worksheet.cell(row=row_idx, column=6, value=activity[17])  # Submit Date
                worksheet.cell(row=row_idx, column=7, value=status)        # Status
        
        # Auto-adjust column widths
        for column in worksheet.columns:
            max_length = 0
            column_letter = column[0].column_letter
            for cell in column:
                try:
                    if len(str(cell.value)) > max_length:
                        max_length = len(str(cell.value))
                except:
                    pass
            adjusted_width = min(max_length + 2, 50)
            worksheet.column_dimensions[column_letter].width = adjusted_width
        
        # Save workbook
        workbook.save(output)
        output.seek(0)
        
        # Generate filename
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f"KRA_Report_{email.replace('@', '_')}_{academic_year}_{timestamp}.xlsx"
        
        return send_file(
            output,
            as_attachment=True,
            download_name=filename,
            mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
        )
        
    except Exception as e:
        print(f"Error generating KRA report: {e}")
        flash('Error generating KRA report. Please try again.', 'error')
        return redirect(request.referrer or '/dashboard/dean')

@app.route('/download_all_kra_reports_zip')
def download_all_kra_reports_zip():
    """Download all KRA reports for a school as a ZIP file"""
    if 'email' not in session:
        return redirect('/login')
    
    academic_year = request.args.get('academic_year', get_current_academic_year())
    school = request.args.get('school')
    
    if not school:
        flash('School parameter is required.', 'error')
        return redirect('/dashboard/dean')
    
    # Validate academic year
    if academic_year < "2025-2026":
        flash('Academic year must be 2025-2026 or later.', 'error')
        return redirect('/dashboard/dean')
    
    try:
        # Get all employees in the school
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        
        # Get regular employees
        cursor.execute('SELECT email, name, category FROM employees WHERE school = ?', (school,))
        employees = cursor.fetchall()
        
        # Get deans/associate deans
        cursor.execute('SELECT email, ADname, dean_type FROM deans WHERE school = ?', (school,))
        deans = cursor.fetchall()
        
        conn.close()
        
        # Create in-memory ZIP file
        memory_file = io.BytesIO()
        
        with zipfile.ZipFile(memory_file, 'w', zipfile.ZIP_DEFLATED) as zf:
            # Process employees
            for emp in employees:
                email, name, category = emp
                try:
                    # Generate KRA report for each employee
                    report_data = generate_kra_report_data(email, school, category, academic_year)
                    
                    if report_data:
                        # Create Excel file
                        excel_data = create_kra_excel_report(email, school, category, academic_year, report_data)
                        
                        # Add to ZIP
                        safe_name = name.replace(' ', '_').replace('/', '_')
                        filename = f"Employees/{safe_name}_{email.replace('@', '_')}_KRA_{academic_year}.xlsx"
                        zf.writestr(filename, excel_data.getvalue())
                        
                except Exception as e:
                    print(f"Error generating report for {email}: {e}")
                    continue
            
            # Process deans
            for dean in deans:
                email, name, dean_type = dean
                try:
                    # Generate KRA report for each dean
                    report_data = generate_kra_report_data(email, school, dean_type, academic_year)
                    
                    if report_data:
                        # Create Excel file
                        excel_data = create_kra_excel_report(email, school, dean_type, academic_year, report_data)
                        
                        # Add to ZIP
                        safe_name = name.replace(' ', '_').replace('/', '_')
                        filename = f"Deans/{safe_name}_{email.replace('@', '_')}_KRA_{academic_year}.xlsx"
                        zf.writestr(filename, excel_data.getvalue())
                        
                except Exception as e:
                    print(f"Error generating report for {email}: {e}")
                    continue
        
        # Reset file pointer
        memory_file.seek(0)
        
        # Generate filename
        timestamp = datetime.now().strftime('%Y%m%d_%H%M%S')
        filename = f"KRA_Reports_{school.replace(' ', '_')}_{academic_year}_{timestamp}.zip"
        
        return send_file(
            memory_file,
            as_attachment=True,
            download_name=filename,
            mimetype='application/zip'
        )
        
    except Exception as e:
        print(f"Error generating KRA reports ZIP: {e}")
        flash('Error generating KRA reports. Please try again.', 'error')
        return redirect('/dashboard/dean')

def generate_kra_report_data(email, school, category, academic_year):
    """Helper function to generate KRA report data for an employee"""
    try:
        # Get activities data
        conn = sqlite3.connect('database.db')
        cursor = conn.cursor()
        table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        try:
            cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? AND academic_Year = ? ORDER BY submit_date DESC',
                          (email, academic_year))
            activities = cursor.fetchall()
        except sqlite3.OperationalError:
            activities = []
        
        conn.close()
        
        # Get activity status information
        conn = sqlite3.connect('Activitystatus.db')
        cursor = conn.cursor()
        
        table_name_approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        table_name_pending = f'pending_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        table_name_rejected = f'rejected_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        # Get activity IDs for filtering
        activity_ids = [str(activity[0]) for activity in activities]
        
        approved = []
        pending = []
        rejected = []
        
        if activity_ids:
            placeholders = ','.join(['?'] * len(activity_ids))
            
            try:
                cursor.execute(f'SELECT * FROM {table_name_approved} WHERE activity_id IN ({placeholders})', activity_ids)
                approved = cursor.fetchall()
            except sqlite3.OperationalError:
                pass
            
            try:
                cursor.execute(f'SELECT * FROM {table_name_pending} WHERE activity_id IN ({placeholders})', activity_ids)
                pending = cursor.fetchall()
            except sqlite3.OperationalError:
                pass
            
            try:
                cursor.execute(f'SELECT * FROM {table_name_rejected} WHERE activity_id IN ({placeholders})', activity_ids)
                rejected = cursor.fetchall()
            except sqlite3.OperationalError:
                pass
        
        conn.close()
        
        return {
            'activities': activities,
            'approved': approved,
            'pending': pending,
            'rejected': rejected
        }
        
    except Exception as e:
        print(f"Error generating KRA report data for {email}: {e}")
        return None

def create_kra_excel_report(email, school, category, academic_year, report_data):
    """Helper function to create Excel report from KRA data"""
    output = io.BytesIO()
    workbook = openpyxl.Workbook()
    worksheet = workbook.active
    worksheet.title = f"KRA Report {academic_year}"
    
    activities = report_data['activities']
    approved = report_data['approved']
    pending = report_data['pending']
    rejected = report_data['rejected']
    
    # Add header information
    worksheet['A1'] = 'Woxsen University - KRA Report'
    worksheet['A1'].font = openpyxl.styles.Font(bold=True, size=16)
    worksheet['A3'] = f'Employee Email: {email}'
    worksheet['A4'] = f'School: {school}'
    worksheet['A5'] = f'Category: {category}'
    worksheet['A6'] = f'Academic Year: {academic_year}'
    worksheet['A7'] = f'Generated On: {datetime.now().strftime("%Y-%m-%d %H:%M:%S")}'
    
    # Calculate totals
    total_activities = len(activities)
    approved_count = len(approved)
    pending_count = len(pending)
    rejected_count = len(rejected)
    approved_points = sum(row[6] for row in approved if row[6] is not None)
    
    # Add summary section
    worksheet['A9'] = 'SUMMARY'
    worksheet['A9'].font = openpyxl.styles.Font(bold=True, size=14)
    worksheet['A10'] = f'Total Activities Submitted: {total_activities}'
    worksheet['A11'] = f'Approved Activities: {approved_count}'
    worksheet['A12'] = f'Pending Activities: {pending_count}'
    worksheet['A13'] = f'Rejected Activities: {rejected_count}'
    worksheet['A14'] = f'Total Approved Points: {approved_points}'
    
    # Calculate category-wise points based on employee type
    if category.lower() == 'teaching' or category in ['Dean', 'Vice Dean']:
        teaching_points = sum(a[6] for a in approved if a[5] == 'Teaching' and a[6] is not None)
        research_points = sum(a[6] for a in approved if a[5] == 'Research' and a[6] is not None)
        admin_points = sum(a[6] for a in approved if a[5] == 'Administration' and a[6] is not None)
        executive_points = sum(a[6] for a in approved if a[5] == 'Executive Education & Consulting' and a[6] is not None)
        ers_points = sum(a[6] for a in approved if a[5] == 'ERS' and a[6] is not None)
        
        worksheet['A16'] = 'CATEGORY-WISE POINTS'
        worksheet['A16'].font = openpyxl.styles.Font(bold=True, size=12)
        worksheet['A17'] = f'Teaching: {teaching_points}'
        worksheet['A18'] = f'Research: {research_points}'
        worksheet['A19'] = f'Administration: {admin_points}'
        worksheet['A20'] = f'Executive Education & Consulting: {executive_points}'
        worksheet['A21'] = f'ERS: {ers_points}'
        
        start_row = 23
    else:  # non-teaching
        projects_points = sum(a[6] for a in approved if a[5] == 'Projects' and a[6] is not None)
        patents_points = sum(a[6] for a in approved if a[5] == 'Patents' and a[6] is not None)
        admin_points = sum(a[6] for a in approved if a[5] == 'Administration (AI Research Centre)' and a[6] is not None)
        
        worksheet['A16'] = 'CATEGORY-WISE POINTS'
        worksheet['A16'].font = openpyxl.styles.Font(bold=True, size=12)
        worksheet['A17'] = f'Projects: {projects_points}'
        worksheet['A18'] = f'Patents: {patents_points}'
        worksheet['A19'] = f'Administration (AI Research Centre): {admin_points}'
        
        start_row = 21
    
    # Add activities details
    if activities:
        worksheet[f'A{start_row}'] = 'ACTIVITY DETAILS'
        worksheet[f'A{start_row}'].font = openpyxl.styles.Font(bold=True, size=12)
        
        # Add headers
        header_row = start_row + 1
        important_columns = ['ID', 'Title', 'Category', 'Subcategory', 'Points', 'Submit Date', 'Status']
        for col, header in enumerate(important_columns, 1):
            cell = worksheet.cell(row=header_row, column=col)
            cell.value = header
            cell.font = openpyxl.styles.Font(bold=True)
            cell.fill = openpyxl.styles.PatternFill(start_color="CCCCCC", end_color="CCCCCC", fill_type="solid")
        
        # Add activity data
        for row_idx, activity in enumerate(activities, header_row + 1):
            # Determine status
            activity_id = activity[0]
            status = "Submitted"
            if any(a[2] == str(activity_id) for a in approved):
                status = "Approved"
            elif any(p[2] == str(activity_id) for p in pending):
                status = "Pending"
            elif any(r[2] == str(activity_id) for r in rejected):
                status = "Rejected"
            
            # Add row data
            worksheet.cell(row=row_idx, column=1, value=activity[0])  # ID
            worksheet.cell(row=row_idx, column=2, value=activity[10])  # Title
            worksheet.cell(row=row_idx, column=3, value=activity[5])   # Category
            worksheet.cell(row=row_idx, column=4, value=activity[6])   # Subcategory
            worksheet.cell(row=row_idx, column=5, value=activity[15])  # Points
            worksheet.cell(row=row_idx, column=6, value=activity[17])  # Submit Date
            worksheet.cell(row=row_idx, column=7, value=status)        # Status
    
    # Auto-adjust column widths
    for column in worksheet.columns:
        max_length = 0
        column_letter = column[0].column_letter
        for cell in column:
            try:
                if len(str(cell.value)) > max_length:
                    max_length = len(str(cell.value))
            except:
                pass
        adjusted_width = min(max_length + 2, 50)
        worksheet.column_dimensions[column_letter].width = adjusted_width
    
    # Save workbook
    workbook.save(output)
    output.seek(0)
    
    return output

@app.route('/faculty_data_info')
def faculty_data_info():
    
    # Get current academic year and month
    current_date = datetime.now()
    current_month = current_date.month
    current_year = current_date.year
    
    # Determine current academic year (July to June cycle)
    if current_month >= 7:  # July onwards
        current_academic_year = f"{current_year}-{current_year + 1}"
    else:  # January to June
        current_academic_year = f"{current_year - 1}-{current_year}"
    
    # Get academic months up to current month
    academic_months = []
    month_names = {
        7: 'July', 8: 'August', 9: 'September', 10: 'October', 11: 'November', 12: 'December',
        1: 'January', 2: 'February', 3: 'March', 4: 'April', 5: 'May', 6: 'June'
    }
    
    # Generate months from July to current month
    start_year = int(current_academic_year.split('-')[0])
    end_year = int(current_academic_year.split('-')[1])
    
    for month in range(7, 13):  # July to December
        if current_year == start_year and month <= current_month:
            academic_months.append(month_names[month])
        elif current_year > start_year:
            academic_months.append(month_names[month])
    
    if current_year == end_year:
        for month in range(1, min(current_month + 1, 7)):  # January to June (current year)
            academic_months.append(month_names[month])
    elif current_year > end_year:
        for month in range(1, 7):  # January to June
            academic_months.append(month_names[month])
    
    selected_school = request.args.get('school', '')
    selected_year = request.args.get('year', current_academic_year)
    selected_month = request.args.get('month', month_names.get(current_month, 'July'))
    
    # Get available academic years
    available_years = get_available_academic_years_noParams()
    
    # Get all schools from both employees and deans tables
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    cursor.execute('SELECT DISTINCT school FROM employees WHERE school IS NOT NULL AND school != ""')
    employee_schools = [row[0] for row in cursor.fetchall()]
    
    cursor.execute('SELECT DISTINCT school FROM deans WHERE school IS NOT NULL AND school != ""')
    dean_schools = [row[0] for row in cursor.fetchall()]
    
    # Combine and sort schools
    all_schools = sorted(list(set(employee_schools + dean_schools)))
    
    faculty_data = []
    
    if selected_school:
        # Get all faculty from selected school
        cursor.execute('SELECT name, email, employee_id, category, "employee" as user_type FROM employees WHERE school = ?', (selected_school,))
        employees = cursor.fetchall()
        
        cursor.execute('SELECT ADname, email, employee_id, dean_type, "dean" as user_type FROM deans WHERE school = ?', (selected_school,))
        deans = cursor.fetchall()
        
        # Combine employees and deans
        all_faculty = employees + deans
        
        # Get points for each faculty member
        for faculty in all_faculty:
            name, email, employee_id, category, user_type = faculty
            
            # Get monthly points
            monthly_points = get_faculty_monthly_points(email, selected_school, selected_year)
            
            # Get specific month points
            month_points = monthly_points.get(selected_month, 0)
            
            # Calculate total points for the year
            total_year_points = sum(monthly_points.values())
            
            faculty_data.append({
                'name': name,
                'email': email,
                'employee_id': employee_id,
                'category': category,
                'user_type': user_type,
                'month_points': month_points,
                'total_year_points': total_year_points,
                'monthly_breakdown': monthly_points
            })
    
    conn.close()
    
    return render_template('Faculty_Data_Info.html',
                         all_schools=all_schools,
                         selected_school=selected_school,
                         selected_year=selected_year,
                         selected_month=selected_month,
                         available_years=available_years,
                         academic_months=academic_months,
                         faculty_data=faculty_data,
                         current_academic_year=current_academic_year)

def get_faculty_monthly_points(email, school, academic_year):
    """Get monthly approved points for a faculty member"""
    monthly_points = {}
    
    # Initialize all months to 0
    month_names = ['July', 'August', 'September', 'October', 'November', 'December',
                   'January', 'February', 'March', 'April', 'May', 'June']
    for month in month_names:
        monthly_points[month] = 0
    
    # Get activities for the academic year
    conn = sqlite3.connect('database.db')
    cursor = conn.cursor()
    
    table_name = f'activities_{email.replace("@", "_").replace(".", "_")}_{school}'
    
    try:
        cursor.execute(f'SELECT * FROM {table_name} WHERE email = ? AND academic_Year = ?', (email, academic_year))
        activities = cursor.fetchall()
    except sqlite3.OperationalError:
        activities = []
    
    conn.close()
    
    # Get approved activities
    if activities:
        activity_ids = [str(activity[0]) for activity in activities]
        
        conn = sqlite3.connect('Activitystatus.db')
        cursor = conn.cursor()
        
        table_name_approved = f'approved_activities_{email.replace("@", "_").replace(".", "_")}_{school}'
        
        try:
            placeholders = ','.join(['?'] * len(activity_ids))
            cursor.execute(f'SELECT * FROM {table_name_approved} WHERE email = ? AND activity_id IN ({placeholders})',
                         [email] + activity_ids)
            approved = cursor.fetchall()
            
            # Map approved activities to months
            for approval in approved:
                activity_id = approval[2]
                points = approval[6] if approval[6] is not None else 0
                
                # Find the corresponding activity for date
                for activity in activities:
                    if activity[0] == int(activity_id):
                        submit_date = activity[17]  # submit_date field
                        if submit_date:
                            try:
                                date_obj = datetime.strptime(submit_date, '%Y-%m-%d')
                                month_name = date_obj.strftime('%B')  # Full month name
                                
                                if month_name in monthly_points:
                                    monthly_points[month_name] += points
                            except (ValueError, TypeError):
                                pass
                        break
        except sqlite3.OperationalError:
            pass
        
        conn.close()
    
    return monthly_points

if __name__ == '__main__':
    app.run(host="0.0.0.0", debug=True)
    