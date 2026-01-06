from flask import Flask, render_template, request, redirect, url_for, session, jsonify, flash, make_response, send_file
from flask_login import login_required
from models import db, User, SearchData
from werkzeug.security import generate_password_hash, check_password_hash
import os
import json
import tempfile
import subprocess
import uuid
from datetime import datetime, timedelta
from dotenv import load_dotenv
from flask_mail import Mail, Message
from flask_migrate import Migrate
from flask_login import LoginManager, current_user
import random
import string
import secrets
import google.generativeai as genai
import re
from itsdangerous import URLSafeTimedSerializer, SignatureExpired, BadSignature
import io
from weasyprint import HTML
import openpyxl
from models import SearchPayment, SOPQuestionnaire, SOPUserResponse, SOPPayment, LORPayment, LORQuestionnaire, LORTemplate, LORUserResponse, User, UserResume, ResumeTemplate
from docx import Document
import razorpay
from reportlab.pdfgen import canvas
from io import BytesIO
from dotenv import load_dotenv

load_dotenv()

os.environ['PATH'] = '/Library/TeX/texbin:' + os.environ.get('PATH', '')

RAZORPAY_KEY_ID = os.getenv("RAZORPAY_KEY_ID")
RAZORPAY_KEY_SECRET = os.getenv("RAZORPAY_KEY_SECRET")

razorpay_client = razorpay.Client(auth=(RAZORPAY_KEY_ID, RAZORPAY_KEY_SECRET))

def create_sop_word_doc(questionnaire_title, questions, responses):
    doc = Document()
    doc.add_heading(f'SOP Questionnaire: {questionnaire_title}', level=1)
    doc.add_paragraph('Date: ' + datetime.now().strftime('%d %B %Y'))
    for i, question in enumerate(questions):
        doc.add_heading(f'Q{i+1}: {question}', level=2)
        answer = responses.get(question, '')
        doc.add_paragraph(answer)
        doc.add_paragraph('')
    filename = f"SOP_{questionnaire_title.replace(' ', '_')}_{datetime.now().strftime('%Y%m%d%H%M%S')}.docx"
    doc.save(filename)
    return filename

def create_lor_word_doc(questionnaire_title, questions, responses):
    doc = Document()
    doc.add_heading(f'LOR Questionnaire: {questionnaire_title}', level=1)
    doc.add_paragraph('Date: ' + datetime.now().strftime('%d %B %Y'))
    for i, question in enumerate(questions):
        doc.add_heading(f'Q{i+1}: {question}', level=2)
        answer = responses.get(question, '')
        doc.add_paragraph(answer)
        doc.add_paragraph('')
    filename = f"LOR_{questionnaire_title.replace(' ', '_')}_{datetime.now().strftime('%Y%m%d%H%M%S')}.docx"
    doc.save(filename)
    return filename

def send_email_with_attachment(to_email, subject, body, attachment_path):
    msg = Message(subject, sender=app.config['MAIL_USERNAME'], recipients=[to_email])
    msg.body = body
    with open(attachment_path, 'rb') as f:
        msg.attach(
            filename=os.path.basename(attachment_path),
            content_type='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            data=f.read()
        )
    mail.send(msg)

def send_auto_sop_response_email(user_email):
    subject = 'SOP Submission Received'
    body = (
        "Dear User,\n\n"
        "Thank you for submitting your SOP questionnaire. "
        "We will review your submission and send you the SOP within 3-5 days.\n\n"
        "Best regards,\nUniversity Admissions Team"
    )
    msg = Message(subject, sender=app.config['MAIL_USERNAME'], recipients=[user_email])
    msg.body = body
    mail.send(msg)

def send_auto_lor_response_email(user_email):
    subject = 'LOR Submission Received'
    body = (
        "Dear User,\n\n"
        "Thank you for submitting your LOR questionnaire. "
        "We will review your submission and send you the LOR within 3-5 days.\n\n"
        "Best regards,\nUniversity Admissions Team"
    )
    msg = Message(subject, sender=app.config['MAIL_USERNAME'], recipients=[user_email])
    msg.body = body
    mail.send(msg)

def validate_password(password):
    errors = []
    if len(password) < 8:
        errors.append("Password should be at least 8 characters long.")
    if not any(c.isupper() for c in password):
        errors.append("Include at least one uppercase letter in the password.")
    if not any(c.islower() for c in password):
        errors.append("Include at least one lowercase letter in the password.")
    if not any(c.isdigit() for c in password):
        errors.append("Include at least one number in the password.")
    if not any(not c.isalnum() for c in password):
        errors.append("Include at least one symbol in the password.")
    return errors

# Load environment variables
load_dotenv()

app = Flask(__name__)
app.secret_key = os.getenv('SECRET_KEY', 'your_secret_key_here')
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///app.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False

# Flask-Mail configuration
app.config['MAIL_SERVER'] = 'smtp.gmail.com'
app.config['MAIL_PORT'] = 587
app.config['MAIL_USERNAME'] = os.getenv('MAIL_USERNAME')
app.config['MAIL_PASSWORD'] = os.getenv('MAIL_PASSWORD')
app.config['MAIL_USE_TLS'] = True
app.config['MAIL_USE_SSL'] = False
app.config['TESTING'] = False
app.config['MAIL_SUPPRESS_SEND'] = False


mail = Mail(app)
db.init_app(app)
migrate = Migrate(app, db)

login_manager = LoginManager()
login_manager.init_app(app)

@login_manager.user_loader
def load_user(user_id):
    return User.query.get(int(user_id))

# Gemini API
GEMINI_API_KEY = os.getenv('GEMINI_API_KEY')
genai.configure(api_key=GEMINI_API_KEY)
model = genai.GenerativeModel('gemini-2.0-flash')

with app.app_context():
    db.create_all()

def generate_otp(length=6):
    return ''.join(random.choices(string.digits, k=length))

def send_otp_email(recipient, otp):
    msg = Message(
        subject="Your OTP Code",
        sender=app.config['MAIL_USERNAME'],
        recipients=[recipient]
    )
    msg.body = f"Your OTP code for registration is: {otp}"
    mail.send(msg)

def is_strong_password(password):
    errors = []
    if len(password) < 8:
        errors.append("Password should be at least 8 characters long.")
    if not any(c.isupper() for c in password):
        errors.append("Include at least one uppercase letter in the password.")
    if not any(c.islower() for c in password):
        errors.append("Include at least one lowercase letter in the password.")
    if not any(c.isdigit() for c in password):
        errors.append("Include at least one number in the password.")
    if not any(not c.isalnum() for c in password):
        errors.append("Include at least one symbol in the password.")
    return errors

def send_set_password_email(user, role):
    token = user.password_set_token
    link = url_for('set_password', token=token, _external=True)
    msg = Message(
        subject=f"Set your password for {role.capitalize()} account",
        sender=app.config['MAIL_USERNAME'],
        recipients=[user.email]
    )
    msg.body = (
        f"Hello {user.name},\n\n"
        f"You have been invited as a {role} on the University Search Platform.\n"
        f"Please click the link below to set your password and activate your account:\n\n"
        f"{link}\n\n"
        "If you did not expect this email, you can ignore it."
    )
    mail.send(msg)

def extract_fields_from_template(latex_code):
    return re.findall(r'<<(\w+)>>', latex_code)

@app.route('/')
def home():
    # This is the public landing page with platform description
    return render_template('home.html')

@app.route('/dashboard')
def dashboard():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    # This is the logged-in welcome page
    return render_template('dashboard.html', role=session.get('role', 'User'))

@app.route('/send-otp', methods=['POST'])
def send_otp():
    email = request.form.get('email')
    if not email:
        return jsonify({'success': False, 'message': 'Email is required.'}), 400
    if User.query.filter_by(email=email).first():
        return jsonify({'success': False, 'message': 'Email already registered.'}), 400
    otp = generate_otp()
    session['otp'] = otp
    session['otp_email'] = email
    session['otp_verified'] = False
    try:
        send_otp_email(email, otp)
    except Exception as e:
        return jsonify({'success': False, 'message': f'Failed to send email: {e}'}), 500
    return jsonify({'success': True, 'message': 'OTP sent to your email.'})

@app.route('/verify-otp', methods=['POST'])
def verify_otp():
    email = request.form.get('email')
    otp_input = request.form.get('otp')
    if not email or not otp_input:
        return jsonify({'success': False, 'message': 'Email and OTP are required.'}), 400
    if 'otp' not in session or 'otp_email' not in session:
        return jsonify({'success': False, 'message': 'No OTP session found. Please request OTP again.'}), 400
    if email != session['otp_email']:
        return jsonify({'success': False, 'message': 'Email does not match the one used for OTP.'}), 400
    if otp_input != session['otp']:
        return jsonify({'success': False, 'message': 'Invalid OTP.'}), 400
    session['otp_verified'] = True
    return jsonify({'success': True, 'message': 'OTP verified!'})

@app.route('/register', methods=['GET', 'POST'])
def register():
    errors = []
    form_data = {}
    if request.method == 'POST':
        name = request.form.get('name')
        email = request.form.get('email')
        mobile = request.form.get('mobile')
        city = request.form.get('city')
        institute = request.form.get('institute')
        password_raw = request.form.get('password')

        form_data = {
            'name': name,
            'email': email,
            'mobile': mobile,
            'city': city,
            'institute': institute,
        }

        password_errors = validate_password(password_raw)
        if password_errors:
            errors.extend(password_errors)
            return render_template('register.html', errors=errors, form_data=form_data)

        if not session.get('otp_verified') or email != session.get('otp_email'):
            errors.append('Please verify your email with OTP before registering.')
            return render_template('register.html', errors=errors, form_data=form_data)

        if User.query.filter_by(email=email).first():
            errors.append('Email already registered.')
            return render_template('register.html', errors=errors, form_data=form_data)

        password = generate_password_hash(password_raw, method='pbkdf2:sha256')
        user_id = str(uuid.uuid4())
        new_user = User(
            user_id=user_id,
            role='student',
            name=name,
            email=email,
            mobile=mobile,
            city=city,
            institute=institute,
            password=password
        )
        db.session.add(new_user)
        db.session.commit()
        session.pop('otp', None)
        session.pop('otp_email', None)
        session.pop('otp_verified', None)
        flash('Registration successful! Please log in.', 'success')
        return redirect(url_for('login'))
    return render_template('login_register.html', error=error, show_register=False, form_data={})

@app.route('/login', methods=['GET', 'POST'])
def login():
    error = None
    if request.method == 'POST':
        email = request.form.get('email')
        password = request.form.get('password')
        user = User.query.filter_by(email=email).first()
        if not user:
            error = "Email not found. Please register first."
        elif not user.password or not check_password_hash(user.password, password):
            error = "Incorrect password. Please try again."
        else:
            session['user_id'] = user.user_id
            session['role'] = user.role
            return redirect(url_for('dashboard'))
    return render_template('login_register.html', error=error, show_register=False, form_data={})

serializer = URLSafeTimedSerializer(app.secret_key)

@app.route('/forgot-password', methods=['GET', 'POST'])
def forgot_password():
    message = None
    if request.method == 'POST':
        email = request.form.get('email')
        user = User.query.filter_by(email=email).first()
        if user:
            token = serializer.dumps(email, salt='password-reset-salt')
            reset_url = url_for('reset_password', token=token, _external=True)
            msg = Message("Password Reset Request",
                          sender=app.config['MAIL_USERNAME'],
                          recipients=[email])
            msg.body = f"Click the link to reset your password: {reset_url}\nThis link will expire in 1 hour."
            mail.send(msg)
            message = "A password reset link has been sent to your email."
        else:
            message = "No account found with that email."
    return render_template('forgot_password.html', message=message)

@app.route('/reset-password/<token>', methods=['GET', 'POST'])
def reset_password(token):
    error = None
    try:
        email = serializer.loads(token, salt='password-reset-salt', max_age=3600)
    except SignatureExpired:
        error = "The password reset link has expired."
        email = None
    except BadSignature:
        error = "Invalid or tampered password reset link."
        email = None

    if request.method == 'POST' and email:
        user = User.query.filter_by(email=email).first()
        if user:
            new_password = request.form.get('password')
            if not is_strong_password(new_password):
                error = "Password must be at least 8 characters and include an uppercase letter, a lowercase letter, a number, and a symbol."
                return render_template('reset_password.html', error=error, email=email)
            user.password = generate_password_hash(new_password)
            db.session.commit()
            flash('Password reset successfully! You can now log in.', 'success')
            return redirect(url_for('login'))
        else:
            error = "No user found for this reset link."

    return render_template('reset_password.html', error=error, email=email)

@app.route('/admin/add-counselor', methods=['GET', 'POST'])
def admin_add_counselor():
    if 'user_id' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    if request.method == 'POST':
        name = request.form.get('name')
        email = request.form.get('email')
        mobile = request.form.get('mobile')
        city = request.form.get('city')
        institute = request.form.get('institute')
        
        if User.query.filter_by(email=email).first():
            return "Email already registered!"
        
        user_id = str(uuid.uuid4())
        token = secrets.token_urlsafe(32)
        expiry = datetime.utcnow() + timedelta(hours=24)
        
        new_user = User(
            user_id=user_id,
            role='counselor',
            name=name,
            email=email,
            mobile=mobile,
            city=city,
            institute=institute,
            password=None,
            password_set_token=token,
            password_set_expiry=expiry
        )
        db.session.add(new_user)
        db.session.commit()
        
        send_set_password_email(new_user, 'counselor')
        flash('Counselor added and invite email sent!', 'success')
        return redirect(url_for('admin_dashboard'))
    return render_template('admin_add_counselor.html')

@app.route('/admin/add-admin', methods=['GET', 'POST'])
def admin_add_admin():
    if 'user_id' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    if request.method == 'POST':
        name = request.form.get('name')
        email = request.form.get('email')
        
        if User.query.filter_by(email=email).first():
            return "Email already registered!"
        
        user_id = str(uuid.uuid4())
        token = secrets.token_urlsafe(32)
        expiry = datetime.utcnow() + timedelta(hours=24)
        
        new_user = User(
            user_id=user_id,
            role='admin',
            name=name,
            email=email,
            mobile=None,
            city=None,
            institute=None,
            password=None,
            password_set_token=token,
            password_set_expiry=expiry
        )
        db.session.add(new_user)
        db.session.commit()
        
        send_set_password_email(new_user, 'admin')
        flash('Admin added and invite email sent!', 'success')
        return redirect(url_for('admin_dashboard'))
    return render_template('admin_add_admin.html')

@app.route('/set-password/<token>', methods=['GET', 'POST'])
def set_password(token):
    user = User.query.filter_by(password_set_token=token).first()
    
    if not user or not user.password_set_token:
        return "Invalid or expired link."
    
    if user.password_set_expiry and datetime.utcnow() > user.password_set_expiry:
        return "This password set link has expired."
    
    if request.method == 'POST':
        password = request.form.get('password')
        if not is_strong_password(password):
            flash('Password must be at least 8 characters and include an uppercase letter, a lowercase letter, a number, and a symbol.', 'danger')
            return render_template('set_password.html', email=user.email)
        
        user.password = generate_password_hash(password, method='pbkdf2:sha256')
        user.password_set_token = None
        user.password_set_expiry = None
        db.session.commit()
        
        flash('Password set successfully! You can now log in.', 'success')
        return redirect(url_for('login'))
    
    return render_template('set_password.html', email=user.email)

@app.route('/search', methods=['GET', 'POST'])
def search():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    if request.method == 'POST':
        country = request.form.get('country')
        program_type = request.form.get('program_type')
        program_name = request.form.get('program_name')
        existing_search = SearchData.query.filter_by(
            user_id=session['user_id'],
            country=country,
            program_type=program_type,
            program_name=program_name
        ).first()
        if existing_search and existing_search.search_results:
            try:
                cached_universities = json.loads(existing_search.search_results)
                return render_template('search_results.html', 
                                     universities=cached_universities, 
                                     country=country, 
                                     program_type=program_type, 
                                     program_name=program_name,
                                     from_cache=True)
            except json.JSONDecodeError:
                pass
        prompt = (
            f"I need comprehensive, structured university data for institutions located in {country} that offer {program_type} programs in {program_name}. "
            "Only include universities that currently exist and officially offer the specified program. "
            "Please gather details from reliable and up-to-date sources only. Ensure the data is accurate and current, preferably for the present academic year or the next, but strictly avoid listing information from past academic years. "
            "When showing tuition or application fees, mention the year in brackets (e.g., $25,000 [2025], annual or total). "
            "Ensure the university homepage link is valid and clickable—do not provide course-specific URLs or links that lead to 404 errors. The homepage must resolve properly in a browser. "
            "Now, structure the response as a JSON object using the following exact format and field names: "
            "{"
            "\"universities\": ["
            "{"
            "\"university_name\": \"University Name\","
            "\"country\": \"" + country + "\","
            "\"program_name\": \"" + program_name + "\","
            "\"program_type\": \"" + program_type + "\","
            "\"duration\": \"Program duration (e.g., 2 years, 4 years)\","
            "\"tuition_fees\": \"Annual or total tuition fees with the correct year in brackets (e.g., $25,000 [2025], annual)\","
            "\"application_fees\": \"Application fee amount (e.g., $100 [2025])\","
            "\"eligibility\": {"
            "\"ielts_score\": \"Minimum IELTS score required or 'N/A' if not applicable\","
            "\"toefl_score\": \"Minimum TOEFL score required or 'N/A' if not applicable\","
            "\"sat_score\": \"SAT score requirement or 'N/A' if not applicable\","
            "\"gre_score\": \"GRE score requirement or 'N/A' if not applicable\","
            "\"cgpa\": \"Minimum CGPA or GPA required or 'N/A' if not applicable\""
            "},"
            "\"curriculum_link\": \"Official university homepage URL (not course-specific, must be valid and resolvable)\""
            "}"
            "]"
            "}"
            "Return exactly 5–7 relevant universities if available. "
            "Use \"N/A\" for fields where accurate information is not available. "
            "Do not include any explanation or text before or after the JSON output."
        )

        try:
            response = model.generate_content(prompt)
            raw_response = response.text
            json_text = raw_response
            if "```json" in json_text:
                json_start = json_text.find("```json") + 7
                json_end = json_text.find("```", json_start)
                if json_end != -1:
                    json_text = json_text[json_start:json_end].strip()
                else:
                    json_text = json_text[json_start:].strip()
            elif "```" in json_text:
                parts = json_text.split("```")
                if len(parts) >= 3:
                    json_text = parts[1].strip()
                elif len(parts) == 2:
                    json_text = parts[1].strip()
            json_match = re.search(r'\{.*\}', json_text, re.DOTALL)
            if json_match:
                json_text = json_match.group(0)
            universities_data = json.loads(json_text)
            universities = universities_data.get('universities', [])
            validated_universities = []
            for uni in universities:
                if isinstance(uni, dict):
                    validated_uni = {
                        "university_name": uni.get("university_name", "N/A"),
                        "country": uni.get("country", country),
                        "program_name": uni.get("program_name", program_name),
                        "program_type": uni.get("program_type", program_type),
                        "duration": uni.get("duration", "N/A"),
                        "tuition_fees": uni.get("tuition_fees", "N/A"),
                        "application_fees": uni.get("application_fees", "N/A"),
                        "eligibility": {
                            "ielts_score": uni.get("eligibility", {}).get("ielts_score", "N/A"),
                            "toefl_score": uni.get("eligibility", {}).get("toefl_score", "N/A"),
                            "sat_score": uni.get("eligibility", {}).get("sat_score", "N/A"),
                            "gre_score": uni.get("eligibility", {}).get("gre_score", "N/A"),
                            "cgpa": uni.get("eligibility", {}).get("cgpa", "N/A")
                        },
                        "curriculum_link": uni.get("curriculum_link")
                    }
                    validated_universities.append(validated_uni)
            universities = validated_universities
            try:
                if existing_search:
                    existing_search.search_results = json.dumps(universities)
                    existing_search.results_count = len(universities)
                    existing_search.search_date = datetime.utcnow()
                else:
                    search_data = SearchData(
                        user_id=session['user_id'],
                        country=country,
                        program_type=program_type,
                        program_name=program_name,
                        search_results=json.dumps(universities),
                        results_count=len(universities),
                        search_date=datetime.utcnow()
                    )
                    db.session.add(search_data)
                db.session.commit()
            except Exception as db_error:
                print(f"Database error: {db_error}")
        except json.JSONDecodeError as e:
            print(f"JSON parsing error: {e}")
            print(f"Raw response: {raw_response}")
            universities = [{
                "university_name": "JSON Parsing Error",
                "country": country,
                "program_name": program_name,
                "program_type": program_type,
                "duration": "N/A",
                "tuition_fees": "N/A",
                "application_fees": "N/A",
                "eligibility": {
                    "ielts_score": "N/A",
                    "toefl_score": "N/A",
                    "sat_score": "N/A",
                    "gre_score": "N/A",
                    "cgpa": "N/A"
                },
                "curriculum_link": None
            }]
        except Exception as e:
            print(f"API or unexpected error: {e}")
            universities = [{
                "university_name": "Search Error",
                "country": country,
                "program_name": program_name,
                "program_type": program_type,
                "duration": "N/A",
                "tuition_fees": "N/A",
                "application_fees": "N/A",
                "eligibility": {
                    "ielts_score": "N/A",
                    "toefl_score": "N/A",
                    "sat_score": "N/A",
                    "gre_score": "N/A",
                    "cgpa": "N/A"
                },
                "curriculum_link": None
            }]
        if existing_search:
            current_search = existing_search
        else:
            current_search = search_data

        # Check if user has paid for this search
        search_paid = SearchPayment.query.filter_by(
            user_id=session['user_id'],
            search_id=current_search.id
        ).first() is not None

        return render_template('search_results.html', 
                            universities=universities, 
                            country=country, 
                            program_type=program_type, 
                            program_name=program_name,
                            current_search=current_search,
                            search_paid=search_paid)
    return render_template('search.html')

@app.route('/initiate_search_payment', methods=['POST'])
def initiate_search_payment():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    
    search_id = request.form.get('search_id')
    current_search = SearchData.query.get(search_id)
    
    if not current_search:
        flash("Search not found", "danger")
        return redirect(url_for('dashboard'))
    
    order_amount = 100
    order_currency = 'INR'
    order_receipt = f'search_{search_id}_{datetime.now().timestamp()}'
    
    razorpay_order = razorpay_client.order.create({
        'amount': order_amount,
        'currency': order_currency,
        'receipt': order_receipt,
        'payment_capture': '1'
    })
    
    # Store order ID in session
    session['search_payment'] = {
        'order_id': razorpay_order['id'],
        'search_id': search_id,
        'amount': order_amount
    }
    
    return render_template('search_payment.html', 
        razorpay_order_id=razorpay_order['id'],
        razorpay_key_id=RAZORPAY_KEY_ID,
        amount=order_amount
    )

@app.route('/search_payment/success', methods=['GET'])
def search_payment_success():
    payment_id = request.args.get('payment_id')
    order_id = request.args.get('order_id')
    signature = request.args.get('signature')
    
    # Verify payment signature
    try:
        params = {'razorpay_order_id': order_id, 'razorpay_payment_id': payment_id, 'razorpay_signature': signature}
        razorpay_client.utility.verify_payment_signature(params)
    except Exception as e:
        flash("Payment verification failed", "danger")
        return redirect(url_for('dashboard'))
    
    # Retrieve from session
    payment_data = session.get('search_payment', {})
    search_id = payment_data.get('search_id')
    
    if not search_id:
        flash("Invalid session", "danger")
        return redirect(url_for('dashboard'))
    
    # Create payment record
    new_payment = SearchPayment(
        user_id=session['user_id'],
        search_id=search_id,
        payment_id=payment_id,
        order_id=order_id,
        amount=payment_data['amount'] / 100  # Convert paise to rupees
    )
    db.session.add(new_payment)
    db.session.commit()
    
    flash("Payment successful! You can now download your results", "success")
    return redirect(url_for('search_payment_receipt', payment_id=new_payment.id))

@app.route('/search_payment/receipt/<int:payment_id>')
def search_payment_receipt(payment_id):
    payment = SearchPayment.query.get_or_404(payment_id)
    return render_template('search_payment_receipt.html', payment=payment)

@app.route('/search_payment/receipt/download/<int:payment_id>')
def download_search_receipt(payment_id):
    from models import SearchPayment, User
    payment = SearchPayment.query.get_or_404(payment_id)
    user = User.query.filter_by(user_id=payment.user_id).first()

    buffer = BytesIO()
    p = canvas.Canvas(buffer)
    p.drawString(100, 800, "Payment Receipt")
    p.drawString(100, 780, f"User: {user.name} ({user.email})")
    p.drawString(100, 760, f"Payment ID: {payment.payment_id}")
    p.drawString(100, 740, f"Order ID: {payment.order_id}")
    p.drawString(100, 720, f"Amount: ₹{payment.amount}.00")
    p.drawString(100, 700, f"Date: {payment.paid_at.strftime('%d-%m-%Y %H:%M')}")
    p.save()
    buffer.seek(0)

    return send_file(buffer, as_attachment=True, download_name='search_receipt.pdf', mimetype='application/pdf')



@app.route('/continue-search', methods=['POST'])
def continue_search():
    if 'user_id' not in session:
        return redirect(url_for('login'))

    country = request.form.get('country')
    program_type = request.form.get('program_type')
    program_name = request.form.get('program_name')
    prev_results_json = request.form.get('prev_results', '[]')
    try:
        prev_results = json.loads(prev_results_json)
    except Exception:
        prev_results = []

    prev_universities = [uni.get('university_name', '').lower() for uni in prev_results if 'university_name' in uni]
    exclude_str = ""
    if prev_universities:
        exclude_str = (
            " Do NOT include these universities in your new results: "
            + ", ".join(prev_universities) + "."
        )

    prompt = (
        f"I need comprehensive, structured university data for institutions located in {country} that offer {program_type} programs in {program_name}. "
        f"Please provide 5-7 more universities, excluding any that have already been listed previously.{exclude_str} "
        "Only include universities that currently exist and officially offer the specified program. "
        "Please gather details from reliable and up-to-date sources only. Ensure the data is accurate and current, preferably for the present academic year or the next, but strictly avoid listing information from past academic years. "
        "When showing tuition or application fees, mention the year in brackets (e.g., INR 25,000 [2025], annual or total). "
        "Ensure the university homepage link is valid and clickable—do not provide course-specific URLs or links that lead to 404 errors. The homepage must resolve properly in a browser. "
        "Now, structure the response as a JSON object using the following exact format and field names: "
        "{"
        "\"universities\": ["
        "{"
        "\"university_name\": \"University Name\","
        "\"country\": \"" + country + "\","
        "\"program_name\": \"" + program_name + "\","
        "\"program_type\": \"" + program_type + "\","
        "\"duration\": \"Program duration (e.g., 2 years, 4 years)\","
        "\"tuition_fees\": \"Annual or total tuition fees with the correct year in brackets (e.g., $25,000 [2025], annual)\","
        "\"application_fees\": \"Application fee amount (e.g., $100 [2025])\","
        "\"eligibility\": {"
        "\"ielts_score\": \"Minimum IELTS score required or 'N/A' if not applicable\","
        "\"toefl_score\": \"Minimum TOEFL score required or 'N/A' if not applicable\","
        "\"sat_score\": \"SAT score requirement or 'N/A' if not applicable\","
        "\"gre_score\": \"GRE score requirement or 'N/A' if not applicable\","
        "\"cgpa\": \"Minimum CGPA or GPA required or 'N/A' if not applicable\""
        "},"
        "\"curriculum_link\": \"Official university homepage URL (not course-specific, must be valid and resolvable)\""
        "}"
        "]"
        "}"
        "Return exactly 5–7 relevant universities if available. "
        "Use \"N/A\" for fields where accurate information is not available. "
        "Do not include any explanation or text before or after the JSON output."
    )

    try:
        response = model.generate_content(prompt)
        raw_response = response.text
        json_text = raw_response

        if "```json" in json_text:
            json_start = json_text.find("```json") + 7
            json_end = json_text.find("```", json_start)
            if json_end != -1:
                json_text = json_text[json_start:json_end].strip()
            else:
                json_text = json_text[json_start:].strip()
        elif "```" in json_text:
            parts = json_text.split("```")
            if len(parts) >= 3:
                json_text = parts[1].strip()
            elif len(parts) == 2:
                json_text = parts[1].strip()
        json_match = re.search(r'\{.*\}', json_text, re.DOTALL)
        if json_match:
            json_text = json_match.group(0)
        universities_data = json.loads(json_text)
        new_universities = universities_data.get('universities', [])
        universities = prev_results + new_universities

        from models import SearchData, db
        search_record = SearchData.query.filter_by(
            user_id=session['user_id'],
            country=country,
            program_type=program_type,
            program_name=program_name
        ).order_by(SearchData.search_date.desc()).first()
        if search_record:
            search_record.search_results = json.dumps(universities)
            search_record.results_count = len(universities)
            db.session.commit()

    except Exception as e:
        print(f"Continue search error: {e}")
        universities = prev_results

    search_paid = False
    if search_record:
        search_paid = SearchPayment.query.filter_by(
            user_id=session['user_id'],
            search_id=search_record.id
        ).first() is not None

    return render_template(
        'search_results.html',
        universities=universities,
        country=country,
        program_type=program_type,
        program_name=program_name,
        prev_results=json.dumps(universities),
        current_search=search_record,
        search_paid=search_paid
    )

@app.route('/download-search', methods=['POST'])
def download_search():
    # Ensure user is logged in
    if 'user_id' not in session:
        flash('Please login to download the report.', 'warning')
        return redirect(url_for('login'))

    user_id = session['user_id']
    country = request.form.get('country')
    program_type = request.form.get('program_type')
    program_name = request.form.get('program_name')
    results_json = request.form.get('prev_results', '[]')
    universities = json.loads(results_json)

    # Find the latest search record for this user and parameters
    search_record = SearchData.query.filter_by(
        user_id=user_id,
        country=country,
        program_type=program_type,
        program_name=program_name
    ).order_by(SearchData.search_date.desc()).first()

    if not search_record:
        flash('Search record not found. Please perform the search again.', 'danger')
        return redirect(url_for('search'))

    # Check if payment exists for this search
    payment = SearchPayment.query.filter_by(
        user_id=user_id,
        search_id=search_record.id
    ).first()

    if not payment:
        flash('Payment required to download the report.', 'danger')
        return redirect(url_for('search_results', country=country, program_type=program_type, program_name=program_name))

    # Payment exists, proceed to generate PDF
    logo_url = url_for('static', filename='Logo.jpeg', _external=True)
    rendered = render_template(
        'search_results_pdf.html',
        universities=universities,
        country=country,
        program_type=program_type,
        program_name=program_name,
        logo_url=logo_url
    )
    pdf_file = io.BytesIO()
    HTML(string=rendered).write_pdf(pdf_file)
    pdf_file.seek(0)

    filename = f"Search_{country}_{program_type}_{program_name}.pdf".replace(" ", "_")
    return send_file(
        pdf_file,
        as_attachment=True,
        download_name=filename,
        mimetype='application/pdf'
    )

@app.route('/download-search-excel', methods=['POST'])
def download_search_excel():
    # Get data from form
    country = request.form.get('country')
    program_type = request.form.get('program_type')
    program_name = request.form.get('program_name')
    results_json = request.form.get('prev_results', '[]')
    universities = json.loads(results_json)

    # Create workbook and worksheet
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Search Results"

    # Header row (add "Program Name" after "University Name")
    ws.append([
        "University Name", "Program Name", "Duration", "Tuition Fees", "Application Fees",
        "IELTS", "TOEFL", "SAT", "GRE", "CGPA", "Curriculum Link"
    ])

    # Data rows (add uni.get("program_name", "") as second value)
    for uni in universities:
        ws.append([
            uni.get("university_name", ""),
            uni.get("program_name", ""),
            uni.get("duration", ""),
            uni.get("tuition_fees", ""),
            uni.get("application_fees", ""),
            uni.get("eligibility", {}).get("ielts_score", ""),
            uni.get("eligibility", {}).get("toefl_score", ""),
            uni.get("eligibility", {}).get("sat_score", ""),
            uni.get("eligibility", {}).get("gre_score", ""),
            uni.get("eligibility", {}).get("cgpa", ""),
            uni.get("curriculum_link", "")
        ])

    ws.insert_rows(1)
    ws.insert_rows(1)
    ws["A1"] = f"Country: {country.upper()} | Program Type: {program_type} | Program Name: {program_name.title()}"

    from io import BytesIO
    output = BytesIO()
    wb.save(output)
    output.seek(0)
    filename = f"Search_{country}_{program_type}_{program_name}.xlsx".replace(" ", "_")
    return send_file(
        output,
        as_attachment=True,
        download_name=filename,
        mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

@app.route('/my-search-history')
def my_search_history():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    searches = SearchData.query.filter_by(user_id=session['user_id']).order_by(SearchData.search_date.desc()).all()
    return render_template('my_search_history.html', searches=searches)

@app.route('/my-search/<int:search_id>')
def my_search_detail(search_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))
    search = SearchData.query.filter_by(id=search_id, user_id=session['user_id']).first()
    if not search:
        return "Search not found or you do not have permission to view it."
    universities = []
    if search.search_results:
        try:
            universities = json.loads(search.search_results)
        except Exception:
            pass
    search_paid = SearchPayment.query.filter_by(
        user_id=session['user_id'],
        search_id=search_id
    ).first() is not None
    
    return render_template('search_results.html',
        universities=universities,
        country=search.country,
        program_type=search.program_type,
        program_name=search.program_name,
        current_search=search,
        search_paid=search_paid
    )

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('home'))

@app.route('/admin')
def admin_dashboard():
    if 'user_id' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    return render_template('admin_dashboard.html')

@app.route('/admin/user/<user_id>/searches')
def admin_user_searches(user_id):
    if 'user_id' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    user = User.query.filter_by(user_id=user_id).first()
    if not user:
        flash("User not found.")
        return redirect(url_for('admin_dashboard'))
    searches = SearchData.query.filter_by(user_id=user_id).all()

    payment_status = {}
    for search in searches:
        payment_status[search.id] = SearchPayment.query.filter_by(search_id=search.id).first() is not None

    return render_template('admin_user_searches.html', user=user, searches=searches, payment_status=payment_status)

@app.route('/admin/user/<user_id>/delete', methods=['POST'])
def admin_delete_user(user_id):
    if 'user_id' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    user = User.query.filter_by(user_id=user_id).first()
    if not user or user.role == 'admin':
        flash("Cannot delete admin or user not found.")
        return redirect(url_for('admin_dashboard'))
    SearchData.query.filter_by(user_id=user_id).delete()
    db.session.delete(user)
    db.session.commit()
    flash("User deleted successfully.")
    return redirect(url_for('admin_dashboard'))

@app.route('/admin/search/<int:search_id>/delete', methods=['POST'])
def admin_delete_search(search_id):
    if 'user_id' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    search = SearchData.query.get(search_id)
    if not search:
        flash("Search record not found.")
        return redirect(url_for('admin_dashboard'))
    user_id = search.user_id
    db.session.delete(search)
    db.session.commit()
    flash("Search record deleted.")
    return redirect(url_for('admin_user_searches', user_id=user_id))

@app.route('/admin/search/<int:search_id>')
def admin_view_search(search_id):
    if 'user_id' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    search = SearchData.query.get(search_id)
    if not search:
        return "Search not found."
    universities = []
    if search.search_results:
        try:
            universities = json.loads(search.search_results)
        except Exception:
            pass
    return render_template('search_results.html',
                           universities=universities,
                           country=search.country,
                           program_type=search.program_type,
                           program_name=search.program_name,
                           from_history=True,
                           search_date=search.search_date)

@app.route('/sop/templates')
def sop_templates():
    sop_templates = [
        {
            'id': 1,
            'title': 'Standard Academic SOP',
            'description': 'A classic format for academic applications, focusing on motivation, academic background, practical experience, and future goals.',
            'content': '''
Statement of Purpose

[Your Name]

[Opening Quote or Personal Motto]
[Brief explanation of how this quote/philosophy relates to your academic or professional journey.]
[Introduction to your field of interest and the program you are applying for. State your main goal or aspiration.]

Early Interest and Motivation

[Describe the origin of your interest in the chosen field. Mention any early experiences, events, or inspirations that sparked your curiosity.]
[Discuss how your academic strengths or extracurricular activities supported your interest in this field.]
[Reference any influential people, media, or events that helped shape your aspirations.]

Academic Background and Relevant Coursework

[Summarize your undergraduate studies, focusing on relevant courses, projects, or research that prepared you for graduate studies.]
[Highlight specific subjects or experiences that deepened your understanding or sparked further interest.]
[Explain how these experiences equipped you with necessary skills or perspectives for your chosen field.]

Practical Experience

[Describe any internships, research projects, or work experiences relevant to your field.]
[Explain your role, what you learned, and how this experience contributed to your academic or professional development.]
[Mention any specific skills or knowledge gained that will help you in your graduate studies.]

Extracurricular Activities and Personal Development

[Discuss any volunteering, community service, or extracurricular activities that shaped your character or perspective.]
[Explain how these experiences contributed to your personal growth, adaptability, or teamwork skills.]
[Include any challenges faced and how you overcame them.]

Future Goals

[State your short-term and long-term career goals.]
[Explain how the graduate program aligns with these goals and how it will help you achieve them.]
[If relevant, mention your desire to contribute to your home country, a specific organization, or the broader community.]

Conclusion

[Summarize your motivation for applying to the specific program and university.]
[Highlight what you hope to gain from the program and how you plan to contribute to the university community.]
[Express gratitude to the admissions committee.]

[Your Name]
[Date]
'''
        },
        {
            'id': 2,
            'title': 'Narrative Journey SOP',
            'description': 'A storytelling approach, weaving personal anecdotes and turning points into a cohesive narrative of academic and personal growth.',
            'content': '''
Statement of Purpose

[[Your Name]

[Opening with a memorable personal story or defining moment.]
[Reflection on how this moment set you on your academic path.]

Discovery and Inspiration

[Describe a pivotal event or realization that sparked your interest in the field.]
[Share how this moment influenced your academic choices and personal philosophy.]

Academic Exploration

[Discuss your undergraduate journey, highlighting key courses, projects, or research.]
[Share how each academic experience shaped your interests and skills.]

Hands-on Learning

[Highlight internships, research, or work experiences that brought theory to life.]
[Describe your contributions, challenges faced, and lessons learned.]

Beyond the Classroom

[Share involvement in extracurriculars, community service, or leadership roles.]
[Reflect on how these experiences developed your character and resilience.]

Vision for the Future

[Describe your long-term aspirations and how the program fits into your journey.]
[Explain how you plan to use your education for broader impact.]

Closing Thoughts

[Reiterate your passion and readiness for the program.]
[Thank the committee for their consideration.]

[Your Name]
[Date]
'''
        },
        {
            'id': 3,
            'title': 'Research-Focused SOP',
            'description': 'Emphasizes academic achievements, research interests, and scholarly goals, ideal for research-heavy programs',
            'content': '''
Statement of Purpose

[Your Name]

[Brief statement of research philosophy or quote.]
[Introduction to your research interests and desired program.]

Academic Foundation

[Outline your academic background, focusing on research-intensive courses and projects.]
[Highlight relevant coursework, publications, or presentations.]

Research Experience

[Detail any research projects, lab work, or internships.]
[Describe your role, methodologies used, and outcomes achieved.]
[Discuss skills developed and how they inform your future research.]

Professional and Technical Skills

[Summarize technical proficiencies and professional experiences.]
[Explain how these skills will support your graduate research.]

Goals and Fit

[State your short-term and long-term research objectives.]
[Explain how the program's faculty, resources, or labs align with your interests.]

Conclusion

[Summarize your readiness and enthusiasm for the program.]
[Express appreciation for the opportunity.]

[Your Name]
[Date]
'''
        },
        {
            'id': 4,
            'title': 'Career-Driven SOP',
            'description': 'Focuses on professional ambitions, practical experience, and how the program bridges academic learning with career advancement.',
            'content': '''
Statement of Purpose

[Your Name]

[Opening with a career-related quote or personal mission statement.]
[Brief overview of your professional ambitions and the program you're applying to.]

Professional Motivation

[Describe the origin of your career interest and key influences.]
[Share relevant work or internship experiences.]

Academic and Practical Preparation

[Outline your academic background, emphasizing courses and projects relevant to your career.]
[Discuss how your studies and professional experiences complement each other.]

Skill Development

[Highlight specific skills gained through work, internships, or extracurriculars.]
[Explain how these skills prepare you for the program and your career.]

Career Objectives

[State your immediate and long-term career goals.]
[Describe how the graduate program will help you achieve them.]

Program Alignment

[Explain why this university and program are ideal for your career path.]
[Mention any unique features, faculty, or resources that attract you.]

Conclusion

[Reaffirm your commitment to your career and the program.]
[Thank the admissions committee.]

[Your Name]
[Date]
'''
        },
        {
            'id': 5,
            'title': 'Community Impact SOP',
            'description': 'Highlights a commitment to social responsibility, community service, and using education for positive societal change.',
            'content': '''
Statement of Purpose
[Your Name]

[Start with a quote or statement about community or social impact.]
[Introduce your commitment to making a difference through your chosen field.]

Inspiration and Early Experiences

[Describe formative experiences that shaped your desire to contribute to society.]
[Share how these experiences influenced your academic and career choices.]

Academic and Extracurricular Engagement

[Summarize your academic background, focusing on service-oriented projects or research.]
[Discuss extracurricular activities, volunteering, or leadership roles.]

Professional Experience

[Describe internships, jobs, or projects that had a social impact.]
[Explain your role and what you learned about serving communities.]

Future Vision

[State your goals for contributing to your community, country, or the world.]
[Describe how the program will help you achieve these goals.]

Conclusion

[Summarize your motivation and readiness.]
[Express gratitude for the opportunity to apply.]

[Your Name]
[Date]
'''
        },
        {
            'id': 6,
            'title': 'Interdisciplinary Explorer SOP',
            'description': 'For applicants with diverse academic interests, focusing on the integration of multiple fields and a holistic approach to learning',
            'content': '''
Statement of Purpose
[Your Name]

[Open with a quote or idea about the value of interdisciplinary learning.]
[Introduce your multifaceted interests and the program you're applying to.]

Journey of Discovery

[Describe how your curiosity led you to explore multiple disciplines.]
[Share examples of how you integrated knowledge from different fields.]

Academic Background

[Summarize your educational journey, highlighting interdisciplinary projects or courses.]
[Explain how this background shaped your approach to problem-solving.]

Practical Experience

[Discuss internships, research, or work that required interdisciplinary thinking.]
[Describe your role and the skills you developed.]

Program Fit and Goals

[Explain how the program's interdisciplinary approach aligns with your interests.]
[State your academic and career objectives.]

Conclusion

[Summarize your enthusiasm and readiness for the program.]
[Express gratitude for the opportunity.]

[Your Name]
[Date]
'''
        }
    ]
    sop_samples = [
    {'name': 'Sample1', 'filename': 'Sample1.docx'},
    {'name': 'Sample2', 'filename': 'Sample2.docx'},
    # Add more samples as needed
    ]

    return render_template('sop_templates.html', sop_templates=sop_templates, sop_samples=sop_samples)

import json
@app.route('/sop/guidelines')
def sop_guidelines():
    return render_template('sop_guidelines.html')

@app.route('/sop/ask-me')
def sop_ask_me():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    questionnaire = SOPQuestionnaire.query.all()
    return render_template('sop_ask_me.html', questionnaire=questionnaire)

@app.route('/sop/fill/<int:questionnaire_id>', methods=['GET', 'POST'])
def sop_fill(questionnaire_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    questionnaire = SOPQuestionnaire.query.get_or_404(questionnaire_id)
    questions = json.loads(questionnaire.questions)
    user_id = session['user_id']

    user_response = SOPUserResponse.query.filter_by(
        user_id=user_id, questionnaire_id=questionnaire_id
    ).first()

    if request.method == 'POST':
        responses = {q: request.form.get(f"answer_{i}", "") for i, q in enumerate(questions)}
        action = request.form.get('action')
        if user_response is None:
            user_response = SOPUserResponse(
                user_id=user_id,
                questionnaire_id=questionnaire_id,
                responses=json.dumps(responses),
                is_locked=(action == 'save_exit')
            )
            db.session.add(user_response)
        else:
            if not user_response.is_locked:
                user_response.responses = json.dumps(responses)
                if action == 'save_exit':
                    user_response.is_locked = True
        user_response.last_saved = datetime.utcnow()
        db.session.commit()

        if action == 'save_exit':
            # Instead of sending mail, redirect to payment
            session['pending_sop'] = {
                'questionnaire_title': questionnaire.title,
                'questions': questions,
                'responses': responses,
                'user_id': user_id,
                'questionnaire_id': questionnaire_id
            }
            return redirect(url_for('sop_payment'))
        else:
            flash('SOP progress saved. You can continue later.', 'info')

    responses = {}
    if user_response:
        responses = json.loads(user_response.responses)
    is_locked = user_response.is_locked if user_response else False

    payment = SOPPayment.query.filter_by(user_id=user_id, questionnaire_id=questionnaire_id).first()
    payment_completed = bool(payment)


    return render_template(
        'sop_fill.html',
        questionnaire=questionnaire,
        questions=questions,
        responses=responses,
        is_locked=is_locked,
        payment_completed=payment_completed
    )

@app.route('/sop/payment', methods=['GET'])
def sop_payment():
    # Prepare payment order
    order_amount = 1 * 100  # INR 1 in paise
    order_currency = 'INR'
    order_receipt = 'order_rcptid_' + str(datetime.utcnow().timestamp()).replace('.', '')
    razorpay_order = razorpay_client.order.create(dict(amount=order_amount, currency=order_currency, receipt=order_receipt, payment_capture='1'))
    session['razorpay_order_id'] = razorpay_order['id']
    return render_template('sop_payment.html', 
        razorpay_order_id=razorpay_order['id'],
        razorpay_key_id=RAZORPAY_KEY_ID,
        amount=order_amount
    )

@app.route('/sop/payment/success', methods=['GET'])
def sop_payment_success():
    payment_id = request.args.get('payment_id')
    order_id = request.args.get('order_id')
    signature = request.args.get('signature')

    params_dict = {
        'razorpay_order_id': order_id,
        'razorpay_payment_id': payment_id,
        'razorpay_signature': signature
    }
    try:
        razorpay_client.utility.verify_payment_signature(params_dict)
    except Exception as e:
        flash("Payment verification failed.", "danger")
        return redirect(url_for('sop_ask_me'))

    sop_data = session.pop('pending_sop', None)
    if not sop_data:
        flash("Session expired. Please try again.", "danger")
        return redirect(url_for('sop_ask_me'))

    # Store necessary info in session for next step
    session['payment_process'] = {
        'payment_id': payment_id,
        'order_id': order_id,
        'sop_data': sop_data
    }

    # Show "please wait" page and redirect after a few seconds
    return render_template('please_wait_sop.html')

@app.route('/sop/payment/process')
def sop_payment_process():
    data = session.pop('payment_process', None)
    if not data:
        flash("Session expired. Please try again.", "danger")
        return redirect(url_for('sop_ask_me'))

    payment_id = data['payment_id']
    order_id = data['order_id']
    sop_data = data['sop_data']

    # The rest of your original processing code:
    word_filename = create_sop_word_doc(sop_data['questionnaire_title'], sop_data['questions'], sop_data['responses'])
    admin_email = app.config['MAIL_USERNAME']
    user_obj = User.query.filter_by(user_id=sop_data['user_id']).first()
    user_email = user_obj.email if user_obj else None
    subject = f'New SOP Submission from {user_email}'
    body = f'A new SOP has been submitted by {user_email}. See attached document.'
    send_email_with_attachment(admin_email, subject, body, word_filename)
    if user_email:
        send_auto_sop_response_email(user_email)
    if os.path.exists(word_filename):
        os.remove(word_filename)

    payment = SOPPayment(
        user_id=sop_data['user_id'],
        questionnaire_id=sop_data['questionnaire_id'],
        payment_id=payment_id,
        order_id=order_id,
        amount=1,
        paid_at=datetime.utcnow()
    )
    db.session.add(payment)
    db.session.commit()

    session['last_payment_id'] = payment.id

    flash('Payment successful! SOP sent to admin. Confirmation sent to your email.', 'success')
    return redirect(url_for('sop_payment_message'))


@app.route('/sop/payment/success/message')
def sop_payment_message():
    return render_template('payment_sop_success.html')

@app.route('/sop/payment/receipt')
def download_sop_receipt():
    payment_id = session.get('last_payment_id')
    if not payment_id:
        flash("No recent payment found.", "danger")
        return redirect(url_for('sop_ask_me'))
    payment = SOPPayment.query.get(payment_id)
    user = User.query.filter_by(user_id=payment.user_id).first()

    buffer = BytesIO()
    p = canvas.Canvas(buffer)
    p.drawString(100, 800, "Payment Receipt")
    p.drawString(100, 780, f"User: {user.name} ({user.email})")
    p.drawString(100, 760, f"Payment ID: {payment.payment_id}")
    p.drawString(100, 740, f"Order ID: {payment.order_id}")
    p.drawString(100, 720, f"Amount: ₹{payment.amount}.00")
    p.drawString(100, 700, f"Date: {payment.paid_at.strftime('%d-%m-%Y %H:%M')}")
    p.save()
    buffer.seek(0)

    return send_file(buffer, as_attachment=True, download_name='receipt.pdf', mimetype='application/pdf')

@app.route('/sop/questionnaire/add', methods=['GET', 'POST'])
def add_sop_questionnaire():
    if 'user_id' not in session or session.get('role') != 'admin':
        flash("Only admins can add SOP Questionnaire.", "danger")
        return redirect(url_for('sop_ask_me'))

    if request.method == 'POST':
        title = request.form.get('title')
        questions_raw = request.form.get('questions')
        note = request.form.get('note')
        questions = [q.strip() for q in questions_raw.split('\n') if q.strip()]
        if not title or not questions:
            flash("Title and questions are required.", "danger")
            return render_template('add_sop_questionnaire.html')
        new_questionnaire = SOPQuestionnaire(
            title=title,
            questions=json.dumps(questions),
            note=note,
            created_by=session['user_id']
        )
        db.session.add(new_questionnaire)
        db.session.commit()
        flash("SOP Questionnaire added!", "success")
        return redirect(url_for('sop_ask_me'))
    return render_template('add_sop_questionnaire.html')

@app.route('/sop/questionnaire/edit/<int:questionnaire_id>', methods=['GET', 'POST'])
def edit_sop_questionnaire(questionnaire_id):
    if 'user_id' not in session or session.get('role') != 'admin':
        flash("Only admins can edit SOP Questionnaire.", "danger")
        return redirect(url_for('lor_ask_me'))

    questionnaire = SOPQuestionnaire.query.get_or_404(questionnaire_id)
    if request.method == 'POST':
        title = request.form.get('title')
        questions_raw = request.form.get('questions')
        note = request.form.get('note') 
        questions = [q.strip() for q in questions_raw.split('\n') if q.strip()]
        if not title or not questions:
            flash("Title and questions are required.", "danger")
            return render_template('edit_sop_questionnaire.html', questionnaire=questionnaire, questions_raw=questions_raw, note=note)
        questionnaire.title = title
        questionnaire.questions = json.dumps(questions)
        questionnaire.note = note
        db.session.commit()
        flash("SOP Questionnaire updated!", "success")
        return redirect(url_for('sop_ask_me'))
    questions_raw = "\n".join(json.loads(questionnaire.questions))
    return render_template('edit_sop_questionnaire.html', questionnaire=questionnaire, questions_raw=questions_raw, note=questionnaire.note)

@app.route('/sop/questionnaire/delete/<int:questionnaire_id>', methods=['POST'])
def delete_sop_questionnaire(questionnaire_id):
    if 'user_id' not in session or session.get('role') != 'admin':
        flash("Only admins can delete SOP Questionnaire.", "danger")
        return redirect(url_for('sop_ask_me'))

    questionnaire = SOPQuestionnaire.query.get_or_404(questionnaire_id)
    db.session.delete(questionnaire)
    db.session.commit()
    flash("SOP Questionnaire deleted!", "success")
    return redirect(url_for('sop_ask_me'))

@app.route('/lor/templates')
def lor_templates():
    lor_templates = [
        {
            'id': 1,
            'title': 'Academic Excellence LOR',
            'description': 'Highlights the candidate’s academic achievements, perseverance, and growth as observed by a university professor.',
            'content': '''
Letter of Recommendation

[Recommender’s Name]  
[Recommender’s Title]  
[Department/Institution]  
[Contact Information]  
[Date]

LETTER OF RECOMMENDATION

I am writing to recommend [Candidate’s Name] for admission to your esteemed [program/university]. I have had the pleasure of teaching [him/her/them] in [course names] at [Institution], where [he/she/they] consistently demonstrated a strong academic record and a deep understanding of the subject matter.

[Candidate’s Name] excelled in both coursework and laboratory settings, achieving top grades and displaying keen analytical skills. Despite initial challenges in some assessments, [he/she/they] showed remarkable perseverance, actively seeking clarification and striving for improvement.

Beyond academics, [Candidate’s Name] stood out for [his/her/their] leadership in organizing [event/fest name] and guiding peers as a committee head. [His/Her/Their] innovative ideas and problem-solving abilities were instrumental to the team’s success.

[He/She/They] has shown a commitment to self-improvement and growth, making [him/her/them] an ideal candidate for your program. I highly recommend [Candidate’s Name] and am confident [he/she/they] will excel in [his/her/their] chosen field.

Sincerely,  
[Recommender’s Name]  
[Signature, if applicable]
'''
        },
        {
            'id': 2,
            'title': 'Research and Practical Skills LOR',
            'description': 'Focuses on the candidate’s research aptitude, technical abilities, and project experience.',
            'content': '''
Letter of Recommendation

[Recommender’s Name]  
[Recommender’s Position]  
[Department/Institution]  
[Date]

LETTER OF RECOMMENDATION

I am pleased to support [Candidate’s Name] in [his/her/their] application for [program/degree] at your institution. As [his/her/their] [professor/project supervisor], I have observed [his/her/their] dedication to both theoretical and practical aspects of [subject/field].

[Candidate’s Name] excelled in [course/lab], demonstrating a passion for hands-on learning and an ability to apply knowledge to real-world problems. Under my guidance, [he/she/they] completed a project titled “[Project Title],” where [he/she/they] showcased technical skills, creativity, and determination.

[He/She/They] is also known for effective teamwork and leadership in [event/club], and for continually seeking opportunities for growth. [Candidate’s Name] has my strong endorsement for [program/degree] at your university.

Sincerely,  
[Recommender’s Name]

'''
        },
        {
            'id': 3,
            'title': 'Holistic Student LOR',
            'description': 'Emphasizes academic, extracurricular, and personal qualities for a well-rounded recommendation',
            'content': '''
Letter of Recommendation

[Recommender’s Name]  
[Position/Department]  
[Institution/Organization]  
[Date]

To Whom It May Concern,

I am delighted to recommend [Candidate’s Name] for [program/degree] at your institution. During [his/her/their] time at [Institution], [he/she/they] distinguished [himself/herself/themself] through academic excellence, active participation in extracurricular activities, and exemplary character.

[He/She/They] has achieved high marks in [subject/course], contributed to classroom discussions, and completed projects with creativity and diligence. [Candidate’s Name] also played a key role in [club/event], demonstrating leadership and teamwork.

[He/She/They] is a motivated learner who seeks out new challenges and approaches tasks with enthusiasm. I am confident [he/she/they] will excel in your program and contribute positively to your academic community.

Sincerely,  
[Recommender’s Name]
'''
        },
        {
            'id': 4,
            'title': 'Personal Growth and Transformation LOR',
            'description': 'Highlights the candidate’s journey, personal development, and adaptability',
            'content': '''
Letter of Recommendation

[Recommender’s Name]  
[Title/Role]  
[School/Institution]  
[Date]

Dear Admissions Committee,

It is my pleasure to recommend [Candidate’s Name] for admission to your [program/degree]. I have known [him/her/them] as [his/her/their] [teacher/mentor] for [duration], and have witnessed [his/her/their] remarkable transformation and growth.

Initially reserved, [Candidate’s Name] has evolved into a confident, engaged student who actively participates in class and extracurricular activities. [He/She/They] has shown resilience in overcoming challenges, improved communication skills, and taken on leadership roles in [event/club].

[He/She/They] is dedicated, hardworking, and eager to contribute to your institution. I highly recommend [Candidate’s Name] for your consideration.

Sincerely,  
[Recommender’s Name]
'''
        },
        {
            'id': 5,
            'title': 'Professional and Leadership LOR',
            'description': 'Focuses on the candidate’s professional attitude, leadership, and initiative.',
            'content': '''
Letter of Recommendation
[Recommender’s Name]  
[Title]  
[Department/Organization]  
[Date]

LETTER OF RECOMMENDATION

I am happy to recommend [Candidate’s Name] for [program/position] at your esteemed institution. As [his/her/their] [professor/supervisor], I have observed [his/her/their] proactive approach to learning and leadership in various projects and events.

[Candidate’s Name] has demonstrated strong organizational skills as [role] in [event/club], and has consistently shown initiative in both academic and extracurricular settings. [He/She/They] is dependable, articulate, and works well in diverse teams.

I am confident that [Candidate’s Name] will bring the same level of excellence and commitment to your program.

Sincerely,  
[Recommender’s Name]

'''
        }
    ]
    lor_samples = [
    {'name': 'Academic_LOR_1', 'filename': 'Academic_LOR_1.docx'},
    {'name': 'Academic_LOR_2', 'filename': 'Academic_LOR_2.docx'},
    {'name': 'Professional_LOR', 'filename': 'Professional_LOR.docx'}
    # Add more samples as needed
    ]

    return render_template('lor_templates.html', lor_templates=lor_templates, lor_samples=lor_samples)

@app.route('/lor/questionnaire/add', methods=['GET', 'POST'])
def add_lor_questionnaire():
    if 'user_id' not in session or session.get('role') != 'admin':
        flash("Only admins can add LOR Questionnaire.", "danger")
        return redirect(url_for('lor_ask_me'))

    if request.method == 'POST':
        title = request.form.get('title')
        questions_raw = request.form.get('questions')
        note = request.form.get('note')
        questions = [q.strip() for q in questions_raw.split('\n') if q.strip()]
        if not title or not questions:
            flash("Title and questions are required.", "danger")
            return render_template('add_lor_questionnaire.html')
        new_questionnaire = LORQuestionnaire(
            title=title,
            questions=json.dumps(questions),
            note=note,
            created_by=session['user_id']
        )
        db.session.add(new_questionnaire)
        db.session.commit()
        flash("LOR Questionnaire added!", "success")
        return redirect(url_for('lor_ask_me'))
    return render_template('add_lor_questionnaire.html')

@app.route('/lor/questionnaire/edit/<int:questionnaire_id>', methods=['GET', 'POST'])
def edit_lor_questionnaire(questionnaire_id):
    if 'user_id' not in session or session.get('role') != 'admin':
        flash("Only admins can edit LOR Questionnaire.", "danger")
        return redirect(url_for('lor_ask_me'))

    questionnaire = LORQuestionnaire.query.get_or_404(questionnaire_id)
    if request.method == 'POST':
        title = request.form.get('title')
        questions_raw = request.form.get('questions')
        note = request.form.get('note')
        questions = [q.strip() for q in questions_raw.split('\n') if q.strip()]
        if not title or not questions:
            flash("Title and questions are required.", "danger")
            return render_template('edit_lor_questionnaire.html', questionnaire=questionnaire, questions_raw=questions_raw, note=note)
        questionnaire.title = title
        questionnaire.questions = json.dumps(questions)
        questionnaire.note = note
        db.session.commit()
        flash("LOR Questionnaire updated!", "success")
        return redirect(url_for('lor_ask_me'))
    questions_raw = "\n".join(json.loads(questionnaire.questions))
    return render_template('edit_lor_questionnaire.html', questionnaire=questionnaire, questions_raw=questions_raw, note=questionnaire.note)

@app.route('/lor/questionnaire/delete/<int:questionnaire_id>', methods=['POST'])
def delete_lor_questionnaire(questionnaire_id):
    if 'user_id' not in session or session.get('role') != 'admin':
        flash("Only admins can delete LOR Questionnaire.", "danger")
        return redirect(url_for('lor_ask_me'))

    questionnaire = LORQuestionnaire.query.get_or_404(questionnaire_id)
    db.session.delete(questionnaire)
    db.session.commit()
    flash("LOR Questionnaire deleted!", "success")
    return redirect(url_for('lor_ask_me'))

@app.route('/lor/ask-me')
def lor_ask_me():
    if 'user_id' not in session:
        return redirect(url_for('login'))
    questionnaire = LORQuestionnaire.query.all()
    return render_template('lor_ask_me.html', questionnaire=questionnaire)

@app.route('/lor/fill/<int:questionnaire_id>', methods=['GET', 'POST'])
def lor_fill(questionnaire_id):
    if 'user_id' not in session:
        return redirect(url_for('login'))

    questionnaire = LORQuestionnaire.query.get_or_404(questionnaire_id)
    questions = json.loads(questionnaire.questions)
    user_id = session['user_id']

    user_response = LORUserResponse.query.filter_by(
        user_id=user_id, questionnaire_id=questionnaire_id
    ).first()

    if request.method == 'POST':
        responses = {q: request.form.get(f"answer_{i}", "") for i, q in enumerate(questions)}
        action = request.form.get('action')
        if user_response is None:
            user_response = LORUserResponse(
                user_id=user_id,
                questionnaire_id=questionnaire_id,
                responses=json.dumps(responses),
                is_locked=(action == 'save_exit')
            )
            db.session.add(user_response)
        else:
            if not user_response.is_locked:
                user_response.responses = json.dumps(responses)
                if action == 'save_exit':
                    user_response.is_locked = True
        user_response.last_saved = datetime.utcnow()
        db.session.commit()

        if action == 'save_exit':
            session['pending_lor'] = {
                'questionnaire_title': questionnaire.title,
                'questions': questions,
                'responses': responses,
                'user_id': user_id,
                'questionnaire_id': questionnaire_id
            }
            return redirect(url_for('lor_payment'))
        else:
            flash('LOR progress saved. You can continue later.', 'info')

    responses = {}
    if user_response:
        responses = json.loads(user_response.responses)
    is_locked = user_response.is_locked if user_response else False

    # Payment check (if you have payment for LOR)
    payment = LORPayment.query.filter_by(user_id=user_id, questionnaire_id=questionnaire_id).first()
    payment_completed = bool(payment)

    return render_template(
        'lor_fill.html',
        questionnaire=questionnaire,
        questions=questions,
        responses=responses,
        is_locked=is_locked,
        payment_completed=payment_completed
    )

@app.route('/lor/payment', methods=['GET'])
def lor_payment():
    # Prepare payment order
    order_amount = 1 * 100  # INR 1 in paise
    order_currency = 'INR'
    order_receipt = 'order_rcptid_' + str(datetime.utcnow().timestamp()).replace('.', '')
    razorpay_order = razorpay_client.order.create(dict(amount=order_amount, currency=order_currency, receipt=order_receipt, payment_capture='1'))
    session['razorpay_order_id'] = razorpay_order['id']
    return render_template('lor_payment.html', 
        razorpay_order_id=razorpay_order['id'],
        razorpay_key_id=RAZORPAY_KEY_ID,
        amount=order_amount
    )

@app.route('/lor/payment/success', methods=['GET'])
def lor_payment_success():
    payment_id = request.args.get('payment_id')
    order_id = request.args.get('order_id')
    signature = request.args.get('signature')

    params_dict = {
        'razorpay_order_id': order_id,
        'razorpay_payment_id': payment_id,
        'razorpay_signature': signature
    }
    try:
        razorpay_client.utility.verify_payment_signature(params_dict)
    except Exception as e:
        flash("Payment verification failed.", "danger")
        return redirect(url_for('lor_ask_me'))

    lor_data = session.pop('pending_lor', None)
    if not lor_data:
        flash("Session expired. Please try again.", "danger")
        return redirect(url_for('lor_ask_me'))

    # Store necessary info in session for next step
    session['payment_process'] = {
        'payment_id': payment_id,
        'order_id': order_id,
        'lor_data': lor_data
    }

    # Show "please wait" page and redirect after a few seconds
    return render_template('please_wait_lor.html')

@app.route('/lor/payment/process')
def lor_payment_process():
    data = session.pop('payment_process', None)
    if not data:
        flash("Session expired. Please try again.", "danger")
        return redirect(url_for('lor_ask_me'))

    payment_id = data['payment_id']
    order_id = data['order_id']
    lor_data = data['lor_data']

    # The rest of your original processing code:
    word_filename = create_lor_word_doc(lor_data['questionnaire_title'], lor_data['questions'], lor_data['responses'])
    admin_email = app.config['MAIL_USERNAME']
    user_obj = User.query.filter_by(user_id=lor_data['user_id']).first()
    user_email = user_obj.email if user_obj else None
    subject = f'New LOR Submission from {user_email}'
    body = f'A new LOR has been submitted by {user_email}. See attached document.'
    send_email_with_attachment(admin_email, subject, body, word_filename)
    if user_email:
        send_auto_lor_response_email(user_email)
    if os.path.exists(word_filename):
        os.remove(word_filename)

    payment = LORPayment(
        user_id=lor_data['user_id'],
        questionnaire_id=lor_data['questionnaire_id'],
        payment_id=payment_id,
        order_id=order_id,
        amount=1,
        paid_at=datetime.utcnow()
    )
    db.session.add(payment)
    db.session.commit()

    session['last_lor_payment_id'] = payment.id

    flash('Payment successful! LOR sent to admin. Confirmation sent to your email.', 'success')
    return redirect(url_for('lor_payment_message'))


@app.route('/lor/payment/success/message')
def lor_payment_message():
    return render_template('payment_lor_success.html')

@app.route('/lor/payment/receipt')
def download_lor_receipt():
    payment_id = session.get('last_lor_payment_id')
    if not payment_id:
        flash("No recent payment found.", "danger")
        return redirect(url_for('lor_ask_me'))
    payment = LORPayment.query.get(payment_id)
    user = User.query.filter_by(user_id=payment.user_id).first()
    buffer = BytesIO()
    p = canvas.Canvas(buffer)
    p.drawString(100, 800, "Payment Receipt")
    p.drawString(100, 780, f"User: {user.name} ({user.email})")
    p.drawString(100, 760, f"Payment ID: {payment.payment_id}")
    p.drawString(100, 740, f"Order ID: {payment.order_id}")
    p.drawString(100, 720, f"Amount: ₹{payment.amount}.00")
    p.drawString(100, 700, f"Date: {payment.paid_at.strftime('%d-%m-%Y %H:%M')}")
    p.save()
    buffer.seek(0)

    return send_file(buffer, as_attachment=True, download_name='lor_receipt.pdf', mimetype='application/pdf')

@app.route('/admin/user/searches')
def admin_user_search_list():
    if 'user_id' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    users = User.query.all()
    return render_template('admin_user_search_list.html', users=users)

@app.route('/admin/user/sop-status')
def admin_user_sop_status():
    if 'user_id' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    users = User.query.all()
    sop_questionnaire = SOPQuestionnaire.query.all()
    status = []
    for user in users:
        for questionnaire in sop_questionnaire:
            response = SOPUserResponse.query.filter_by(user_id=user.user_id, questionnaire_id=questionnaire.id).first()
            payment = SOPPayment.query.filter_by(user_id=user.user_id, questionnaire_id=questionnaire.id).first()
            status.append({
                'user': user,
                'questionnaire': questionnaire,
                'is_filled': bool(response),
                'is_locked': response.is_locked if response else False,
                'response_id': response.id if response else None,
                'payment_completed': bool(payment)
            })

    return render_template('admin_user_sop_status.html', status=status)

@app.route('/admin/user/sop-response/delete/<int:response_id>', methods=['POST'])
def admin_delete_user_sop_response(response_id):
    if 'user_id' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    response = SOPUserResponse.query.get_or_404(response_id)
    payment = SOPPayment.query.filter_by(user_id=response.user_id, questionnaire_id=response.questionnaire_id).first()
    if payment:
        db.session.delete(payment)
    db.session.delete(response)
    db.session.commit()
    flash("SOP response and related payment record deleted.", "success")
    return redirect(url_for('admin_user_sop_status'))

@app.route('/admin/user/lor-status')
def admin_user_lor_status():
    if 'user_id' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    users = User.query.all()
    lor_questionnaire = LORQuestionnaire.query.all()
    status = []
    for user in users:
        for questionnaire in lor_questionnaire:
            response = LORUserResponse.query.filter_by(user_id=user.user_id, questionnaire_id=questionnaire.id).first()
            payment = LORPayment.query.filter_by(user_id=user.user_id, questionnaire_id=questionnaire.id).first()
            status.append({
                'user': user,
                'questionnaire': questionnaire,
                'is_filled': bool(response),
                'is_locked': response.is_locked if response else False,
                'response_id': response.id if response else None,
                'payment_completed': bool(payment)
            })
    return render_template('admin_user_lor_status.html', status=status)

@app.route('/admin/user/lor-response/delete/<int:response_id>', methods=['POST'])
def admin_delete_user_lor_response(response_id):
    if 'user_id' not in session or session.get('role') != 'admin':
        return redirect(url_for('login'))
    response = LORUserResponse.query.get_or_404(response_id)
    payment = LORPayment.query.filter_by(user_id=response.user_id, questionnaire_id=response.questionnaire_id).first()
    if payment:
        db.session.delete(payment)
    db.session.delete(response)
    db.session.commit()
    flash("LOR response and related payment record deleted.", "success")
    return redirect(url_for('admin_user_lor_status'))

@app.route('/sop/autosave', methods=['POST'])
def sop_autosave_endpoint():
    if 'user_id' not in session:
        return jsonify({'status': 'unauthorized'}), 401

    user_id = session['user_id']
    questionnaire_id = request.form.get('questionnaire_id')
    # Collect answers from the form
    answers = {}
    for key in request.form:
        if key.startswith('answer_'):
            idx = int(key.split('_')[1])
            answers[key] = request.form[key]

    questionnaire = SOPQuestionnaire.query.get(questionnaire_id)
    questions = json.loads(questionnaire.questions)

    responses = {questions[int(key.split('_')[1])]: value for key, value in answers.items()}

    user_response = SOPUserResponse.query.filter_by(user_id=user_id, questionnaire_id=questionnaire_id).first()
    if user_response is None:
        user_response = SOPUserResponse(
            user_id=user_id,
            questionnaire_id=questionnaire_id,
            responses=json.dumps(responses),
            is_locked=False
        )
        db.session.add(user_response)
    else:
        if not user_response.is_locked:
            user_response.responses = json.dumps(responses)
    user_response.last_saved = datetime.utcnow()
    db.session.commit()

    return jsonify({'status': 'success'})

@app.route('/lor/autosave', methods=['POST'])
def lor_autosave_endpoint():
    if 'user_id' not in session:
        return jsonify({'status': 'unauthorized'}), 401

    user_id = session['user_id']
    questionnaire_id = request.form.get('questionnaire_id')
    answers = {}
    for key in request.form:
        if key.startswith('answer_'):
            idx = int(key.split('_')[1])
            answers[key] = request.form[key]

    questionnaire = LORQuestionnaire.query.get(questionnaire_id)
    questions = json.loads(questionnaire.questions)

    responses = {questions[int(key.split('_')[1])]: value for key, value in answers.items()}

    user_response = LORUserResponse.query.filter_by(user_id=user_id, questionnaire_id=questionnaire_id).first()
    if user_response is None:
        user_response = LORUserResponse(
            user_id=user_id,
            questionnaire_id=questionnaire_id,
            responses=json.dumps(responses),
            is_locked=False
        )
        db.session.add(user_response)
    else:
        if not user_response.is_locked:
            user_response.responses = json.dumps(responses)
    user_response.last_saved = datetime.utcnow()
    db.session.commit()

    return jsonify({'status': 'success'})

@app.route('/ai-help', methods=['POST'])
def ai_help():
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401

    question = request.json.get('question')
    current_answer = request.json.get('current_answer', '')

    if not question:
        return jsonify({'success': False, 'message': 'No question provided.'}), 400

    # Compose prompt for Gemini
    prompt = (
        f"I am filling out a university application questionnaire. "
        f"The question is: \"{question}\".\n"
    )
    if current_answer:
        prompt += f"My current draft answer is: \"{current_answer}\".\n"
    prompt += (
        "Please provide a strong, relevant, and original answer to this question. "
        "Make it suitable for an academic application and avoid generic phrases."
    )

    try:
        response = model.generate_content(prompt)
        ai_suggestion = response.text.strip()
        return jsonify({'success': True, 'suggestion': ai_suggestion})
    except Exception as e:
        return jsonify({'success': False, 'message': f'AI error: {e}'})

@app.route('/ai_edit_section', methods=['POST'])
def ai_edit_section():
    if 'user_id' not in session:
        return jsonify({'edited_content': '', 'error': 'Unauthorized'}), 401

    data = request.get_json()
    content = data.get('content', '')
    action = data.get('action', '')
    retry = data.get('retry', False)

    # Extract LaTeX header and footer
    header_match = re.match(r'(\\section\*?\{[^}]+\}.*?\\\\\s*)', content, re.DOTALL)
    header = header_match.group(1) if header_match else ''
    footer_match = re.search(r'(%.*)$', content, re.MULTILINE)
    footer = footer_match.group(1) if footer_match else ''
    text_start = len(header)
    text_end = content.find(footer) if footer else len(content)
    main_text = content[text_start:text_end].strip()

    # Build prompt for Gemini
    if action == 'fix':
        prompt = (
            "You are a professional editor and writing expert. Please improve the following text by: "
            "Correcting any grammatical or spelling mistakes. Making the sentence structures clear and fluent. "
            "Enhancing the vocabulary to make it more natural, elegant, and easy to read. "
            "Staying true to the author's original intent, style, and tone. "
            "Providing a polished and coherent version of the text, without adding additional content or changing its meaning.\n\n"
            f"{main_text}"
        )
    elif action == 'expand':
        prompt = (
            "You are a professional writer with a talent for adding depth and richness to a piece of text while retaining its main message and style. "
            "Please expand the following text by adding details, explanations, or additional context to make it more comprehensive, fluent, and engaging, without straying from its original intent or adding misinformation. "
            "Keep the tone, style, and main points consistent with the original text. Please return only the enhanced version of the text with no additional explanations or comments. Here’s the text you should expand:\n\n"
            f"{main_text}"
        )
    elif action == 'rewrite':
        prompt = (
            "You are a professional editor and expert at generating creative and fluent text while retaining its main message, style, and intent. "
            "Please provide a new and different version of the following text, adding variation in sentence structure, vocabulary, or expression, but preserving its core meaning. "
            "Make sure your response is clear, natural, polished, and coherent, without straying from or adding additional content. Please return just the new version of the text with no additional explanations or comments.\n\n"
            f"{main_text}"
        )
    else:
        prompt = main_text

    if retry:
        prompt += (
            "\nPlease provide a new and different version of the text, varying sentence structure and vocabulary, but preserving the core meaning."
        )

    try:
        # Gemini API call (see [4], [5])
        response = model.generate_content(prompt)
        ai_text = response.text.strip()
    except Exception as e:
        return jsonify({'edited_content': '', 'error': f'AI error: {e}'}), 500

    # Recombine with LaTeX header/footer
    edited_content = header + ai_text
    if footer:
        edited_content += "\n" + footer

    return jsonify({'edited_content': edited_content})

@app.route('/ai-edit', methods=['POST'])
def ai_edit():
    if 'user_id' not in session:
        return jsonify({'success': False, 'message': 'Unauthorized'}), 401

    data = request.get_json()
    text = data.get('text', '')
    edit_type = data.get('edit_type', '')
    retry = data.get('retry', False)

    if not text or not edit_type:
        return jsonify({'success': False, 'message': 'No text or edit type provided.'}), 400

    if edit_type == 'improve':
        prompt = (
            "You are a professional editor and writing expert. Please improve the following text by: "
            "Correcting any grammatical or spelling mistakes. Making the sentence structures clear and fluent. "
            "Enhancing the vocabulary to make it more natural, elegant, and easy to read. "
            "Staying true to the author's original intent, style, and tone. "
            "Providing a polished and coherent version of the text, without adding additional content or changing its meaning.\n\n"
            f"{text}"
        )
    elif edit_type == 'grammar':
        prompt = (
            "Correct any spelling and grammar mistakes in the following academic application answer, "
            "but do not change the meaning:\n\n"
            f"{text}"
        )
    elif edit_type == 'summarize':
        prompt = (
            "You are a professional editor and expert at condensing information while retaining its main message. Please summarize the following text in a clear, fluent, and natural way, reducing its length but preserving its key points, tone, and intent. Make sure your summary is accurate, easy to read, and coherent, without adding additional details or changing its meaning. Please return only the simplified version of the text with no additional explanations or comments. Here’s the text you should summarize:\n\n"
            f"{text}"
        )
    elif edit_type == 'expand':
        prompt = (
            "You are a professional writer with a talent for adding depth and richness to a piece of text while retaining its main message and style. Please expand the following text by adding details, explanations, or additional context to make it more comprehensive, fluent, and engaging, without straying from its original intent or adding misinformation. Keep the tone, style, and main points consistent with the original text. Please return only the enhanced version of the text with no additional explanations or comments. Here’s the text you should expand:\n\n"
            f"{text}"
        )
    else:
        return jsonify({'success': False, 'message': 'Invalid edit type.'}), 400

    if retry:
        prompt += "\nYou are a professional editor and expert at generating creative and fluent text while retaining its main message, style, and intent. Please provide a new and different version of the following text, adding variation in sentence structure, vocabulary, or expression, but preserving its core meaning. Make sure your response is clear, natural, polished, and coherent, without straying from or adding additional content. Please return just the new version of the text with no additional explanations or comments."

    try:
        response = model.generate_content(prompt)
        ai_suggestion = response.text.strip()
        return jsonify({'success': True, 'suggestion': ai_suggestion})
    except Exception as e:
        return jsonify({'success': False, 'message': f'AI error: {e}'})
    
TEMPLATES = {}
USER_DATA = {}

@app.route('/admin/template', methods=['GET', 'POST'])
def admin_template():
    if request.method == 'POST':
        template_json = request.json
        template_id = str(int(datetime.now().timestamp()))
        TEMPLATES[template_id] = template_json
        return jsonify({"success": True, "template_id": template_id})
    return render_template('admin_template_builder.html')

@app.route('/admin/templates')
def admin_templates():
    templates = ResumeTemplate.query.all()
    return render_template('admin_templates.html', templates=templates)

@app.route('/admin/template/new', methods=['GET', 'POST'])
def admin_template_new():
    if request.method == 'POST':
        name = request.form['name']
        description = request.form['description']
        template_json = request.form['template_json']
        template = ResumeTemplate(
            name=name,
            description=description,
            template_json=json.loads(template_json)
        )
        db.session.add(template)
        db.session.commit()
        return redirect(url_for('admin_templates'))
    return render_template('admin_template_builder.html')

@app.route('/admin/template/delete/<int:template_id>', methods=['POST'])
def admin_template_delete(template_id):
    template = ResumeTemplate.query.get_or_404(template_id)
    db.session.delete(template)
    db.session.commit()
    return jsonify({'success': True})


@app.route('/resume/templates')
def resume_templates():
    if session.get('role') == 'admin':
        templates = ResumeTemplate.query.all()
        return render_template('admin_templates.html', templates=templates)
    else:
        templates = ResumeTemplate.query.all()
        return render_template('resume_templates.html', templates=templates)

@app.route('/resume/editor/<int:template_id>')
def resume_editor(template_id):
    template = ResumeTemplate.query.get_or_404(template_id)
    user_id = session.get('user_id', 1)  # Replace with real user auth
    user_resume = UserResume.query.filter_by(user_id=user_id, template_id=template_id).first()
    user_data = user_resume.data if user_resume else {}
    return render_template('resume_editor.html',
                           template=template.template_json,
                           user_data=json.dumps(user_data),
                           template_id=template_id)

# Autosave
@app.route('/resume/auto_save', methods=['POST'])
def auto_save_resume():
    data = request.json
    template_id = data.get('template_id')
    fields = data.get('fields', {})
    user_id = session.get('user_id', 1)
    user_resume = UserResume.query.filter_by(user_id=user_id, template_id=template_id).first()
    if not user_resume:
        user_resume = UserResume(user_id=user_id, template_id=template_id, data=fields, last_saved=datetime.utcnow())
        db.session.add(user_resume)
    else:
        user_resume.data = fields
        user_resume.last_saved = datetime.utcnow()
    db.session.commit()
    return jsonify({'success': True})

if __name__ == '__main__':
    app.run(debug=True)
