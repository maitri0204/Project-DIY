from flask_sqlalchemy import SQLAlchemy
from datetime import datetime
from werkzeug.security import generate_password_hash, check_password_hash
from flask_login import UserMixin  # Add this import

db = SQLAlchemy()

class User(db.Model, UserMixin):  # Add UserMixin inheritance
    __tablename__ = 'users'
    
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.String(100), unique=True, nullable=False)
    role = db.Column(db.String(20), default='student')
    name = db.Column(db.String(100), nullable=False)
    email = db.Column(db.String(100), unique=True, nullable=False)
    mobile = db.Column(db.String(20))
    city = db.Column(db.String(50))
    institute = db.Column(db.String(200))
    password = db.Column(db.String(255), nullable=True)
    password_set_token = db.Column(db.String(128), nullable=True)
    password_set_expiry = db.Column(db.DateTime, nullable=True)
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    
    searches = db.relationship('SearchData', backref='user', lazy=True, cascade='all, delete-orphan')

    # Add password verification method
    def check_password(self, password):
        return check_password_hash(self.password, password)

    # Add password hashing method
    def set_password(self, password):
        self.password = generate_password_hash(password)

    def __repr__(self):
        return f'<User {self.email}>'

class SearchData(db.Model):
    __tablename__ = 'search_data'
    
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.String(100), db.ForeignKey('users.user_id'), nullable=False, index=True)
    country = db.Column(db.String(100), nullable=False)
    program_type = db.Column(db.String(100), nullable=False)
    program_name = db.Column(db.String(200), nullable=False)
    search_results = db.Column(db.Text)
    results_count = db.Column(db.Integer, default=0)
    search_date = db.Column(db.DateTime, default=datetime.utcnow, index=True)
    
    __table_args__ = (
        db.Index('idx_user_search', 'user_id', 'country', 'program_type', 'program_name'),
        db.Index('idx_user_date', 'user_id', 'search_date'),
    )
    
    def __repr__(self):
        return f'<SearchData {self.user_id} - {self.program_name} in {self.country}>'
    
    def to_dict(self):
        return {
            'id': self.id,
            'user_id': self.user_id,
            'country': self.country,
            'program_type': self.program_type,
            'program_name': self.program_name,
            'results_count': self.results_count,
            'search_date': self.search_date.isoformat() if self.search_date else None
        }
    
class SearchPayment(db.Model):
    __tablename__ = 'search_payments'
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.String(100), db.ForeignKey('users.user_id'), nullable=False)
    search_id = db.Column(db.Integer, db.ForeignKey('search_data.id'), nullable=False)
    payment_id = db.Column(db.String(100))
    order_id = db.Column(db.String(100))
    amount = db.Column(db.Integer)  # in paise (e.g., 100 = ₹1)
    paid_at = db.Column(db.DateTime, default=datetime.utcnow)
    
    # Relationships
    user = db.relationship('User', backref='search_payments')
    search = db.relationship('SearchData', backref='payment')

    
class SOPQuestionnaire(db.Model):
    __tablename__ = 'sop_questionnaire'
    
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(200), nullable=False)
    questions = db.Column(db.Text, nullable=False) 
    note = db.Column(db.Text)
    created_by = db.Column(db.String(100), db.ForeignKey('users.user_id'))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def __repr__(self):
        return f'<SOPQuestionnaire {self.title}>'


class SOPUserResponse(db.Model):
    __tablename__ = 'sop_user_responses'
    
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.String(100), db.ForeignKey('users.user_id'), nullable=False)
    questionnaire_id = db.Column(db.Integer, db.ForeignKey('sop_questionnaire.id'), nullable=False)
    responses = db.Column(db.Text, nullable=False)  # JSON dict: {question: answer}
    is_locked = db.Column(db.Boolean, default=False)

    def __repr__(self):
        return f'<SOPUserResponse User:{self.user_id} Questionnaire:{self.questionnaire_id}>'

class SOPPayment(db.Model):
    __tablename__ = 'sop_payments'
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.String(100), db.ForeignKey('users.user_id'), nullable=False)
    questionnaire_id = db.Column(db.Integer, db.ForeignKey('sop_questionnaire.id'), nullable=False)
    payment_id = db.Column(db.String(100))
    order_id = db.Column(db.String(100))
    amount = db.Column(db.Integer)
    paid_at = db.Column(db.DateTime)
    questionnaire = db.relationship('SOPQuestionnaire', backref='payments')

class LORPayment(db.Model):
    __tablename__ = 'lor_payments'
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.String(100), db.ForeignKey('users.user_id'), nullable=False)
    questionnaire_id = db.Column(db.Integer, db.ForeignKey('lor_questionnaire.id'), nullable=False)
    payment_id = db.Column(db.String(100))
    order_id = db.Column(db.String(100))
    amount = db.Column(db.Integer)
    paid_at = db.Column(db.DateTime)
    questionnaire = db.relationship('LORQuestionnaire', backref='payments')


class LORTemplate(db.Model):
    __tablename__ = 'lor_templates'
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(255))
    description = db.Column(db.Text)
    content = db.Column(db.Text)

class LORQuestionnaire(db.Model):
    __tablename__ = 'lor_questionnaire'
    
    id = db.Column(db.Integer, primary_key=True)
    title = db.Column(db.String(200), nullable=False)
    questions = db.Column(db.Text, nullable=False)
    note = db.Column(db.Text)
    created_by = db.Column(db.String(100), db.ForeignKey('users.user_id'))
    created_at = db.Column(db.DateTime, default=datetime.utcnow)

    def __repr__(self):
        return f'<LORQuestionnaire {self.title}>'


class LORUserResponse(db.Model):
    __tablename__ = 'lor_user_responses'
    
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.String(100), db.ForeignKey('users.user_id'), nullable=False)
    questionnaire_id = db.Column(db.Integer, db.ForeignKey('lor_questionnaire.id'), nullable=False)
    responses = db.Column(db.Text, nullable=False)  # JSON dict: {question: answer}
    is_locked = db.Column(db.Boolean, default=False)

    def __repr__(self):
        return f'<LORUserResponse User:{self.user_id} Questionnaire:{self.questionnaire_id}>'


class ResumeTemplate(db.Model):
    __tablename__ = 'resume_template'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(255), nullable=False)
    description = db.Column(db.Text, nullable=True)
    template_json = db.Column(db.JSON, nullable=False)  # Store template structure as JSON
    created_at = db.Column(db.DateTime, default=datetime.utcnow)
    updated_at = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

class UserResume(db.Model):
    __tablename__ = 'user_resume'
    id = db.Column(db.Integer, primary_key=True)
    user_id = db.Column(db.String(100), db.ForeignKey('users.user_id'))  # Changed to String
    template_id = db.Column(db.Integer, db.ForeignKey('resume_template.id'), nullable=False)
    data = db.Column(db.JSON, nullable=True)
    status = db.Column(db.String(50), default='in_progress')
    last_saved = db.Column(db.DateTime, default=datetime.utcnow, onupdate=datetime.utcnow)

    # Add relationship to User
    user = db.relationship('User', backref='resumes')
    template = db.relationship('ResumeTemplate', backref='user_resumes')

