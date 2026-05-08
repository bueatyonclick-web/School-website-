from flask import Flask, render_template, request, redirect, url_for, session, flash, Response, send_file
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy import func, and_, or_, Table, Column, Integer, String, ForeignKey, MetaData, inspect, text
import os
import random
from sqlalchemy.exc import IntegrityError
import requests
import csv
import io
from sqlalchemy.orm import relationship
from flask_migrate import Migrate
from datetime import datetime
import re
import pandas as pd
import traceback
import calendar
from datetime import date
import click

# Import utility functions
from utils import (
    SecurityUtils, FileUtils, ValidationUtils, CSVUtils, ExcelUtils, 
    DatabaseUtils, flash_errors, log_activity, flash_page_message, get_page_messages, clear_page_messages,
    normalize_class_name, is_class_12,
    get_current_academic_year,
    normalize_month_name,
    get_all_academic_years_from_marks_tables
)

# Excel support imports
try:
    import pandas as pd
    EXCEL_SUPPORT = True
except ImportError:
    EXCEL_SUPPORT = False
    print("Warning: pandas not installed. Excel file support will be disabled.")

try:
    import openpyxl
    OPENPYXL_SUPPORT = True
except ImportError:
    OPENPYXL_SUPPORT = False
    print("Warning: openpyxl not installed. Excel file support will be limited.")

# Add this near the top of the file, after imports:
STREAM_CHOICES = ['Mathematics', 'Biology', 'Agriculture', 'Arts', 'Commerce']
STREAM_TO_CLASSES = {
    'Mathematics': ['11A', '11C'],
    'Biology': ['11B', '11D'],
    'Agriculture': ['11E'],
    'Commerce': ['11F'],
    'Arts': ['11G']
}

app = Flask(__name__)

# Load configuration
try:
    from config import config
    import os
    env = os.environ.get('FLASK_ENV', 'development')
    app.config.from_object(config[env])
except ImportError:
    # Fallback configuration if config.py is not available
    app.secret_key = 'supersecretkey'  # Change in production
    app.config['SQLALCHEMY_DATABASE_URI'] = os.environ.get("DATABASE_URL")
    app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
    app.config['ALLOWED_EXTENSIONS'] = {'csv', 'xlsx', 'xls'}
    app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024  # 16MB
    app.config['UPLOAD_FOLDER'] = 'uploads'

db = SQLAlchemy(app)

# After db = SQLAlchemy(app)
migrate = Migrate(app, db)

# Create uploads directory if it doesn't exist
uploads_dir = app.config.get('UPLOAD_FOLDER', 'uploads')
if not os.path.exists(uploads_dir):
    os.makedirs(uploads_dir)
    print(f"Created uploads directory: {uploads_dir}")

# Context processor for page-specific messages
@app.context_processor
def inject_page_message_functions():
    """Make page message functions available in templates"""
    return {
        'get_page_messages': get_page_messages,
        'clear_page_messages': clear_page_messages
    }

@app.context_processor
def inject_get_subject_model():
    return dict(get_subject_model=get_subject_model)

@app.context_processor
def inject_get_subjects_for_class():
    return dict(get_subjects_for_class=get_subjects_for_class)

# ----------------------
# Database Models
# ----------------------
class Stream(db.Model):
    __tablename__ = 'stream'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(50), unique=True, nullable=False)

class Subject(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(50), unique=True, nullable=False)
    created_at = db.Column(db.DateTime, default=db.func.now())

class Teacher(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    email = db.Column(db.String(100), nullable=False)  # Removed unique=True
    password = db.Column(db.String(100), nullable=False)
    subject = db.Column(db.String(200), nullable=False)  # Comma-separated list of subjects
    classes = db.Column(db.String(200), nullable=True)  # Comma-separated list of classes

class ClassCoordinator(db.Model):
    __tablename__ = 'class_coordinators'
    id = db.Column(db.Integer, primary_key=True)
    teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=False)
    class_name = db.Column(db.String(20), unique=True, nullable=False)
    teacher = relationship('Teacher', backref='coordinator_for')

class ClassSubject(db.Model):
    __tablename__ = 'class_subjects'
    id = db.Column(db.Integer, primary_key=True)
    teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'), nullable=False)
    class_name = db.Column(db.String(20), nullable=False)
    subject = db.Column(db.String(100), nullable=False)
    teacher = relationship('Teacher', backref='class_subjects')

class Student(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.String(20), unique=True, nullable=False)  # Unique student ID like SCH2025001
    name = db.Column(db.String(100), nullable=False)
    roll_no = db.Column(db.String(20), unique=True, nullable=False)
    student_class = db.Column(db.String(20), nullable=False)
    current_class = db.Column(db.String(20), nullable=True)  # New: for promotion
    password = db.Column(db.String(100), nullable=False)
    dob = db.Column(db.Date, nullable=True)  # Date of Birth for forgot password feature
    status = db.Column(db.String(20), default='active')  # 'active' or 'passed_out'
    stream = db.Column(db.String(50), nullable=True)  # Stream for 11/12 (Mathematics, Biology, Commerce, Arts,Agriculture)
    fee_status = relationship('FeeStatus', backref='student', lazy='dynamic')
    yearly_fees = relationship('YearlyFees', backref='student', lazy='dynamic')
    attendance_records = relationship('StudentAttendance', backref='student', lazy='dynamic')

class ExamType(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(50), unique=True, nullable=False)

class TotalFee(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_class = db.Column(db.String(20), unique=True, nullable=False)
    total_fee = db.Column(db.Integer, nullable=False)

class FeeStatus(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey('student.id'))
    academic_year = db.Column(db.String(9), nullable=False, default='2024-2025')  # Format: 2024-2025
    total_fee = db.Column(db.Integer, nullable=False)
    paid_fee = db.Column(db.Integer, nullable=False)
    due_fee = db.Column(db.Integer, nullable=False)
    payment_status = db.Column(db.String(20), nullable=False)  # Paid/Unpaid/Partial

class YearlyFees(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey('student.id'), nullable=False)
    academic_year = db.Column(db.String(9), nullable=False)  # Format: 2024-2025
    total_fee = db.Column(db.Integer, nullable=False)
    paid_fee = db.Column(db.Integer, default=0)
    due_fee = db.Column(db.Integer, default=0)
    payment_status = db.Column(db.String(20), default='Unpaid')  # Paid/Unpaid/Partial
    created_at = db.Column(db.DateTime, default=db.func.now())
    updated_at = db.Column(db.DateTime, default=db.func.now(), onupdate=db.func.now())
    __table_args__ = (db.UniqueConstraint('student_id', 'academic_year', name='uq_yearly_fees'),)

# Subject marks tables (example: English, Math, Science)
class EnglishMarks(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey('student.id'))
    student_class = db.Column(db.String(20), nullable=False)
    exam_type = db.Column(db.String(50), nullable=False)
    marks = db.Column(db.Integer, nullable=False)
    month = db.Column(db.String(15), nullable=True)  # Format: January, February, ...
    academic_year = db.Column(db.String(9), nullable=True)  # Format: 2024-2025

class MathMarks(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey('student.id'))
    student_class = db.Column(db.String(20), nullable=False)
    exam_type = db.Column(db.String(50), nullable=False)
    marks = db.Column(db.Integer, nullable=False)
    month = db.Column(db.String(15), nullable=True)  # Format: January, February, ...
    academic_year = db.Column(db.String(9), nullable=True)  # Format: 2024-2025

class ScienceMarks(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey('student.id'))
    student_class = db.Column(db.String(20), nullable=False)
    exam_type = db.Column(db.String(50), nullable=False)
    marks = db.Column(db.Integer, nullable=False)
    month = db.Column(db.String(15), nullable=True)  # Format: January, February, ...
    academic_year = db.Column(db.String(9), nullable=True)  # Format: 2024-2025

class AiTip(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey('student.id'), nullable=False)
    student_class = db.Column(db.String(20), nullable=False)
    exam_type = db.Column(db.String(50), nullable=False)
    ai_tip = db.Column(db.Text, nullable=False)
    __table_args__ = (db.UniqueConstraint('student_id', 'student_class', 'exam_type', name='uq_ai_tip'),)

class Promotion(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey('student.id'))
    from_class = db.Column(db.String(20), nullable=False)
    to_class = db.Column(db.String(20), nullable=False)
    date = db.Column(db.DateTime, default=db.func.now())
    year = db.Column(db.Integer, nullable=True)  # Academic year (e.g., 2024)

class ExportHistory(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    filename = db.Column(db.String(255), nullable=False)
    file_type = db.Column(db.String(10), nullable=False)  # 'csv' or 'excel'
    export_type = db.Column(db.String(50), nullable=False)  # 'template', 'students', 'teachers', etc.
    user_type = db.Column(db.String(20), nullable=False)  # 'admin', 'teacher', 'student'
    user_id = db.Column(db.Integer, nullable=True)  # ID of the user who exported
    file_size = db.Column(db.Integer, nullable=True)  # File size in bytes
    export_date = db.Column(db.DateTime, default=db.func.now())
    status = db.Column(db.String(20), default='success')  # 'success', 'failed'
    error_message = db.Column(db.Text, nullable=True)  # Error message if failed

# ----------------------
# SQLite-friendly bootstrap
# ----------------------
@app.before_request
def _ensure_sqlite_initialized():
    """
    Ensure tables exist for SQLite/local dev runs.
    Safe to call repeatedly; it becomes a no-op after first request.
    """
    if getattr(app, "_db_bootstrapped", False):
        return
    try:
        db.create_all()
        # Seed streams if empty (used by add-student form)
        if Stream.query.count() == 0:
            for name in STREAM_CHOICES:
                db.session.add(Stream(name=name))
            db.session.commit()
    except Exception:
        db.session.rollback()
    finally:
        app._db_bootstrapped = True

class StudentAttendance(db.Model):
    __tablename__ = 'student_attendance'
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey('student.id'), nullable=False)
    student_class = db.Column(db.String(20), nullable=False)
    date = db.Column(db.Date, nullable=False)
    subject = db.Column(db.String(100), nullable=True)
    status = db.Column(db.String(10), nullable=False)  # Present, Absent, Leave

# Add more subject tables as needed

# ----------------------
# Helper Functions
# ----------------------
# Registry for dynamically created models
_dynamic_models = {}

def normalize_subject_name(subject_name):
    # Lowercase, replace spaces with underscores, remove special chars if needed
    return re.sub(r'[^a-z0-9_]', '', subject_name.strip().lower().replace(' ', '_'))

def create_subject_model(subject_name, table_name=None):
    import traceback
    try:
        norm_name = normalize_subject_name(subject_name)
        table_name = table_name or f"{norm_name}_marks"
        class_name = f'{norm_name.capitalize()}Marks'
        print(f"DEBUG: Creating model for subject '{subject_name}' -> normalized: '{norm_name}' -> table: '{table_name}' -> class: '{class_name}'")
        # Check if model already exists in globals
        if class_name in globals():
            print(f"DEBUG: Found existing model in globals: {class_name}")
            return globals()[class_name]
        # Check if model exists in dynamic models
        if norm_name in _dynamic_models:
            print(f"DEBUG: Found existing model in dynamic_models: {norm_name}")
            return _dynamic_models[norm_name]
        # Check if table exists in database
        inspector = inspect(db.engine)
        table_exists = inspector.has_table(table_name)
        print(f"DEBUG: Table '{table_name}' exists in database: {table_exists}")
        # Check if table already exists in metadata
        if table_name in db.metadata.tables:
            print(f"DEBUG: Table '{table_name}' found in metadata")
            for model in list(globals().values()) + list(_dynamic_models.values()):
                if hasattr(model, '__tablename__') and model.__tablename__ == table_name:
                    print(f"DEBUG: Found existing model for table '{table_name}': {model}")
                    return model
        # If table exists in database but not in metadata, create model to connect to it
        if table_exists:
            print(f"DEBUG: Table '{table_name}' exists in database, creating model to connect to it")
            try:
                model = type(class_name, (db.Model,), {
                    '__tablename__': table_name,
                    '__table_args__': {'extend_existing': True},
                    'id': db.Column(db.Integer, primary_key=True),
                    'student_id': db.Column(db.Integer, db.ForeignKey('student.id')),
                    'student_class': db.Column(db.String(20), nullable=False),
                    'exam_type': db.Column(db.String(50), nullable=False),
                    'marks': db.Column(db.Integer, nullable=False),
                    'month': db.Column(db.String(15), nullable=True),
                    'academic_year': db.Column(db.String(9), nullable=True)  # Format: 2024-2025
                })
                globals()[class_name] = model
                _dynamic_models[norm_name] = model
                print(f"DEBUG: Successfully created model '{class_name}' for existing table '{table_name}'")
                return model
            except Exception as e:
                print(f"ERROR: Failed to create model for existing table '{table_name}': {e}")
                print(f"TRACEBACK: {traceback.format_exc()}")
                return None
        # Table doesn't exist, so create the model and the table
        print(f"DEBUG: Table '{table_name}' does not exist in database, creating new model and table")
        model = type(class_name, (db.Model,), {
            '__tablename__': table_name,
            '__table_args__': {'extend_existing': True},
            'id': db.Column(db.Integer, primary_key=True),
            'student_id': db.Column(db.Integer, db.ForeignKey('student.id')),
            'student_class': db.Column(db.String(20), nullable=False),
            'exam_type': db.Column(db.String(50), nullable=False),
            'marks': db.Column(db.Integer, nullable=False),
            'month': db.Column(db.String(15), nullable=True),
            'academic_year': db.Column(db.String(9), nullable=True)  # Format: 2024-2025
        })
        globals()[class_name] = model
        _dynamic_models[norm_name] = model
        try:
            model.__table__.create(db.engine, checkfirst=True)
            print(f"DEBUG: Successfully created table '{table_name}' for subject '{subject_name}'")
            return model
        except Exception as e:
            print(f"ERROR: Failed to create table '{table_name}': {e}")
            print(f"TRACEBACK: {traceback.format_exc()}")
            return None
    except Exception as e:
        print(f"ERROR: Unexpected error in create_subject_model for '{subject_name}': {e}")
        print(f"TRACEBACK: {traceback.format_exc()}")
        return None

def get_all_subjects():
    """Get all subjects from the subjects table with their corresponding models"""
    subjects = Subject.query.all()
    result = []
    
    for subject in subjects:
        # Get the corresponding model for this subject
        model = get_subject_model(subject.name)
        if model:
            result.append({
                'id': subject.id,
                'name': subject.name,
                'model': model,
                'table_name': f"{subject.name.lower()}_marks"
            })
    
    return result

def get_subject_model(subject_name):
    """
    Get a subject model, creating it if necessary.
    This function will attempt to connect to existing tables in the database.
    """
    try:
        norm_name = normalize_subject_name(subject_name)
        class_name = f'{norm_name.capitalize()}Marks'
        
        print(f"DEBUG: Getting model for subject '{subject_name}' -> normalized: '{norm_name}' -> class: '{class_name}'")
        
        # Check if model exists in globals
        if class_name in globals():
            print(f"DEBUG: Found model in globals: {class_name}")
            return globals()[class_name]
        
        # Check if model exists in dynamic models
        if norm_name in _dynamic_models:
            print(f"DEBUG: Found model in dynamic_models: {norm_name}")
            return _dynamic_models[norm_name]
        
        # Model doesn't exist, try to create it (this will connect to existing table if it exists)
        print(f"DEBUG: Model not found, attempting to create it")
        model = create_subject_model(subject_name)
        if model:
            print(f"DEBUG: Successfully created/connected to model for '{subject_name}'")
            return model
        else:
            print(f"ERROR: Failed to create/connect to model for '{subject_name}'")
            return None
            
    except Exception as e:
        print(f"ERROR: Unexpected error in get_subject_model for '{subject_name}': {e}")
        import traceback
        print(f"TRACEBACK: {traceback.format_exc()}")
        return None

def calculate_total_and_rank(student, exam_type):
    """
    Calculate total marks, rank, and other statistics for a student.
    Now uses the new percentage calculation system for better accuracy.
    """
    try:
        # Use the new percentage calculation system
        percentage_data = calculate_student_percentage(student, exam_type)
        if percentage_data['error']:
            print(f"Warning: Error in percentage calculation: {percentage_data['error']}")
            # Fall back to old method if there's an error
            subjects = get_all_subjects()
            total = 0
            marks_dict = {}
            for subj in subjects:
                mark = subj['model'].query.filter_by(student_id=student.id, exam_type=exam_type, student_class=student.student_class).first()
                marks_dict[subj['name']] = mark.marks if mark else 0
                total += mark.marks if mark else 0
        else:
            total = percentage_data['total_marks']
            marks_dict = percentage_data['marks_dict']
        # Get rank using competition ranking
        all_students = Student.query.filter_by(student_class=student.student_class, status='active').all()
        student_totals = []
        for s in all_students:
            s_percentage_data = calculate_student_percentage(s, exam_type)
            s_total = s_percentage_data['total_marks'] if not s_percentage_data['error'] else 0
            s_max = s_percentage_data['max_marks'] if not s_percentage_data['error'] else 0
            student_totals.append((s, s_total, s_max, s_percentage_data['percentage']))
        # Sort by total marks (descending)
        student_totals.sort(key=lambda x: x[1], reverse=True)
        # Competition ranking
        rank = None
        topper_names = []
        topper_percent = None
        prev_total = None
        current_rank = 0
        top_total = student_totals[0][1] if student_totals else None
        for idx, (s, s_total, s_max, s_percent) in enumerate(student_totals, 1):
            if prev_total is None or s_total != prev_total:
                current_rank = idx
            if s.id == student.id:
                rank = current_rank
            if s_total == top_total:
                topper_names.append(s.name)
                if topper_percent is None and s_max > 0:
                    topper_percent = (s_total / s_max * 100)
            prev_total = s_total
        topper_display = ', '.join(topper_names)
        if topper_percent is None:
            topper_percent = 0
        return total, rank, topper_display, round(topper_percent, 2), marks_dict
    except Exception as e:
        print(f"Error in calculate_total_and_rank: {e}")
        import traceback
        print(f"TRACEBACK: {traceback.format_exc()}")
        return 0, None, None, 0, {}

def get_gemini_study_tip(marks_dict):
    try:
        # Simple study tip generation based on marks
        total_marks = sum(marks_dict.values())
        num_subjects = len(marks_dict)
        avg_marks = total_marks / num_subjects if num_subjects > 0 else 0
        
        if avg_marks >= 90:
            return "Excellent performance! Keep up the great work and challenge yourself with advanced topics."
        elif avg_marks >= 80:
            return "Good work! Focus on your weaker subjects and practice more to reach excellence."
        elif avg_marks >= 70:
            return "You're doing well! Identify areas for improvement and dedicate more time to practice."
        elif avg_marks >= 60:
            return "Keep practicing! Review your mistakes and focus on understanding concepts better."
        else:
            return "Don't give up! Seek help from teachers, practice regularly, and believe in yourself."
    except Exception as e:
        return f"(AI tip error: {str(e)})"

def get_ai_tip(student_id, class_name, exam_type, marks_dict=None):
    # Check if tip already exists
    existing_tip = AiTip.query.filter_by(student_id=student_id, student_class=class_name, exam_type=exam_type).first()
    if existing_tip:
        return existing_tip.ai_tip
    
    # Generate new tip if marks_dict is provided
    if marks_dict:
        tip = get_gemini_study_tip(marks_dict)
    save_ai_tip(student_id, class_name, exam_type, tip)
    return tip
    
    return "(No marks data)"

def save_ai_tip(student_id, class_name, exam_type, tip):
    # Only save if not already present
    existing = AiTip.query.filter_by(student_id=student_id, student_class=class_name, exam_type=exam_type).first()
    if not existing:
        db.session.add(AiTip(student_id=student_id, student_class=class_name, exam_type=exam_type, ai_tip=tip))
        db.session.commit()

def regenerate_ai_tip(student_id, class_name, exam_type, marks_dict):
    tip = get_gemini_study_tip(marks_dict)
    save_ai_tip(student_id, class_name, exam_type, tip)
    return tip

'''def get_monthly_comparison(student_id, student_class, current_month):
    """Get monthly comparison data for a student"""
    try:
        # Parse current month (format: YYYY-MM)
        year, month = current_month.split('-')
        year, month = int(year), int(month)

        # Calculate previous month
        if month == 1:
            prev_month = f"{year-1}-12"
        else:
            prev_month = f"{year}-{month-1:02d}"

        # Get the student object to determine stream/class
        student = Student.query.get(student_id)
        if not student:
            return None

        # Use stream/class logic to get relevant subjects
        class_str = str(student.student_class).upper()
        if (class_str.startswith('11') or class_str.startswith('12')) and getattr(student, 'stream', None):
            relevant_subjects = get_subjects_by_stream(student.stream)
        else:
            relevant_subjects = get_subjects_for_class(student.student_class)

        # Get all subject models
        all_subjects = get_all_subjects()
        subject_model_map = {subj['name']: subj['model'] for subj in all_subjects if subj['model']}

        # Get current month marks
        current_marks = {}
        current_total = 0
        for subj_name in relevant_subjects:
            model = subject_model_map.get(subj_name)
            mark = None
            if model:
                mark = model.query.filter_by(
                    student_id=student_id, 
                    exam_type='Monthly', 
                    student_class=student_class,
                    month=current_month
                ).first()
            current_marks[subj_name] = mark.marks if mark else 0
            current_total += mark.marks if mark else 0

        # Get previous month marks
        prev_marks = {}
        prev_total = 0
        for subj_name in relevant_subjects:
            model = subject_model_map.get(subj_name)
            mark = None
            if model:
                mark = model.query.filter_by(
                    student_id=student_id, 
                    exam_type='Monthly', 
                    student_class=student_class,
                    month=prev_month
                ).first()
            prev_marks[subj_name] = mark.marks if mark else 0
            prev_total += mark.marks if mark else 0

        # Calculate improvement
        improvement = current_total - prev_total
        improvement_percentage = ((current_total - prev_total) / prev_total * 100) if prev_total > 0 else 0

        # Calculate percentage for the current month
        subject_count = len(relevant_subjects)
        max_marks = subject_count * 10
        percent = (current_total / max_marks * 100) if max_marks > 0 else 0

        return {
            'current_marks': current_marks,
            'prev_marks': prev_marks,
            'current_total': current_total,
            'prev_total': prev_total,
            'improvement': improvement,
            'improvement_percentage': improvement_percentage,
            'has_improved': improvement > 0,
            'current_month': current_month,
            'prev_month': prev_month,
            'percent': percent,
            'max_marks': max_marks
        }
    except Exception as e:
        print(f"Error in monthly comparison: {e}")
        return None'''

def get_hindi_ai_tip(marks_dict, comparison_data=None, exam_type=None):
    """Generate Hindi AI study tip based on marks and comparison"""
    try:
        total_marks = sum(marks_dict.values())
        num_subjects = len(marks_dict)
        avg_marks = total_marks / num_subjects if num_subjects > 0 else 0
        
        # Base tip based on average marks
        if avg_marks >= 90:
            base_tip = "आपका प्रदर्शन बहुत अच्छा है! अपनी सफलता को बनाए रखने के लिए नई चुनौतियों को स्वीकार करें।"
        elif avg_marks >= 80:
            base_tip = "अच्छा काम कर रहे हैं! कमजोर विषयों पर ध्यान दें और अधिक अभ्यास करें।"
        elif avg_marks >= 70:
            base_tip = "आप सही दिशा में जा रहे हैं! सुधार के क्षेत्रों की पहचान करें और अधिक समय दें।"
        elif avg_marks >= 60:
            base_tip = "अभ्यास जारी रखें! अपनी गलतियों की समीक्षा करें और अवधारणाओं को बेहतर समझें।"
        else:
            base_tip = "हार मत मानो! शिक्षकों से मदद लें, नियमित अभ्यास करें और खुद पर विश्वास रखें।"
        
        # Add exam type specific advice
        if exam_type:
            if exam_type == 'Final':
                if avg_marks >= 80:
                    exam_tip = " फाइनल परीक्षा में बहुत अच्छा प्रदर्शन! अगली कक्षा के लिए तैयार रहें।"
                elif avg_marks >= 60:
                    exam_tip = " फाइनल परीक्षा में सुधार की आवश्यकता है। अगली बार और बेहतर करेंगे।"
                else:
                    exam_tip = " फाइनल परीक्षा में कमजोर प्रदर्शन। अधिक मेहनत करने की आवश्यकता है।"
                base_tip += exam_tip
            elif exam_type == 'Midterm':
                if avg_marks >= 80:
                    exam_tip = " मिडटर्म में अच्छा प्रदर्शन! फाइनल के लिए इसी तरह तैयारी करें।"
                elif avg_marks >= 60:
                    exam_tip = " मिडटर्म में सामान्य प्रदर्शन। फाइनल के लिए और अधिक तैयारी करें।"
                else:
                    exam_tip = " मिडटर्म में कमजोर प्रदर्शन। फाइनल के लिए गंभीरता से तैयारी करें।"
                base_tip += exam_tip
            elif exam_type == 'Weekly':
                if avg_marks >= 80:
                    exam_tip = " साप्ताहिक परीक्षा में बहुत अच्छा! नियमित अभ्यास जारी रखें।"
                elif avg_marks >= 60:
                    exam_tip = " साप्ताहिक परीक्षा में सुधार की आवश्यकता। अधिक अभ्यास करें।"
                else:
                    exam_tip = " साप्ताहिक परीक्षा में कमजोर। नियमित अध्ययन की आवश्यकता है।"
                base_tip += exam_tip
            elif exam_type == 'Monthly':
                if avg_marks >= 80:
                    exam_tip = " मासिक परीक्षा में बहुत अच्छा प्रदर्शन! निरंतर सुधार जारी रखें।"
                elif avg_marks >= 60:
                    exam_tip = " मासिक परीक्षा में सामान्य प्रदर्शन। अगले महीने बेहतर करेंगे।"
                else:
                    exam_tip = " मासिक परीक्षा में कमजोर प्रदर्शन। अधिक मेहनत करने की आवश्यकता है।"
                base_tip += exam_tip
        
        # Add comparison-based tip if available
        if comparison_data:
            if comparison_data['has_improved']:
                improvement_tip = f" पिछले महीने की तुलना में {comparison_data['improvement']} अंकों की बढ़ोतरी हुई है।"
                base_tip += improvement_tip
            else:
                decline_tip = f" पिछले महीने की तुलना में {abs(comparison_data['improvement'])} अंकों की कमी हुई है।"
                base_tip += decline_tip
        
        return base_tip
    except Exception as e:
        return f"अध्ययन सुझाव उपलब्ध नहीं है: {str(e)}"

def log_export(filename, file_type, export_type, user_type, user_id=None, file_size=None, status='success', error_message=None):
    """Log export activities to database"""
    try:
        export = ExportHistory(
            filename=filename,
            file_type=file_type,
            export_type=export_type,
            user_type=user_type,
            user_id=user_id,
            file_size=file_size,
            status=status,
            error_message=error_message
        )
        db.session.add(export)
        db.session.commit()
    except Exception as e:
        print(f"Error logging export: {e}")

def generate_student_id():
    """Generate unique student ID in format SCHYYYYXXX"""
    current_year = datetime.now().year
    
    # Find the highest existing student ID for current year
    pattern = f"SCH{current_year}%"
    existing_ids = Student.query.filter(Student.student_id.like(pattern)).all()
    
    if existing_ids:
        # Extract numbers from existing IDs and find the highest
        numbers = []
        for student in existing_ids:
            try:
                num = int(student.student_id[7:])  # Extract XXX part
                numbers.append(num)
            except (ValueError, IndexError):
                continue
        
        next_number = max(numbers) + 1 if numbers else 1
    else:
        next_number = 1
    
    # Format: SCH2025001, SCH2025002, etc.
    return f"SCH{current_year}{next_number:03d}"

def get_current_academic_year():
    """Get current academic year in format 2024-2025"""
    current_year = datetime.now().year
    current_month = datetime.now().month
    
    # Academic year typically starts in June/July
    if current_month >= 6:  # June onwards
        return f"{current_year}-{current_year + 1}"
    else:
        return f"{current_year - 1}-{current_year}"

def get_or_create_yearly_fee(student_id, academic_year=None):
    """Get or create yearly fee record for a student"""
    if academic_year is None:
        academic_year = get_current_academic_year()
    
    # Check if yearly fee record exists
    yearly_fee = YearlyFees.query.filter_by(
        student_id=student_id, 
        academic_year=academic_year
    ).first()
    
    if yearly_fee:
        return yearly_fee
    
    # Get student and class fee
    student = Student.query.get(student_id)
    if not student:
        return None
    
    class_fee = TotalFee.query.filter_by(student_class=student.student_class).first()
    total_fee = class_fee.total_fee if class_fee else 0
    
    # Create new yearly fee record
    yearly_fee = YearlyFees(
        student_id=student_id,
        academic_year=academic_year,
        total_fee=total_fee,
        paid_fee=0,
        due_fee=total_fee,
        payment_status='Unpaid'
    )
    
    db.session.add(yearly_fee)
    db.session.commit()
    return yearly_fee

def get_student_fee_summary(student_id):
    """Get comprehensive fee summary for a student"""
    student = Student.query.get(student_id)
    if not student:
        return None
    
    current_year = get_current_academic_year()
    previous_year = f"{int(current_year.split('-')[0]) - 1}-{int(current_year.split('-')[1]) - 1}"
    
    # Get current year fees
    current_fees = YearlyFees.query.filter_by(
        student_id=student_id, 
        academic_year=current_year
    ).first()
    
    # Get previous year fees
    previous_fees = YearlyFees.query.filter_by(
        student_id=student_id, 
        academic_year=previous_year
    ).first()
    
    # Calculate totals
    current_total = current_fees.total_fee if current_fees else 0
    current_paid = current_fees.paid_fee if current_fees else 0
    current_due = current_fees.due_fee if current_fees else 0
    
    previous_due = previous_fees.due_fee if previous_fees else 0
    
    total_due = current_due + previous_due
    
    return {
        'student': student,
        'current_year': current_year,
        'previous_year': previous_year,
        'current_fees': current_fees,
        'previous_fees': previous_fees,
        'current_total': current_total,
        'current_paid': current_paid,
        'current_due': current_due,
        'previous_due': previous_due,
        'total_due': total_due,
        'has_previous_dues': previous_due > 0
    }

@app.route('/')
def home():
    return render_template('index.html')

@app.route('/admin-login', methods=['GET', 'POST'])
def admin_login():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        # For demo, hardcode admin credentials
        if username == 'admin' and password == 'admin123':
            session['user'] = 'admin'
            return redirect(url_for('admin_dashboard'))
        else:
            flash('Invalid admin credentials')
    return render_template('admin_login.html')

@app.route('/teacher-login', methods=['GET', 'POST'])
def teacher_login():
    if request.method == 'POST':
        email = request.form['email']
        password = request.form['password']
        teacher = Teacher.query.filter_by(email=email, password=password).first()
        if teacher:
            session['user'] = 'teacher'
            session['teacher_id'] = teacher.id
            session['teacher_email'] = teacher.email  # Store email for multi-teacher logic
            return redirect(url_for('teacher_dashboard'))
        else:
            flash('Invalid teacher credentials')
    return render_template('teacher_login.html')

@app.route('/student-login', methods=['GET', 'POST'])
def student_login():
    if request.method == 'POST':
        student_id = request.form['student_id']
        password = request.form['password']
        
        try:
            student = Student.query.filter_by(student_id=student_id).first()
            if student and SecurityUtils.verify_password(password, student.password):
                session['user'] = 'student'
                session['student_id'] = student.id
                session['student_name'] = student.name
                return redirect(url_for('student_dashboard'))
            else:
                flash('Invalid student ID or password', 'error')
        except Exception as e:
            print(f"Error during student login: {e}")
            flash('Login service temporarily unavailable. Please try again.', 'error')
    
    return render_template('student_login.html')

@app.route('/student/forgot-password', methods=['GET', 'POST'])
def student_forgot_password():
    """Handle student forgot password via DOB verification"""
    if request.method == 'POST':
        roll_no = request.form.get('roll_no', '').strip()
        dob_str = request.form.get('dob', '').strip()
        new_password = request.form.get('new_password', '').strip()
        confirm_password = request.form.get('confirm_password', '').strip()
        
        # Validation
        errors = []
        
        if not roll_no:
            errors.append('Roll Number is required')
        
        if not dob_str:
            errors.append('Date of Birth is required')
        else:
            try:
                dob = datetime.strptime(dob_str, '%Y-%m-%d').date()
            except ValueError:
                errors.append('Invalid date format. Please use YYYY-MM-DD')
                dob = None
        
        if not new_password:
            errors.append('New Password is required')
        elif len(new_password) < 6:
            errors.append('Password must be at least 6 characters long')
        
        if new_password != confirm_password:
            errors.append('Passwords do not match')
        
        if errors:
            for error in errors:
                flash(error, 'error')
            return render_template('student_forgot_password.html')
        
        # Find student by roll number and DOB
        student = Student.query.filter_by(roll_no=roll_no).first()
        
        if not student:
            flash('Invalid Roll Number or Date of Birth', 'error')
            return render_template('student_forgot_password.html')
        
        if not student.dob or student.dob != dob:
            flash('Invalid Roll Number or Date of Birth', 'error')
            return render_template('student_forgot_password.html')
        
        # Update password
        try:
            hashed_password = SecurityUtils.hash_password(new_password)
            student.password = hashed_password
            db.session.commit()
            
            # Log the password reset
            log_activity(
                action="password_reset",
                user_type="student",
                details=f"Student {student.name} (ID: {student.student_id}) reset password via DOB"
            )
            
            flash('Password updated successfully. Please log in with your new password.', 'success')
            return redirect(url_for('student_login'))
            
        except Exception as e:
            db.session.rollback()
            flash('An error occurred while updating your password. Please try again.', 'error')
            return render_template('student_forgot_password.html')
    
    return render_template('student_forgot_password.html')

@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('home'))

@app.route('/admin-dashboard')
def admin_dashboard():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    teachers = Teacher.query.all()
    students = Student.query.all()
    exam_types = ExamType.query.all()
    total_fees = TotalFee.query.all()
    return render_template('admin_dashboard.html', teachers=teachers, students=students, exam_types=exam_types, total_fees=total_fees)
@app.route('/admin/teacher-attendance-log', methods=['GET'])


def admin_teacher_attendance_log():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    # Get date from query params, default to today
    selected_date_str = request.args.get('date')
    if selected_date_str:
        try:
            selected_date = datetime.strptime(selected_date_str, '%Y-%m-%d').date()
        except Exception:
            selected_date = date.today()
    else:
        selected_date = date.today()
    # Get all teachers
    teachers = Teacher.query.order_by(Teacher.name).all()
    # Get attendance records for selected date
    attendance_records = {a.teacher_id: a for a in TeacherAttendance.query.filter_by(date=selected_date).all()}
    teacher_attendance_list = []
    for teacher in teachers:
        record = attendance_records.get(teacher.id)
        if record:
            status = record.status
        else:
            status = 'Absent'
        teacher_attendance_list.append({
            'teacher': teacher,
            'status': status
        })
    return render_template('admin_teacher_attendance_log.html',
        selected_date=selected_date,
        teacher_attendance_list=teacher_attendance_list
    )



@app.route('/admin/add-teacher', methods=['GET', 'POST'])
def add_teacher():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    if request.method == 'POST':
        name = request.form['name']
        email = request.form['email']
        password = request.form['password']
        selected_subjects = request.form.getlist('subjects')  # Get multiple subjects
        classes = ','.join(request.form.getlist('classes'))
        
        if not selected_subjects:
            flash('Please select at least one subject!', 'error')
            return redirect(url_for('add_teacher'))
        
        # Verify all subjects exist in the subjects table
        for subject_name in selected_subjects:
            subject = Subject.query.filter_by(name=subject_name).first()
            if not subject:
                flash(f'Subject "{subject_name}" does not exist!', 'error')
                return redirect(url_for('add_teacher'))
        
        # Create marks tables for all subjects if they don't exist
        for subject_name in selected_subjects:
            subject_table_name = f"{subject_name.lower()}_marks"
            inspector = inspect(db.engine)
            if not inspector.has_table(subject_table_name):
                try:
                    metadata = db.metadata
                    new_table = Table(
                        subject_table_name,
                        metadata,
                        Column('id', Integer, primary_key=True),
                        Column('student_id', Integer, ForeignKey('student.id')),
                        Column('student_class', String(20), nullable=False),
                        Column('exam_type', String(50), nullable=False),
                        Column('marks', Integer, nullable=False),
                        Column('month', String(15), nullable=True),
                        Column('academic_year', String(9), nullable=True)  # Format: 2024-2025
                    )
                    metadata.create_all(db.engine, tables=[new_table])
                    # Clear the dynamic models cache to force refresh
                    _dynamic_models.clear()
                except Exception as e:
                    flash(f'Error creating subject table for {subject_name}: {str(e)}', 'error')
                    return redirect(url_for('add_teacher'))
        
        # Create teacher record with all subjects
        subjects_str = ','.join(selected_subjects)
        teacher = Teacher(
            name=name, 
            email=email, 
            password=password, 
            subject=subjects_str,  # Store as comma-separated string
            classes=classes
        )
        db.session.add(teacher)
        db.session.commit()
        
        flash(f'Teacher "{name}" added successfully for subjects: {subjects_str}!', 'success')
        return redirect(url_for('add_teacher'))
    
    # Get all subjects from the subjects table
    subjects = Subject.query.order_by(Subject.name).all()
    # Show only classes that exist in the Student table
    all_classes = [c[0] for c in db.session.query(Student.student_class).distinct().order_by(Student.student_class).all()]
    return render_template('add_teacher.html', subjects=subjects, all_classes=all_classes)

@app.route('/admin/add-student', methods=['GET', 'POST'])
def add_student():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    selected_class = None
    streams = []
    if request.method == 'POST':
        selected_class = request.form.get('student_class', '').strip().upper()
        # Fetch streams from DB
        streams = [(s.id, s.name) for s in Stream.query.order_by(Stream.id.asc()).all()]
        stream_choices = [s[1] for s in streams]
        name = request.form['full_name']
        roll_no = request.form['roll_number']
        password = request.form.get('password', 'student123')  # Default to 'student123' if not provided
        dob_str = request.form.get('dob', '').strip()
        stream = request.form.get('stream', '').strip() or None
        # Check for duplicate roll number
        if Student.query.filter_by(roll_no=roll_no).first():
            flash('A student with this roll number already exists!')
            return render_template('add_student.html', streams=streams, selected_class=selected_class)
        # Process DOB
        dob = None
        if dob_str:
            try:
                dob = datetime.strptime(dob_str, '%Y-%m-%d').date()
            except ValueError:
                flash('Invalid date format for Date of Birth. Please use YYYY-MM-DD format.')
                return render_template('add_student.html', streams=streams, selected_class=selected_class)
        # Validate stream for class 11/12
        class_str = str(selected_class).upper()
        if class_str.startswith('11') or class_str.startswith('12'):
            if not stream:
                flash('Stream is required for Class 11 and 12 students!')
                return render_template('add_student.html', streams=streams, selected_class=selected_class)
        else:
            stream = None  # Ignore stream for lower classes
        # Generate unique student ID
        student_id = generate_student_id()
        # Create student with generated student_id
        student = Student(
            student_id=student_id,
            name=name, 
            roll_no=roll_no, 
            student_class=selected_class, 
            password=password,
            current_class=selected_class,
            dob=dob,
            stream=stream
        )
        db.session.add(student)
        db.session.commit()
        # Create yearly fee record for current academic year
        yearly_fee = get_or_create_yearly_fee(student.id)
        # Set up legacy fee status (for backward compatibility)
        total_fee_obj = TotalFee.query.filter_by(student_class=selected_class).first()
        total_fee = total_fee_obj.total_fee if total_fee_obj else 0
        fee_status = FeeStatus(
            student_id=student.id, 
            total_fee=total_fee, 
            paid_fee=0, 
            due_fee=total_fee, 
            payment_status='Unpaid'
        )
        db.session.add(fee_status)
        db.session.commit()
        flash(f'Student added successfully! Student ID: {student_id}', 'success')
        return redirect(url_for('add_student'))
    else:
        selected_class = request.args.get('student_class', '').strip().upper()
        # Fetch streams from DB
        streams = [(s.id, s.name) for s in Stream.query.order_by(Stream.id.asc()).all()]
    return render_template('add_student.html', streams=streams, selected_class=selected_class)

@app.route('/admin/add-exam-type', methods=['GET', 'POST'])
def add_exam_type():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    if request.method == 'POST' and 'name' in request.form:
        name = request.form['name']
        exam_type = ExamType(name=name)
        db.session.add(exam_type)
        db.session.commit()
        flash('Exam type added')
        return redirect(url_for('admin_dashboard'))
    return render_template('add_exam_type.html')

@app.route('/admin/set-total-fee', methods=['GET', 'POST'])
def set_total_fee():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    if request.method == 'POST':
        student_class = request.form['student_class']
        total_fee = int(request.form['total_fee'])
        fee = TotalFee.query.filter_by(student_class=student_class).first()
        if fee:
            fee.total_fee = total_fee
        else:
            fee = TotalFee(student_class=student_class, total_fee=total_fee)
            db.session.add(fee)
        db.session.commit()

        # --- NEW LOGIC: Update all students in this class ---
        students = Student.query.filter_by(student_class=student_class).all()
        current_year = get_current_academic_year()
        for s in students:
            # Update FeeStatus
            fee_status = FeeStatus.query.filter_by(student_id=s.id).first()
            if fee_status:
                fee_status.total_fee = total_fee
                fee_status.due_fee = total_fee - fee_status.paid_fee
                if fee_status.due_fee <= 0:
                    fee_status.payment_status = 'Paid'
                    fee_status.due_fee = 0
                elif fee_status.paid_fee > 0:
                    fee_status.payment_status = 'Partial'
                else:
                    fee_status.payment_status = 'Unpaid'
            else:
                new_fee_status = FeeStatus(
                    student_id=s.id,
                    total_fee=total_fee,
                    paid_fee=0,
                    due_fee=total_fee,
                    payment_status='Unpaid'
                )
                db.session.add(new_fee_status)

            # Update YearlyFees for current academic year
            yearly_fee = YearlyFees.query.filter_by(student_id=s.id, academic_year=current_year).first()
            if yearly_fee:
                yearly_fee.total_fee = total_fee
                yearly_fee.due_fee = total_fee - yearly_fee.paid_fee
                if yearly_fee.due_fee <= 0:
                    yearly_fee.payment_status = 'Paid'
                    yearly_fee.due_fee = 0
                elif yearly_fee.paid_fee > 0:
                    yearly_fee.payment_status = 'Partial'
                else:
                    yearly_fee.payment_status = 'Unpaid'
            else:
                new_yearly_fee = YearlyFees(
                    student_id=s.id,
                    academic_year=current_year,
                    total_fee=total_fee,
                    paid_fee=0,
                    due_fee=total_fee,
                    payment_status='Unpaid'
                )
                db.session.add(new_yearly_fee)
        db.session.commit()
        # --- END NEW LOGIC ---

        flash('Total fee set and updated for all students in this class!')
        return redirect(url_for('admin_dashboard'))
    return render_template('set_total_fee.html')

@app.route('/admin/topper-data', methods=['GET', 'POST'])
def topper_data():
    classes = db.session.query(Student.student_class).distinct().all()
    classes = [c[0] for c in classes]
    exam_types = [et.name for et in ExamType.query.order_by(ExamType.name).all()]
    months = [
        'January', 'February', 'March', 'April', 'May', 'June',
        'July', 'August', 'September', 'October', 'November', 'December'
    ]
    academic_years = get_all_academic_years_from_marks_tables()
    selected_academic_year = request.args.get('academic_year') or (academic_years[0] if academic_years else get_current_academic_year())
    selected_class = request.args.get('class') or request.form.get('class')
    selected_exam_type = request.args.get('exam_type') or request.form.get('exam_type')
    selected_month = request.args.get('month') or request.form.get('month')
    normalized_month = normalize_month_name(selected_month) if selected_month else None
    toppers = []
    class_ranks = []
    all_subjects = get_all_subjects()
    max_marks_per_subject = 10 if selected_exam_type and selected_exam_type.lower() == 'monthly' else 100
    filtered_classes = [selected_class] if selected_class else classes
    for c in filtered_classes:
        students = Student.query.filter_by(student_class=c).all()
        student_totals = []
        for s in students:
            class_str = str(s.student_class).upper()
            if (class_str.startswith('11') or class_str.startswith('12')) and s.stream:
                relevant_subjects = get_subjects_by_stream(s.stream)
            else:
                relevant_subjects = get_subjects_for_class(s.student_class)
            subject_count = len(relevant_subjects)
            total = 0
            has_marks = False
            for subj in relevant_subjects:
                subj_model = next((sub['model'] for sub in all_subjects if sub['name'] == subj), None)
                if not subj_model:
                    continue
                q = subj_model.query.filter_by(student_id=str(s.id), student_class=s.student_class)
                if selected_exam_type:
                    q = q.filter_by(exam_type=selected_exam_type)
                if selected_exam_type and selected_exam_type.lower() == 'monthly' and normalized_month:
                    q = q.filter(func.lower(func.trim(subj_model.month)) == normalized_month.lower())
                if selected_academic_year and hasattr(subj_model, 'academic_year'):
                    q = q.filter_by(academic_year=selected_academic_year)
                m = q.first()
                if m:
                    has_marks = True
                    total += m.marks
            if subject_count == 0 or not has_marks:
                percent = None
            else:
                percent = (total / (subject_count * max_marks_per_subject) * 100)
            student_totals.append({'name': s.name, 'total': total, 'percent': None if percent is None else round(percent, 2)})
        # Topper summary (first in sorted list)
        if student_totals:
            student_totals.sort(key=lambda x: x['total'], reverse=True)
            toppers.append({'class': c, 'name': student_totals[0]['name'], 'total': student_totals[0]['total'], 'percent': student_totals[0]['percent']})
            # Class-wise ranks (dense ranking by percent)
            student_totals_percent = sorted(student_totals, key=lambda x: (x['percent'] if x['percent'] is not None else -1), reverse=True)
            ranked_students = []
            prev_percent = None
            rank = 0
            for idx, s in enumerate(student_totals_percent):
                if prev_percent is None or s['percent'] != prev_percent:
                    rank = idx + 1
                ranked_students.append({'rank': rank, 'name': s['name'], 'total': s['total'], 'percent': s['percent']})
                prev_percent = s['percent']
            class_ranks.append({'class': c, 'ranks': ranked_students})
        else:
            class_ranks.append({'class': c, 'ranks': [], 'no_data': True})
    current_academic_year = get_current_academic_year()
    return render_template('topper_data.html', toppers=toppers, classes=classes, exam_types=exam_types, months=months, selected_class=selected_class, selected_exam_type=selected_exam_type, selected_month=selected_month, max_marks_per_subject=max_marks_per_subject, class_ranks=class_ranks, current_academic_year=current_academic_year, academic_years=academic_years, selected_academic_year=selected_academic_year)

@app.route('/admin/class-ranks')
def class_ranks():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    classes = db.session.query(Student.student_class).distinct().all()
    def class_sort_key(c):
        import re
        m = re.search(r'(\d+)', c[0])
        return int(m.group(1)) if m else 0
    classes = sorted(classes, key=class_sort_key)
    academic_years = get_all_academic_years_from_marks_tables()
    selected_academic_year = request.args.get('academic_year') or (academic_years[0] if academic_years else get_current_academic_year())
    selected_class = request.args.get('class')
    exam_types = [et.name for et in ExamType.query.order_by(ExamType.name).all()]
    selected_exam_type = request.args.get('exam_type') or (exam_types[0] if exam_types else None)
    months = [
        'January', 'February', 'March', 'April', 'May', 'June',
        'July', 'August', 'September', 'October', 'November', 'December'
    ]
    selected_month = request.args.get('month') if selected_exam_type and selected_exam_type.lower() == 'monthly' else None
    normalized_month = normalize_month_name(selected_month) if selected_month else None
    class_ranks = []
    max_marks_per_subject = 10 if selected_exam_type and selected_exam_type.lower() == 'monthly' else 100
    if selected_class:
        students = Student.query.filter_by(student_class=selected_class).all()
        student_totals = []
        all_subjects = get_all_subjects()
        for s in students:
            class_str = str(s.student_class).upper()
            if (class_str.startswith('11') or class_str.startswith('12')) and s.stream:
                relevant_subjects = get_subjects_by_stream(s.stream)
            else:
                relevant_subjects = get_subjects_for_class(s.student_class)
            subject_count = len(relevant_subjects)
            total = 0
            has_marks = False
            for subj in relevant_subjects:
                subj_model = next((sub['model'] for sub in all_subjects if sub['name'] == subj), None)
                if not subj_model:
                    continue
                q = subj_model.query.filter_by(student_id=str(s.id), student_class=s.student_class)
                if selected_exam_type:
                    q = q.filter_by(exam_type=selected_exam_type)
                if selected_exam_type and selected_exam_type.lower() == 'monthly' and normalized_month:
                    q = q.filter(func.lower(func.trim(subj_model.month)) == normalized_month.lower())
                if selected_academic_year and hasattr(subj_model, 'academic_year'):
                    q = q.filter_by(academic_year=selected_academic_year)
                m = q.first()
                if m:
                    has_marks = True
                    total += m.marks
            percent = (total / (subject_count * max_marks_per_subject) * 100) if subject_count and has_marks else None
            student_totals.append({'name': s.name, 'percent': None if percent is None else round(percent, 2)})
        if student_totals:
            student_totals.sort(key=lambda x: (x['percent'] if x['percent'] is not None else -1), reverse=True)
            ranked_students = []
            prev_percent = None
            rank = 0
            for idx, s in enumerate(student_totals):
                if prev_percent is None or s['percent'] != prev_percent:
                    rank = idx + 1
                ranked_students.append({'name': s['name'], 'percent': s['percent'], 'rank': rank})
                prev_percent = s['percent']
            class_ranks.append({'class': selected_class, 'ranks': ranked_students})
        else:
            class_ranks.append({'class': selected_class, 'ranks': [], 'no_data': True})
    return render_template('class_ranks.html', classes=[c[0] for c in classes], selected_class=selected_class, class_ranks=class_ranks, exam_types=exam_types, selected_exam_type=selected_exam_type, months=months, selected_month=selected_month, academic_years=academic_years, selected_academic_year=selected_academic_year)

@app.route('/admin/download-class-ranks')
def download_class_ranks():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    selected_class = request.args.get('class')
    if not selected_class:
        return redirect(url_for('class_ranks'))
    students = Student.query.filter_by(student_class=selected_class).all()
    student_totals = []
    for s in students:
        total = 0
        for subj in get_all_subjects():
            m = subj['model'].query.filter_by(student_id=s.id, student_class=s.student_class).first()
            total += m.marks if m else 0
        student_totals.append({'name': s.name, 'total': total})
    student_totals.sort(key=lambda x: x['total'], reverse=True)
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(['Rank', 'Name', 'Total Marks'])
    for idx, s in enumerate(student_totals, 1):
        writer.writerow([idx, s['name'], s['total']])
    output.seek(0)
    return Response(output.getvalue(), mimetype='text/csv', headers={"Content-Disposition": f"attachment;filename={selected_class}_ranks.csv"})

@app.route('/admin/payment-status', methods=['GET'])
def payment_status():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    classes = db.session.query(Student.student_class).distinct().all()
    def class_sort_key(c):
        import re
        m = re.search(r'(\d+)', c[0])
        return int(m.group(1)) if m else 0
    classes = sorted(classes, key=class_sort_key)
    selected_class = request.args.get('class')
    filter_status = request.args.get('filter', 'All')
    # Academic year logic
    def get_academic_years():
        years = set([y[0] for y in db.session.query(FeeStatus.academic_year).distinct().all() if y[0]])
        years.add(get_current_academic_year())
        return sorted(years)
    academic_years = get_academic_years()
    selected_year = request.args.get('academic_year', get_current_academic_year())
    students = []
    student_fees = []
    if selected_class:
        students = Student.query.filter_by(student_class=selected_class).all()
        for s in students:
            fee = s.fee_status.filter_by(academic_year=selected_year).first()
            student_fees.append({'student': s, 'fee': fee})
    return render_template(
        'payment_status.html',
        classes=[c[0] for c in classes],
        selected_class=selected_class,
        students=students,
        student_fees=student_fees,
        filter_status=filter_status,
        academic_years=academic_years,
        selected_year=selected_year
    )

@app.route('/admin/download-fees-csv')
def download_fees_csv():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    selected_class = request.args.get('class')
    filter_status = request.args.get('filter', 'All')
    students = Student.query.filter_by(student_class=selected_class).all() if selected_class else []
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(['Name', 'Roll No', 'Class', 'Total Fee', 'Paid Fee', 'Due Fee', 'Payment Status'])
    for s in students:
        fee = s.fee_status.first()
        if not fee:
            continue
        if filter_status == 'Paid' and fee.payment_status != 'Paid':
            continue
        if filter_status == 'Due' and fee.payment_status == 'Paid':
            continue
        writer.writerow([s.name, s.roll_no, s.student_class, fee.total_fee, fee.paid_fee, fee.due_fee, fee.payment_status])
    output.seek(0)
    return Response(
        output.getvalue(),
        mimetype='text/csv',
        headers={"Content-Disposition": f"attachment;filename={selected_class}_fees_{filter_status}.csv"}
    )

@app.route('/admin/view-students')
def admin_view_students():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    classes = db.session.query(Student.student_class).distinct().all()
    # Sort classes by class number (same as topper_data)
    def class_sort_key(c):
        import re
        m = re.search(r'(\d+)', c[0])
        return int(m.group(1)) if m else 0
    classes = sorted(classes, key=class_sort_key)
    selected_class = request.args.get('class')
    students = []
    exam_types = ExamType.query.all()
    if selected_class:
        students = Student.query.filter_by(student_class=selected_class).all()
    return render_template('admin_view_students.html', classes=[c[0] for c in classes], selected_class=selected_class, students=students, exam_types=exam_types)

@app.route('/admin/generate-class-ai-tips', methods=['POST'])
def generate_class_ai_tips():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    selected_class = request.form.get('selected_class')
    exam_type = request.form.get('exam_type')
    if not selected_class or not exam_type:
        flash('Class and exam type are required.', 'danger')
        return redirect(url_for('admin_view_students'))
    students = Student.query.filter_by(student_class=selected_class).all()
    count = 0
    for student in students:
        # Get marks_dict for this student and exam_type
        _, _, _, _, marks_dict = calculate_total_and_rank(student, exam_type)
        regenerate_ai_tip(student.id, student.student_class, exam_type, marks_dict)
        count += 1
    flash(f'AI tips generated for {count} students in {selected_class} ({exam_type})!', 'success')
    return redirect(url_for('admin_view_students', **{'class': selected_class}))

@app.route('/admin/view-teachers')
def admin_view_teachers():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    
    # Get all teachers grouped by subject
    teachers_by_subject = {}
    all_teachers = Teacher.query.all()
    
    for teacher in all_teachers:
        if teacher.subject not in teachers_by_subject:
            teachers_by_subject[teacher.subject] = []
        teachers_by_subject[teacher.subject].append(teacher)
    
    subjects_with_teachers = []
    for subject_name in teachers_by_subject.keys():
        subject_obj = Subject.query.filter_by(name=subject_name).first()
        if subject_obj:
            subjects_with_teachers.append(subject_obj)
    subjects_with_teachers.sort(key=lambda x: x.name)
    
    selected_subject = request.args.get('subject')

    # --- STATISTICS ---
    active_subjects = Subject.query.count()
    total_teachers = len(all_teachers)
    subject_assignments = Teacher.query.count()  # Each teacher has one subject
    avg_teachers_per_subject = round(subject_assignments / active_subjects, 1) if active_subjects else 0

    return render_template(
        'admin_view_teachers.html',
        subjects=subjects_with_teachers,
        teachers_by_subject=teachers_by_subject,
        selected_subject=selected_subject,
        all_teachers=all_teachers,
        active_subjects=active_subjects,
        total_teachers=total_teachers,
        subject_assignments=subject_assignments,
        avg_teachers_per_subject=avg_teachers_per_subject
    )

@app.route('/admin/view-fees')
def admin_view_fees():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    classes = db.session.query(TotalFee.student_class).distinct().all()
    selected_class = request.args.get('class')
    fee = None
    if selected_class:
        fee = TotalFee.query.filter_by(student_class=selected_class).first()
    return render_template('admin_view_fees.html', classes=[c[0] for c in classes], selected_class=selected_class, fee=fee)

@app.route('/admin/view-exam-types')
def admin_view_exam_types():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    exam_types = ExamType.query.all()
    selected_exam = request.args.get('exam')
    return render_template('admin_view_exam_types.html', exam_types=exam_types, selected_exam=selected_exam)

@app.route('/admin/download-toppers')
def download_toppers():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    classes = db.session.query(Student.student_class).distinct().all()
    subjects = get_all_subjects()
    num_subjects = len(subjects)
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(['Class', 'Topper Name', 'Total Marks', 'Percent'])
    for c in classes:
        students = Student.query.filter_by(student_class=c[0]).all()
        student_totals = []
        for s in students:
            total = 0
            for subj in subjects:
                m = subj['model'].query.filter_by(student_id=s.id, student_class=s.student_class).first()
                total += m.marks if m else 0
            student_totals.append({'name': s.name, 'total': total})
        if student_totals:
            student_totals.sort(key=lambda x: x['total'], reverse=True)
            topper = student_totals[0]
            percent = (topper['total'] / (num_subjects * 100)) * 100 if num_subjects else 0
            writer.writerow([c[0], topper['name'], topper['total'], f"{percent:.2f}"])
    output.seek(0)
    return Response(output.getvalue(), mimetype='text/csv', headers={"Content-Disposition": "attachment;filename=toppers.csv"})

@app.route('/admin/download-students')
def download_students():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    selected_class = request.args.get('class')
    if selected_class:
        students = Student.query.filter_by(student_class=selected_class).all()
    else:
        students = Student.query.all()
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(['ID', 'Name', 'Roll Number', 'Class', 'Password', 'Fee Status'])
    for s in students:
        fee = s.fee_status.first()
        fee_status = fee.payment_status if fee else 'N/A'
        writer.writerow([s.id, s.name, s.roll_no, s.student_class, s.password, fee_status])
    output.seek(0)
    return Response(output.getvalue(), mimetype='text/csv', headers={"Content-Disposition": "attachment;filename=students.csv"})

@app.route('/admin/download-teachers')
def download_teachers():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    
    selected_subject = request.args.get('subject')
    
    if selected_subject:
        # Download teachers for specific subject
        teachers = Teacher.query.filter_by(subject=selected_subject).all()
        filename = f"teachers_{selected_subject.lower()}.csv"
    else:
        # Download all teachers
        teachers = Teacher.query.all()
        filename = "all_teachers.csv"
    
    output = io.StringIO()
    writer = csv.writer(output)
    
    # Enhanced CSV headers
    writer.writerow(['ID', 'Name', 'Email', 'Subject', 'Assigned Classes', 'Classes Count'])
    
    for teacher in teachers:
        classes_list = teacher.classes.split(',') if teacher.classes else []
        classes_count = len(classes_list)
        classes_str = ', '.join([c.strip() for c in classes_list]) if classes_list else 'None'
        
        writer.writerow([
            teacher.id, 
            teacher.name, 
            teacher.email, 
            teacher.subject,
            classes_str,
            classes_count
        ])
    
    output.seek(0)
    
    # Log the export
    log_export(
        filename=filename,
        file_type='csv',
        export_type='teachers',
        user_type='admin',
        user_id=None,
        file_size=len(output.getvalue().encode('utf-8'))
    )
    
    return Response(
        output.getvalue(), 
        mimetype='text/csv', 
        headers={"Content-Disposition": f"attachment;filename={filename}"}
    )

@app.route('/admin/view-topper-data')
def view_topper_data_redirect():
    return redirect(url_for('topper_data'))

@app.route('/admin/add-fee', methods=['GET', 'POST'])
def admin_add_fee():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    # Get all unique class names from the Student table
    classes = db.session.query(Student.student_class).distinct().all()
    classes = [c[0] for c in classes]

    # Academic year logic
    def get_academic_years():
        # Get all unique academic years from FeeStatus table, plus current year
        years = set([y[0] for y in db.session.query(FeeStatus.academic_year).distinct().all() if y[0]])
        years.add(get_current_academic_year())
        return sorted(years)
    academic_years = get_academic_years()
    selected_class = request.args.get('class_name')
    selected_year = request.args.get('academic_year', get_current_academic_year())
    students = []
    if request.method == 'POST':
        selected_class = request.form['selected_class_name']
        selected_year = request.form['academic_year']
        students = Student.query.filter_by(student_class=selected_class).all()
        for s in students:
            total_fee = int(request.form.get(f'total_fee_{s.id}', 0))
            paid_fee = int(request.form.get(f'paid_fee_{s.id}', 0))
            due_fee = total_fee - paid_fee
            status = 'Paid' if due_fee == 0 else ('Partial' if paid_fee > 0 else 'Unpaid')
            fee = FeeStatus.query.filter_by(student_id=s.id, academic_year=selected_year).first()
            if fee:
                fee.total_fee = total_fee
                fee.paid_fee = paid_fee
                fee.due_fee = due_fee
                fee.payment_status = status
            else:
                fee = FeeStatus(student_id=s.id, academic_year=selected_year, total_fee=total_fee, paid_fee=paid_fee, due_fee=due_fee, payment_status=status)
                db.session.add(fee)
        db.session.commit()
        # Refresh students to get latest fee_status in template
        for s in students:
            db.session.refresh(s)
        flash('Fee details updated!')
        return redirect(url_for('admin_add_fee', class_name=selected_class, academic_year=selected_year))
    if selected_class:
        selected_year = request.args.get('academic_year', selected_year)
        students = Student.query.filter_by(student_class=selected_class).all()
    return render_template('add_fee.html', classes=classes, selected_class=selected_class, students=students, academic_years=academic_years, selected_year=selected_year)

@app.route('/admin/promote-students', methods=['GET', 'POST'])
def promote_students():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    # Get all unique class names from the Student table
    all_classes = [c[0] for c in db.session.query(Student.student_class).distinct().order_by(Student.student_class).all()]
    # Only show classes 1-11 (not 12th classes)
    import re
    classes = [c for c in all_classes if re.match(r'^(1[0-1]|[1-9])[A-Z]$', c.strip().upper())]
    selected_class = request.args.get('class_name')
    students = []
    is_10th = False
    stream_choices = STREAM_CHOICES
    stream_to_classes = STREAM_TO_CLASSES
    if selected_class:
        students = Student.query.filter_by(student_class=selected_class, status='active').all()
        is_10th = selected_class.strip().upper().startswith('10')
    if request.method == 'POST' and students:
        promote_class = request.form['selected_class_name']
        match = re.search(r'(\d+)', promote_class)
        if match:
            num = int(match.group(1))
            next_class = promote_class.replace(str(num), str(num + 1), 1)
        else:
            next_class = promote_class  # fallback
        students = Student.query.filter_by(student_class=promote_class, status='active').all()
        current_year = get_current_academic_year()
        if next_class.startswith('11'):
            for s in students:
                stream = request.form.get(f'stream_{s.id}')
                new_class = request.form.get(f'class_{s.id}')
                if not stream or not new_class:
                    flash(f'Please select both stream and class for {s.name} (Roll: {s.roll_no})', 'danger')
                    return render_template('promote_students.html', classes=classes, selected_class=promote_class, students=students, is_10th=True, stream_choices=stream_choices, stream_to_classes=stream_to_classes)
                # Auto-update roll number prefix
                old_roll = s.roll_no
                suffix = old_roll[-3:] if len(old_roll) > 3 else old_roll
                s.roll_no = f"{new_class}{suffix}"
                s.stream = stream
                s.student_class = new_class
                s.current_class = new_class
                db.session.add(Promotion(student_id=s.id, from_class=promote_class, to_class=new_class, year=int(current_year.split('-')[0])))
        else:
            for s in students:
                # Auto-update roll number prefix
                old_roll = s.roll_no
                suffix = old_roll[-3:] if len(old_roll) > 3 else old_roll
                s.roll_no = f"{next_class}{suffix}"
                s.student_class = next_class
                s.current_class = next_class
                db.session.add(Promotion(student_id=s.id, from_class=promote_class, to_class=next_class, year=int(current_year.split('-')[0])))
        db.session.commit()
        flash(f'Students promoted to {next_class}!', 'success')
        return redirect(url_for('promote_students', class_name=next_class))
    return render_template('promote_students.html', classes=classes, selected_class=selected_class, students=students, is_10th=is_10th, stream_choices=stream_choices, stream_to_classes=stream_to_classes)

@app.route('/admin/graduate-students', methods=['POST', 'GET'])
def graduate_students():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    # Get all students to see what class formats exist
    all_students = Student.query.all()
    # Check all unique class values
    all_classes = set()
    for student in all_students:
        if student.student_class:
            all_classes.add(student.student_class)
        if student.current_class:
            all_classes.add(student.current_class)
    # Find all Class 12 students (status=active)
    class_12_students = Student.query.filter(
        db.or_(
            Student.student_class.ilike('Class 12%'),
            Student.student_class.ilike('12%'),
            Student.student_class == '12',
            Student.student_class == 'Class 12',
            Student.current_class.ilike('Class 12%'),
            Student.current_class.ilike('12%'),
            Student.current_class == '12',
            Student.current_class == 'Class 12',
        ),
        Student.status == 'active'
    ).all()
    if request.method == 'POST':
        # Get all class 12 student IDs
        student_ids = [s.id for s in class_12_students]
        if student_ids:
            try:
                # Delete related attendance
                StudentAttendance.query.filter(StudentAttendance.student_id.in_(student_ids)).delete(synchronize_session=False)
                # Delete related YearlyFees
                YearlyFees.query.filter(YearlyFees.student_id.in_(student_ids)).delete(synchronize_session=False)
                # Delete related FeeStatus
                FeeStatus.query.filter(FeeStatus.student_id.in_(student_ids)).delete(synchronize_session=False)
                # Delete related Promotion
                Promotion.query.filter(Promotion.student_id.in_(student_ids)).delete(synchronize_session=False)
                # Delete related AI tips
                AiTip.query.filter(AiTip.student_id.in_(student_ids)).delete(synchronize_session=False)
                # Delete marks from all subject tables
                from sqlalchemy import inspect, text
                inspector = inspect(db.engine)
                subject_tables = [t for t in inspector.get_table_names() if t.endswith('_marks')]
                for table_name in subject_tables:
                    try:
                        stmt = text(f"DELETE FROM {table_name} WHERE student_id = :student_id")
                        db.session.execute(stmt, {"student_id": str(student.id)})
                    except Exception as table_err:
                        db.session.rollback()
                        flash(f"Error deleting student: Could not delete from table {table_name}: {table_err}", 'danger')
                        return redirect(url_for('admin_view_students'))
                # Finally, delete the students
                Student.query.filter(Student.id.in_(student_ids)).delete(synchronize_session=False)
                db.session.commit()
                flash('🎓 Students successfully graduated and removed from the system.', 'success')
            except Exception as e:
                db.session.rollback()
                flash(f'Error graduating students: {str(e)}', 'danger')
        else:
            flash('No Class 12 students found to graduate.', 'info')
        return redirect(url_for('graduate_students'))
    return render_template('graduate_students.html', students=class_12_students)

@app.route('/admin/fix-student-status')
def fix_student_status():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    # Set status='active' where status is NULL or empty
    students = Student.query.filter((Student.status == None) | (Student.status == '')).all()
    for s in students:
        s.status = 'active'
    # Normalize student_class values
    for s in Student.query.all():
        if s.student_class.lower().startswith('class'):
            num = ''.join(filter(str.isdigit, s.student_class))
            if num:
                s.student_class = f'Class {int(num)}'
    db.session.commit()
    flash('Student status and class names fixed!')
    return redirect(url_for('admin_dashboard'))

@app.route('/teacher-dashboard', methods=['GET', 'POST'])
def teacher_dashboard():
    if session.get('user') != 'teacher':
        return redirect(url_for('teacher_login'))
    teacher_id = session['teacher_id']
    teacher_email = session.get('teacher_email')
    # Get all teachers with the same email
    teachers_with_email = Teacher.query.filter_by(email=teacher_email).all()
    teacher_name = teachers_with_email[0].name if teachers_with_email else "Teacher"
    # Aggregate all classes from all teachers with this email
    all_classes_set = set()
    for t in teachers_with_email:
        if t.classes:
            all_classes_set.update([c.strip() for c in t.classes.split(',') if c.strip()])
    # Also add coordinator classes for all these teachers
    for t in teachers_with_email:
        coordinator_classes = [cc.class_name for cc in ClassCoordinator.query.filter_by(teacher_id=t.id).all()]
        all_classes_set.update(coordinator_classes)
    # Build class dropdown: label coordinator class
    coordinator_classes = set()
    for t in teachers_with_email:
        coordinator_classes.update([cc.class_name for cc in ClassCoordinator.query.filter_by(teacher_id=t.id).all()])
    classes = []
    for c in sorted(all_classes_set):
        if c in coordinator_classes:
            classes.append(f"{c} (Class Coordinator)")
        else:
            classes.append(c)
    exam_types = ExamType.query.all()
    students = []
    selected_class = request.form.get('student_class') if request.method == 'POST' else None
    selected_class_raw = selected_class.replace(' (Class Coordinator)', '') if selected_class else None
    selected_exam = None
    selected_month = None
    selected_week = None
    marks_dict = {}
    # --- Subject aggregation logic ---
    teacher_subjects = set()
    if selected_class_raw:
        # Find all teachers with this email who are assigned to this class
        teachers_for_class = [t for t in teachers_with_email if t.classes and selected_class_raw in [c.strip() for c in t.classes.split(',') if c.strip()]]
        # Also include if coordinator for this class
        for t in teachers_with_email:
            if ClassCoordinator.query.filter_by(teacher_id=t.id, class_name=selected_class_raw).first():
                teachers_for_class.append(t)
        # Remove duplicates
        teachers_for_class = list({t.id: t for t in teachers_for_class}.values())
        # Aggregate subjects from ClassSubject table for this class and these teachers
        class_subjects = ClassSubject.query.filter(ClassSubject.teacher_id.in_([t.id for t in teachers_for_class]), ClassSubject.class_name==selected_class_raw).all()
        if class_subjects:
            for cs in class_subjects:
                teacher_subjects.add(cs.subject)
        else:
            # Fallback: aggregate from teacher.subject field
            for t in teachers_for_class:
                if t.subject:
                    teacher_subjects.update([s.strip() for s in t.subject.split(',') if s.strip()])
    else:
        # No class selected yet: show all subjects for all teachers with this email
        for t in teachers_with_email:
            if t.subject:
                teacher_subjects.update([s.strip() for s in t.subject.split(',') if s.strip()])
    # --- End subject aggregation logic ---
    if request.method == 'POST' and selected_class_raw:
        selected_exam = request.form.get('exam_type')
        selected_month = request.form.get('month') if selected_exam == 'Monthly' else None
        selected_week = request.form.get('week') if selected_exam == 'Weekly' else None
        selected_subject = request.form.get('selected_subject')
        selected_academic_year = request.form.get('academic_year')
        students = Student.query.filter_by(student_class=selected_class_raw).all()
        subject_model = get_subject_model(selected_subject) if selected_subject else None
        for s in students:
            marks_dict[s.id] = ''  # Default to empty
            if selected_exam and selected_subject and selected_academic_year:
                query = subject_model.query.filter_by(student_id=str(s.id), exam_type=selected_exam, student_class=selected_class_raw)
                if selected_month:
                    query = query.filter_by(month=selected_month)
                if selected_week:
                    query = query.filter_by(month=selected_week)
                if hasattr(subject_model, 'academic_year'):
                    query = query.filter_by(academic_year=selected_academic_year)
                mark = query.first()
                if mark:
                    marks_dict[s.id] = mark.marks
    months = [
        'January', 'February', 'March', 'April', 'May', 'June',
        'July', 'August', 'September', 'October', 'November', 'December'
    ]
    return render_template('teacher_dashboard.html', 
                         teacher_subjects=sorted(teacher_subjects),
                         selected_subject=request.form.get('selected_subject') if request.method == 'POST' else None,
                         classes=classes,
                         exam_types=exam_types, 
                         students=students, 
                         marks_dict=marks_dict, 
                         selected_class=selected_class,
                         selected_exam=selected_exam, 
                         selected_month=selected_month, 
                         selected_week=selected_week,
                         coordinator_classes=list(coordinator_classes),
                         months=months,
                         current_year=datetime.now().year,
                         teacher_name=teacher_name
    )
@app.route('/teacher/my-attendance', methods=['GET', 'POST'])
def teacher_my_attendance():
    if session.get('user') != 'teacher':
        return redirect(url_for('teacher_login'))
    teacher_id = session.get('teacher_id')
    today = date.today()
    already_marked = False
    from sqlalchemy import and_
    attendance_record = TeacherAttendance.query.filter(
        and_(TeacherAttendance.teacher_id == teacher_id, TeacherAttendance.date == today)
    ).first()
    if attendance_record:
        already_marked = True
    if request.method == 'POST' and not already_marked:
        # Mark present
        new_attendance = TeacherAttendance(
            teacher_id=teacher_id,
            date=today,
            status='Present',
            marked_by='Teacher'
        )
        db.session.add(new_attendance)
        db.session.commit()
        flash('Attendance marked as Present for today!', 'success')
        return redirect(url_for('teacher_my_attendance'))
    return render_template('teacher_my_attendance.html', today=today, already_marked=already_marked)



@app.route('/teacher/add-marks', methods=['POST'])
def add_marks():
    if session.get('user') != 'teacher':
        return redirect(url_for('teacher_login'))
    teacher = Teacher.query.get(session['teacher_id'])
    selected_subject = request.form.get('selected_subject')
    
    if not selected_subject:
        flash('No subject selected!', 'error')
        return redirect(url_for('teacher_dashboard'))
    
    print(f"DEBUG: add_marks called for subject: '{selected_subject}'")
    
    try:
        subject_model = get_subject_model(selected_subject)
        if not subject_model:
            print(f"DEBUG: get_subject_model returned None for '{selected_subject}', attempting create_subject_model")
            # Try to create the table/model automatically
            subject_model = create_subject_model(selected_subject)
            if subject_model:
                try:
                    print(f"DEBUG: Attempting to create table for model: {subject_model}")
                    subject_model.__table__.create(db.engine, checkfirst=True)
                    print(f"DEBUG: Table creation successful for '{selected_subject}'")
                    # flash(f"Marks table for subject '{selected_subject}' created. You can now add marks.", "success")
                except Exception as e:
                    error_msg = f"Error creating marks table for subject '{selected_subject}': {str(e)}"
                    print(f"ERROR: {error_msg}")
                    print(f"TRACEBACK: {traceback.format_exc()}")
                    flash(error_msg, "danger")
                    return redirect(url_for('teacher_dashboard'))
            else:
                error_msg = f"Could not create marks table/model for subject '{selected_subject}'. Please contact admin."
                print(f"ERROR: {error_msg}")
                print(f"DEBUG: create_subject_model returned None for '{selected_subject}'")
                flash(error_msg, "danger")
                return redirect(url_for('teacher_dashboard'))
        
        print(f"DEBUG: Using subject model: {subject_model}")
        print(f"DEBUG: Model table name: {subject_model.__tablename__}")
        
        student_ids = request.form.getlist('student_id')
        marks_list = request.form.getlist('marks')
        exam_type = request.form['exam_type']
        student_class = request.form['student_class']
        month = request.form.get('month') if exam_type == 'Monthly' else None
        academic_year = request.form.get('academic_year')
        if not academic_year:
            flash('Academic year is required!', 'danger')
            return redirect(url_for('teacher_dashboard'))
        print(f"DEBUG: Processing {len(student_ids)} students for {exam_type} exam, academic_year={academic_year}")
        for sid, marks in zip(student_ids, marks_list):
            if not marks.strip():  # Skip empty marks
                continue
            query = subject_model.query.filter_by(student_id=str(sid), exam_type=exam_type, student_class=student_class)
            if month:
                query = query.filter_by(month=month)
            # Try to filter by academic_year if column exists
            try:
                if hasattr(subject_model, 'academic_year'):
                    query = query.filter_by(academic_year=academic_year)
            except Exception as e:
                print(f"DEBUG: academic_year column not available for {subject_model.__tablename__}: {e}")
            
            mark_obj = query.first()
            if mark_obj:
                mark_obj.marks = int(marks)
                try:
                    if hasattr(mark_obj, 'academic_year'):
                        mark_obj.academic_year = academic_year
                except Exception as e:
                    print(f"DEBUG: Could not set academic_year for existing mark: {e}")
                print(f"DEBUG: Updated marks for student {sid}: {marks}, year={academic_year}")
            else:
                kwargs = dict(student_id=str(sid), exam_type=exam_type, student_class=student_class, marks=int(marks), month=month)
                try:
                    if hasattr(subject_model, 'academic_year'):
                        kwargs['academic_year'] = academic_year
                except Exception as e:
                    print(f"DEBUG: Could not add academic_year to new mark: {e}")
                new_mark = subject_model(**kwargs)
                db.session.add(new_mark)
                print(f"DEBUG: Added new marks for student {sid}: {marks}, year={academic_year}")
        
        db.session.commit()
        print(f"DEBUG: Successfully committed marks for '{selected_subject}'")
        flash('Marks updated!')
        
    except Exception as e:
        error_msg = f"Unexpected error while adding marks for '{selected_subject}': {str(e)}"
        print(f"ERROR: {error_msg}")
        print(f"TRACEBACK: {traceback.format_exc()}")
        flash(error_msg, "danger")
        db.session.rollback()
        
    return redirect(url_for('teacher_dashboard'))

def get_subjects_for_class(student_class):
    """
    Returns the list of subject names for a given class/section.
    """
    class_str = str(student_class).upper()
    if any(class_str.startswith(str(n)) for n in range(1, 11)):
        # Classes 1-10
        return ["English", "Hindi", "Science", "Mathematics", "Social Science", "Sanskrit"]
    elif class_str.startswith("11") or class_str.startswith("12"):
        section = class_str[-1]
        if section in ["A", "C"]:
            return ["English", "Hindi", "Physics", "Chemistry", "Mathematics"]
        elif section in ["B", "D"]:
            return ["English", "Hindi", "Physics", "Chemistry", "Biology"]
    # Default fallback
    return []

def get_subjects_by_stream(stream):
    """Get subjects for a specific stream (all in Title Case)"""
    mapping = {
        "Mathematics": ["English", "Hindi", "Physics", "Chemistry", "Mathematics"],
        "Biology": ["English", "Hindi", "Physics", "Chemistry", "Biology"],
        "Commerce": ["English", "Hindi", "Accounts", "Business Studies", "Economics"],
        "Arts": ["English", "Hindi", "History", "Political Science", "Geography"],
        "Agriculture": ["English", "Hindi", "Agriculture", "Economics", "Accountancy"],
    }
    try:
        return mapping.get(stream, [])
    except Exception as e:
        print(f"Error getting subjects for stream {stream}: {e}")
        return []

# Utility: Get class topper for any exam type

def get_class_topper(class_name, exam_type, month=None, week=None):
    """
    Returns (topper_name, topper_percent) for the given class and exam type.
    If no students or marks, returns (None, None).
    """
    class_percentages = calculate_class_percentages(class_name, exam_type, month, week)
    if not class_percentages:
        return None, None
    topper_data = class_percentages[0]
    topper_name = topper_data['student'].name
    topper_percent = topper_data['percentage']
    return topper_name, topper_percent

# --- DENSE RANKING AND MULTI-TOPPER LOGIC ---
def get_dense_ranks(class_name, exam_type, month=None, week=None):
    """
    Returns a list of (student, percent, rank) for the class and exam type, using dense ranking.
    """
    class_percentages = calculate_class_percentages(class_name, exam_type, month, week)
    # Each entry: {'student': student, 'percentage': percent, ...}
    # Sort by percent descending (already sorted in calculate_class_percentages)
    ranks = []
    current_rank = 1
    previous_percent = None
    for i, entry in enumerate(class_percentages):
        percent = entry['percentage']
        student = entry['student']
        if percent != previous_percent:
            rank = current_rank
        else:
            rank = ranks[-1][2] if ranks else 1
        ranks.append((student, percent, rank))
        current_rank += 1
        previous_percent = percent
    return ranks

@app.route('/student-dashboard')
def student_dashboard():
    if session.get('user') != 'student':
        return redirect(url_for('student_login'))
    try:
        student = Student.query.get(session['student_id'])
        if not student:
            flash('Student not found. Please contact administrator.', 'error')
            return redirect(url_for('student_login'))
        exam_types = ExamType.query.all()
        selected_exam = request.args.get('exam_type') or (exam_types[0].name if exam_types else None)
        selected_week = request.args.get('week')
        selected_month = request.args.get('month')
        # --- Academic Year Dropdown ---
        inspector = inspect(db.engine)
        subject_tables = [t for t in inspector.get_table_names() if t.endswith('_marks')]
        academic_years = set()
        for table_name in subject_tables:
            columns = [col['name'] for col in inspector.get_columns(table_name)]
            if 'academic_year' not in columns:
                try:
                    db.session.execute(text(f'ALTER TABLE {table_name} ADD COLUMN academic_year VARCHAR(9)'))
                    db.session.commit()
                except Exception as e:
                    db.session.rollback()
                    print(f"DEBUG: Could not add academic_year to {table_name}: {e}")
        for table_name in subject_tables:
            try:
                result = db.session.execute(
                    text(f"SELECT DISTINCT academic_year FROM {table_name} WHERE student_id::text = :sid AND academic_year IS NOT NULL"),
                    {"sid": str(student.id)}
                )
                for row in result:
                    year = row[0]
                    if year and len(year) == 9 and '-' in year:
                        academic_years.add(year)
            except Exception as e:
                print(f"DEBUG: Error fetching academic_years from {table_name}: {e}")
                continue
        academic_years = sorted(list(academic_years), reverse=True)
        selected_academic_year = request.args.get('academic_year') or (academic_years[0] if academic_years else None)
        # Use stream for class 11/12, else default logic
        class_str = str(student.student_class).upper()
        if (class_str.startswith('11') or class_str.startswith('12')) and student.stream:
            relevant_subjects = set(get_subjects_by_stream(student.stream))
        else:
            relevant_subjects = set(get_subjects_for_class(student.student_class))
        all_subjects = get_all_subjects()
        subject_model_map = {subj['name']: subj['model'] for subj in all_subjects if subj['model']}
        normalized_subject_map = {}
        for subj_name, model in subject_model_map.items():
            if not model:
                continue
            query = model.query.filter_by(student_id=str(student.id), exam_type=selected_exam, student_class=student.student_class)
            if selected_exam and selected_exam.lower() == 'monthly' and selected_month:
                query = query.filter_by(month=selected_month)
            elif selected_exam and selected_exam.lower() == 'weekly' and selected_week:
                query = query.filter_by(month=selected_week)
            if selected_academic_year and hasattr(model, 'academic_year'):
                query = query.filter_by(academic_year=selected_academic_year)
            if query.first():
                norm = subj_name.strip().title()
                if norm not in normalized_subject_map:
                    normalized_subject_map[norm] = subj_name
        all_normalized_subjects = set([s.strip().title() for s in relevant_subjects]) | set(normalized_subject_map.keys())
        filtered_subjects = sorted(all_normalized_subjects)
        subject_count = len(filtered_subjects)
        if selected_exam and selected_exam.lower() == 'monthly':
            max_marks = subject_count * 10
        else:
            max_marks = subject_count * 100
        marks_dict = {}
        total = 0
        missing_subjects = []
        percentage_error = None
        topper_display = None
        for norm_subj_name in filtered_subjects:
            subj_name = normalized_subject_map.get(norm_subj_name)
            if not subj_name:
                subj_name = next((s for s in subject_model_map if s.strip().title() == norm_subj_name), None)
            model = subject_model_map.get(subj_name)
            if not model:
                marks_dict[norm_subj_name] = 'N/A'
                missing_subjects.append(norm_subj_name)
                continue
            try:
                query = model.query.filter_by(student_id=str(student.id), exam_type=selected_exam, student_class=student.student_class)
                if selected_exam and selected_exam.lower() == 'monthly' and selected_month:
                    query = query.filter_by(month=selected_month)
                elif selected_exam and selected_exam.lower() == 'weekly' and selected_week:
                    query = query.filter_by(month=selected_week)
                if selected_academic_year and hasattr(model, 'academic_year'):
                    query = query.filter_by(academic_year=selected_academic_year)
                mark_obj = query.first()
                if mark_obj:
                    marks_dict[norm_subj_name] = mark_obj.marks
                    total += mark_obj.marks
                else:
                    marks_dict[norm_subj_name] = 0
                    missing_subjects.append(norm_subj_name)
            except Exception as e:
                print(f"Error getting marks for {norm_subj_name}: {e}")
                marks_dict[norm_subj_name] = 'N/A'
                missing_subjects.append(norm_subj_name)
        percent = (total / max_marks * 100) if max_marks > 0 else 0
        monthly_warning = None
        if selected_exam and selected_exam.lower() == 'monthly' and selected_month:
            if any(marks_dict[subj] in (0, 'N/A') for subj in filtered_subjects):
                monthly_warning = 'Marks for all subjects not entered for this month. Please contact your teacher.'
                percent = None
                rank = None
                topper_display = None
                topper_percent = None
        rank = None
        topper = None
        topper_percent = None
        topper_list = []
        try:
            dense_ranks = get_dense_ranks(student.student_class, selected_exam, selected_month, selected_week)
            for s, percent_val, dense_rank in dense_ranks:
                if s.id == student.id:
                    rank = dense_rank
            if dense_ranks:
                top_percent = dense_ranks[0][1]
                topper_set = set()
                for s, percent_val, r in dense_ranks:
                    if percent_val == top_percent:
                        topper_set.add((s.name, percent_val))
                topper_list = sorted(topper_set)
                topper_display = ', '.join([f"{name} ({percent:.1f}%)" for name, percent in topper_list])
                topper = topper_display
        except Exception as e:
            print(f"Error in dense ranking/topper logic: {e}")
            percentage_error = "Unable to calculate rank/topper due to missing data"
        monthly_comparison = None
        hindi_ai_tip = None
        ai_tip = None
        try:
            if selected_exam == 'Monthly' and selected_month:
                monthly_comparison = get_monthly_comparison(student.id, student.student_class, selected_month)
                hindi_ai_tip = get_hindi_ai_tip(marks_dict, monthly_comparison, selected_exam)
            else:
                hindi_ai_tip = get_hindi_ai_tip(marks_dict, None, selected_exam)
            ai_tip = get_ai_tip(student.id, student.student_class, selected_exam, marks_dict)
        except Exception as e:
            print(f"Error getting AI tips: {e}")
            ai_tip = "Unable to generate AI tips due to missing data"
        # --- Fee summary for all years ---
        fee_status_years = FeeStatus.query.filter_by(student_id=student.id).order_by(FeeStatus.academic_year.desc()).all()
        fee_summary = None
        fee = None
        try:
            fee_summary = get_student_fee_summary(student.id)
            fee = FeeStatus.query.filter_by(student_id=student.id, academic_year=selected_academic_year).first()
        except Exception as e:
            print(f"Error getting fee data: {e}")
        analysis_marks = {}
        try:
            for et in exam_types:
                analysis_marks[et.name] = {}
                for subj_name in filtered_subjects:
                    model = subject_model_map.get(subj_name)
                    mark = None
                    if model:
                        mark = model.query.filter_by(student_id=str(student.id), exam_type=et.name, student_class=student.student_class).first()
                    analysis_marks[et.name][subj_name] = int(mark.marks) if mark else 0
        except Exception as e:
            print(f"Error getting analysis marks: {e}")
        return render_template(
            'student_dashboard.html',
            student=student,
            exam_types=exam_types,
            selected_exam=selected_exam,
            selected_week=selected_week,
            selected_month=selected_month,
            marks_dict=marks_dict,
            total=total,
            percent=percent,
            rank=rank,
            topper=topper,
            topper_percent=topper_percent,
            ai_tip=ai_tip,
            hindi_ai_tip=hindi_ai_tip,
            monthly_comparison=monthly_comparison,
            fee=fee,
            fee_summary=fee_summary,
            fee_status_years=fee_status_years,
            analysis_marks=analysis_marks,
            subject_count=subject_count,
            max_marks=max_marks,
            missing_subjects=missing_subjects,
            percentage_error=percentage_error,
            stream=student.stream,
            monthly_warning=monthly_warning,
            available_academic_years=academic_years,
            selected_academic_year=selected_academic_year,
            academic_years=academic_years, # for debug in template
            current_academic_year=get_current_academic_year()
        )
    except Exception as e:
        import traceback
        traceback.print_exc()
        flash('Unable to load dashboard. Please try again or contact administrator.', 'error')
        return redirect(url_for('student_login'))

@app.route('/student/pay-fee', methods=['POST'])
def pay_fee():
    if session.get('user') != 'student':
        return redirect(url_for('student_login'))
    student = Student.query.get(session['student_id'])
    fee = FeeStatus.query.filter_by(student_id=student.id).first()
    if fee and fee.due_fee > 0:
        pay_amount = int(request.form['pay_amount'])
        fee.paid_fee += pay_amount
        fee.due_fee -= pay_amount
        if fee.due_fee <= 0:
            fee.payment_status = 'Paid'
            fee.due_fee = 0
        else:
            fee.payment_status = 'Partial'
        db.session.commit()
        flash('Payment successful!')
    return redirect(url_for('student_dashboard'))

@app.route('/student/pay-yearly-fee', methods=['POST'])
def pay_yearly_fee():
    """New route for paying fees with yearly fee system"""
    if session.get('user') != 'student':
        return redirect(url_for('student_login'))
    
    student = Student.query.get(session['student_id'])
    pay_amount = int(request.form['pay_amount'])
    academic_year = request.form.get('academic_year', get_current_academic_year())
    
    # Get or create yearly fee record
    yearly_fee = get_or_create_yearly_fee(student.id, academic_year)
    
    if yearly_fee and yearly_fee.due_fee > 0:
        # Update the yearly fee record
        yearly_fee.paid_fee += pay_amount
        yearly_fee.due_fee = max(0, yearly_fee.due_fee - pay_amount)
        yearly_fee.updated_at = datetime.now()
        
        # Update payment status
        if yearly_fee.due_fee <= 0:
            yearly_fee.payment_status = 'Paid'
        else:
            yearly_fee.payment_status = 'Partial'
        
        db.session.commit()
        flash(f'Payment of ₹{pay_amount} successful for academic year {academic_year}!')
    else:
        flash('No due fees found for this academic year.')
    
    return redirect(url_for('student_dashboard'))

@app.route('/student/receipt')
def student_receipt():
    if session.get('user') != 'student':
        return redirect(url_for('student_login'))
    student = Student.query.get(session['student_id'])
    fee = FeeStatus.query.filter_by(student_id=student.id).first()
    return render_template('receipt.html', student=student, fee=fee)

@app.route('/student/add-demo-marks')
def add_demo_marks():
    if session.get('user') != 'student':
        return redirect(url_for('student_login'))
    student = Student.query.get(session['student_id'])
    exam_types = ExamType.query.all()
    subjects = get_all_subjects()
    for et in exam_types:
        for subj in subjects:
            model = subj['model']
            mark_obj = model.query.filter_by(student_id=student.id, exam_type=et.name, student_class=student.student_class).first()
            if not mark_obj:
                marks = random.randint(40, 95)
                db.session.add(model(student_id=student.id, student_class=student.student_class, exam_type=et.name, marks=marks))
    db.session.commit()
    flash('Demo marks added for all exams and subjects!')
    return redirect(url_for('student_dashboard'))

@app.route('/regenerate-tip/<int:student_id>', methods=['POST'])
def regenerate_tip(student_id):
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    student = Student.query.get(student_id)
    exam_type = request.form.get('exam_type')
    if not student or not exam_type:
        flash('Student or exam type not found')
        return redirect(url_for('admin_dashboard'))
    # Get marks_dict for this student and exam_type
    _, _, _, _, marks_dict = calculate_total_and_rank(student, exam_type)
    tip = regenerate_ai_tip(student.id, student.student_class, exam_type, marks_dict)
    flash('AI tip regenerated!')
    return redirect(url_for('admin_view_students'))

@app.route('/student/view-fees')
def student_view_fees():
    classes = db.session.query(TotalFee.student_class).distinct().all()
    selected_class = request.args.get('class')
    fee = None
    if selected_class:
        fee = TotalFee.query.filter_by(student_class=selected_class).first()
    return render_template('student_view_fees.html', classes=[c[0] for c in classes], selected_class=selected_class, fee=fee)

@app.route('/admin/delete-student/<int:student_id>', methods=['POST'])
def admin_delete_student(student_id):
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    try:
        student = Student.query.get_or_404(student_id)
        student_name = student.name
        student_roll_no = student.roll_no

        # Delete related YearlyFees records
        YearlyFees.query.filter_by(student_id=student.id).delete()
        # Delete related FeeStatus records
        FeeStatus.query.filter_by(student_id=student.id).delete()
        # Delete related Promotion records
        Promotion.query.filter_by(student_id=student.id).delete()
        # Delete related attendance records
        StudentAttendance.query.filter_by(student_id=student.id).delete()
        # Delete related marks (for all subject tables)
        from sqlalchemy import inspect, text
        inspector = inspect(db.engine)
        subject_tables = [t for t in inspector.get_table_names() if t.endswith('_marks')]
        for table_name in subject_tables:
            try:
                stmt = text(f"DELETE FROM {table_name} WHERE student_id = :student_id")
                db.session.execute(stmt, {"student_id": str(student.id)})
            except Exception as table_err:
                db.session.rollback()
                flash(f"Error deleting student: Could not delete from table {table_name}: {table_err}", 'danger')
                return redirect(url_for('admin_view_students'))
        # Delete AI tips
        AiTip.query.filter_by(student_id=student.id).delete()
        # Finally delete the student
        db.session.delete(student)
        db.session.commit()
        flash(f'Student "{student_name}" (Roll: {student_roll_no}) deleted successfully! All related records have been removed.', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'Error deleting student: {str(e)}', 'danger')
    return redirect(url_for('admin_view_students'))

@app.route('/admin/delete-teacher/<int:teacher_id>', methods=['POST'])
def admin_delete_teacher(teacher_id):
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    try:
        teacher = Teacher.query.get_or_404(teacher_id)
        ClassCoordinator.query.filter_by(teacher_id=teacher.id).delete()
        ClassSubject.query.filter_by(teacher_id=teacher.id).delete()
        db.session.delete(teacher)
        db.session.commit()
        flash('Teacher deleted successfully!', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'Error deleting teacher: {str(e)}', 'danger')
    return redirect(url_for('admin_view_teachers'))

@app.route('/admin/delete-exam-type/<int:exam_type_id>', methods=['POST'])
def admin_delete_exam_type(exam_type_id):
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    exam_type = ExamType.query.get_or_404(exam_type_id)
    # Delete related marks for all subjects
    for subj in get_all_subjects():
        subj['model'].query.filter_by(exam_type=exam_type.name).delete()
    # Delete AI tips for this exam type
    AiTip.query.filter_by(exam_type=exam_type.name).delete()
    db.session.delete(exam_type)
    db.session.commit()
    flash('Exam type deleted successfully!')
    return redirect(url_for('admin_view_exam_types'))

@app.route('/admin/add-subject', methods=['GET', 'POST'])
def add_subject():
    if 'user' not in session or session['user'] != 'admin':
        return redirect(url_for('admin_login'))

    if request.method == 'POST':
        subject_name = request.form['subject_name'].strip()
        if subject_name:
            # Always normalize subject name for table
            normalized_name = normalize_subject_name(subject_name)
            table_name = f"{normalized_name}_marks"
            print(f"[ADD SUBJECT] Normalized table name: {table_name}")
            inspector = inspect(db.engine)
            table_exists = inspector.has_table(table_name)
            print(f"[ADD SUBJECT] Table '{table_name}' exists: {table_exists}")
            existing_subject = Subject.query.filter(
                func.lower(Subject.name) == func.lower(subject_name)
            ).first()
            if existing_subject:
                flash(f'Subject "{subject_name}" already exists! Please choose a different name.', 'error')
                return redirect(url_for('add_subject'))
            try:
                # Create new subject in the subjects table
                new_subject = Subject(name=subject_name)
                db.session.add(new_subject)
                db.session.flush()  # Get the ID without committing

                # Check if the normalized table already exists
                inspector = inspect(db.engine)
                if not inspector.has_table(table_name):
                    # Create the model and table
                    model = create_subject_model(subject_name, table_name)
                    if model:
                        model.__table__.create(db.engine, checkfirst=True)
                    else:
                        db.session.rollback()
                        flash('Error creating subject marks table!', 'error')
                        return redirect(url_for('add_subject'))
                # If table exists, just proceed

                db.session.commit()
                flash(f'Subject "{subject_name}" and its marks table created/used successfully!', 'success')
                return redirect(url_for('add_subject'))
            except Exception as e:
                import traceback
                print(f"[ADD SUBJECT] ERROR: {e}")
                print(f"[ADD SUBJECT] TRACEBACK: {traceback.format_exc()}")
                db.session.rollback()
                flash(f'Error creating subject: {str(e)}', 'error')
        else:
            flash('Subject name is required!', 'error')

    # Get all existing subjects for display
    existing_subjects = Subject.query.order_by(Subject.name).all()
    return render_template('add_subject.html', subjects=existing_subjects)

@app.route('/admin/export-students')
def export_students():
    if 'user' not in session or session['user'] != 'admin':
        return redirect(url_for('admin_login'))
    
    try:
        # Get all students
        students = Student.query.all()
        
        # Create CSV content
        output = io.StringIO()
        writer = csv.writer(output)
        
        # Write header
        writer.writerow(['roll_no', 'name', 'student_class', 'password', 'current_class', 'status'])
        
        # Write student data
        for student in students:
            writer.writerow([
                student.roll_no,
                student.name,
                student.student_class,
                student.password,
                student.current_class or '',
                student.status
            ])
        
        file_content = output.getvalue()
        
        # Log the export
        log_export(
            filename='students_export.csv',
            file_type='csv',
            export_type='students',
            user_type='admin',
            user_id=None,
            file_size=len(file_content.encode('utf-8'))
        )
        
        # Create response
        response = Response(file_content, mimetype='text/csv')
        response.headers['Content-Disposition'] = 'attachment; filename=students_export.csv'
        
        # Add success message to session for popup
        session['export_success'] = {
            'message': 'Students exported successfully!',
            'filename': 'students_export.csv',
            'file_size': f"{len(file_content.encode('utf-8'))} bytes",
            'record_count': len(students)
        }
        
        return response
        
    except Exception as e:
        # Log failed export
        log_export(
            filename='students_export.csv',
            file_type='csv',
            export_type='students',
            user_type='admin',
            user_id=None,
            status='failed',
            error_message=str(e)
        )
        flash(f'Error exporting students: {str(e)}', 'error')
        return redirect(url_for('import_students'))

@app.route('/test-subjects')
def test_subjects():
    """Test route to verify subject model creation"""
    try:
        subjects = get_all_subjects()
        return {
            'status': 'success',
            'subjects': [s['name'] for s in subjects],
            'dynamic_models': list(_dynamic_models.keys())
        }
    except Exception as e:
        return {
            'status': 'error',
            'error': str(e)
        }

@app.route('/test-excel')
def test_excel():
    """Test route to check Excel functionality"""
    try:
        if not EXCEL_SUPPORT:
            return {
                'status': 'error',
                'message': 'Excel support not available',
                'excel_support': EXCEL_SUPPORT,
                'openpyxl_support': OPENPYXL_SUPPORT
            }
        
        # Test creating a simple Excel file
        data = {'test': ['value1', 'value2']}
        df = pd.DataFrame(data)
        
        output = io.BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Test', index=False)
        
        output.seek(0)
        
        return {
            'status': 'success',
            'message': 'Excel creation successful',
            'excel_support': EXCEL_SUPPORT,
            'openpyxl_support': OPENPYXL_SUPPORT,
            'file_size': len(output.getvalue())
        }
        
    except Exception as e:
        return {
            'status': 'error',
            'message': f'Excel test failed: {str(e)}',
            'excel_support': EXCEL_SUPPORT,
            'openpyxl_support': OPENPYXL_SUPPORT
        }

@app.route('/debug-excel')
def debug_excel():
    """Debug route to check Excel functionality"""
    if 'user' not in session or session['user'] != 'admin':
        return redirect(url_for('admin_login'))
    
    debug_info = {
        'excel_support': EXCEL_SUPPORT,
        'openpyxl_support': OPENPYXL_SUPPORT,
        'pandas_available': False,
        'openpyxl_available': False,
        'xlsxwriter_available': False,
        'errors': []
    }
    
    # Check pandas
    try:
        import pandas as pd
        debug_info['pandas_available'] = True
        debug_info['pandas_version'] = pd.__version__
    except ImportError as e:
        debug_info['errors'].append(f'pandas import error: {str(e)}')
    
    # Check openpyxl
    try:
        import openpyxl
        debug_info['openpyxl_available'] = True
        debug_info['openpyxl_version'] = openpyxl.__version__
    except ImportError as e:
        debug_info['errors'].append(f'openpyxl import error: {str(e)}')
    
    # Check xlsxwriter
    try:
        import xlsxwriter
        debug_info['xlsxwriter_available'] = True
        debug_info['xlsxwriter_version'] = xlsxwriter.__version__
    except ImportError as e:
        debug_info['errors'].append(f'xlsxwriter import error: {str(e)}')
    
    # Test Excel creation
    try:
        if debug_info['pandas_available'] and debug_info['openpyxl_available']:
            # Test pandas + openpyxl
            data = {'test': ['value']}
            df = pd.DataFrame(data)
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name='Test', index=False)
            debug_info['pandas_openpyxl_test'] = 'SUCCESS'
        else:
            debug_info['pandas_openpyxl_test'] = 'SKIPPED - missing dependencies'
    except Exception as e:
        debug_info['pandas_openpyxl_test'] = f'FAILED: {str(e)}'
    
    try:
        if debug_info['openpyxl_available']:
            # Test openpyxl directly
            from openpyxl import Workbook
            wb = Workbook()
            ws = wb.active
            ws['A1'] = 'test'
            output = io.BytesIO()
            wb.save(output)
            debug_info['openpyxl_direct_test'] = 'SUCCESS'
        else:
            debug_info['openpyxl_direct_test'] = 'SKIPPED - openpyxl not available'
    except Exception as e:
        debug_info['openpyxl_direct_test'] = f'FAILED: {str(e)}'
    
    return debug_info

@app.route('/admin/export-students-excel')
def export_students_excel():
    if 'user' not in session or session['user'] != 'admin':
        return redirect(url_for('admin_login'))
    
    if not EXCEL_SUPPORT:
        flash('Excel support not available. Please install pandas: pip install pandas openpyxl', 'error')
        return redirect(url_for('import_students'))
    
    try:
        # Get all students
        students = Student.query.all()
        
        # Prepare data for DataFrame
        data = []
        for student in students:
            data.append({
                'roll_no': student.roll_no,
                'name': student.name,
                'student_class': student.student_class,
                'password': student.password,
                'current_class': student.current_class or '',
                'status': student.status
            })
        
        # Create DataFrame
        df = pd.DataFrame(data)
        
        # Create Excel file in memory
        output = io.BytesIO()
        
        # Try with openpyxl first, fallback to xlsxwriter if needed
        try:
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                df.to_excel(writer, sheet_name='Students', index=False)
        except Exception as openpyxl_error:
            # Fallback to xlsxwriter if openpyxl fails
            try:
                with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                    df.to_excel(writer, sheet_name='Students', index=False)
            except Exception as xlsxwriter_error:
                # If both fail, create a CSV instead
                flash(f'Excel export failed. Downloading CSV instead. Error: {str(openpyxl_error)}', 'warning')
                return export_students()
        
        output.seek(0)
        file_content = output.getvalue()
        
        # Log the export
        log_export(
            filename='students_export.xlsx',
            file_type='excel',
            export_type='students',
            user_type='admin',
            user_id=None,
            file_size=len(file_content)
        )
        
        # Create response
        response = Response(file_content, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        response.headers['Content-Disposition'] = 'attachment; filename=students_export.xlsx'
        
        # Add success message to session for popup
        session['export_success'] = {
            'message': 'Students exported to Excel successfully!',
            'filename': 'students_export.xlsx',
            'file_size': f"{len(file_content)} bytes",
            'record_count': len(students)
        }
        
        return response
        
    except Exception as e:
        # Log failed export
        log_export(
            filename='students_export.xlsx',
            file_type='excel',
            export_type='students',
            user_type='admin',
            user_id=None,
            status='failed',
            error_message=str(e)
        )
        # If any error occurs, fallback to CSV export
        flash(f'Error exporting students to Excel: {str(e)}. Downloading CSV instead.', 'warning')
        return export_students()

@app.route('/admin/export-history')
def export_history():
    if 'user' not in session or session['user'] != 'admin':
        return redirect(url_for('admin_login'))
    
    try:
        # Get export history, ordered by most recent first
        exports = ExportHistory.query.order_by(ExportHistory.export_date.desc()).limit(100).all()
        
        # Group exports by date
        exports_by_date = {}
        for export in exports:
            date_str = export.export_date.strftime('%Y-%m-%d')
            if date_str not in exports_by_date:
                exports_by_date[date_str] = []
            exports_by_date[date_str].append(export)
        
        return render_template('export_history.html', exports_by_date=exports_by_date)
        
    except Exception as e:
        flash(f'Error loading export history: {str(e)}', 'error')
        return redirect(url_for('admin_dashboard'))

@app.route('/admin/clear-export-success', methods=['POST'])
def clear_export_success():
    """Clear export success message from session"""
    if 'user' not in session or session['user'] != 'admin':
        return {'status': 'error', 'message': 'Unauthorized'}, 401
    
    session.pop('export_success', None)
    return {'status': 'success'}

@app.route('/admin/update-student-ids')
def update_student_ids():
    """Update existing students with student IDs and create yearly fee records"""
    if 'user' not in session or session['user'] != 'admin':
        return redirect(url_for('admin_login'))
    
    try:
        # First, check if student_id column exists
        inspector = inspect(db.engine)
        student_columns = [col['name'] for col in inspector.get_columns('student')]
        
        if 'student_id' not in student_columns:
            flash('Student ID column does not exist in the database. Please run database migrations first.', 'error')
            return redirect(url_for('admin_dashboard'))
        
        # Get all students
        all_students = Student.query.all()
        
        if not all_students:
            flash('No students found in the database.', 'info')
            return redirect(url_for('admin_dashboard'))
        
        updated_count = 0
        for student in all_students:
            # Check if student already has a student_id
            if not student.student_id or student.student_id == '':
                # Generate student ID
                student.student_id = generate_student_id()
                student.current_class = student.student_class
                
                # Create yearly fee record if it doesn't exist
                current_year = get_current_academic_year()
                existing_yearly_fee = YearlyFees.query.filter_by(
                    student_id=student.id, 
                    academic_year=current_year
                ).first()
                
                if not existing_yearly_fee:
                    # Get class fee
                    class_fee = TotalFee.query.filter_by(student_class=student.student_class).first()
                    total_fee = class_fee.total_fee if class_fee else 0
                    
                    # Get existing fee status for paid amount
                    fee_status = FeeStatus.query.filter_by(student_id=student.id).first()
                    paid_fee = fee_status.paid_fee if fee_status else 0
                    due_fee = max(0, total_fee - paid_fee)
                    payment_status = 'Paid' if due_fee == 0 else ('Partial' if paid_fee > 0 else 'Unpaid')
                    
                    yearly_fee = YearlyFees(
                        student_id=student.id,
                        academic_year=current_year,
                        total_fee=total_fee,
                        paid_fee=paid_fee,
                        due_fee=due_fee,
                        payment_status=payment_status
                    )
                    db.session.add(yearly_fee)
                
                updated_count += 1
        
        if updated_count > 0:
            db.session.commit()
            flash(f'Successfully updated {updated_count} students with Student IDs and yearly fee records!', 'success')
        else:
            flash('All students already have Student IDs assigned.', 'info')
        
    except Exception as e:
        db.session.rollback()
        flash(f'Error updating students: {str(e)}', 'error')
        print(f"Error in update_student_ids: {e}")
        import traceback
        traceback.print_exc()
    
    return redirect(url_for('admin_dashboard'))

# --- New: View Student Credentials Page ---
@app.route('/admin/view-student-credentials')
def view_student_credentials():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    selected_class = request.args.get('class')
    classes = db.session.query(Student.student_class).distinct().all()
    if selected_class:
        students = Student.query.filter_by(student_class=selected_class).all()
    else:
        students = Student.query.all()
    return render_template('view_student_credentials.html', students=students, classes=[c[0] for c in classes], selected_class=selected_class)

@app.route('/admin/download-student-credentials')
def download_student_credentials():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    selected_class = request.args.get('class')
    if selected_class:
        students = Student.query.filter_by(student_class=selected_class).all()
    else:
        students = Student.query.all()
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(['student_id', 'name', 'roll_no', 'class', 'password'])
    for s in students:
        writer.writerow([s.student_id, s.name, s.roll_no, s.student_class, s.password])
    output.seek(0)
    return Response(output.getvalue(), mimetype='text/csv', headers={"Content-Disposition": "attachment;filename=student_credentials.csv"})

@app.route('/teacher/delete-subject/<subject_name>', methods=['POST'])
def delete_teacher_subject(subject_name):
    if session.get('user') != 'teacher':
        return redirect(url_for('teacher_login'))
    teacher = Teacher.query.get(session['teacher_id'])
    subjects = [s.strip() for s in teacher.subject.split(',') if s.strip()]
    if subject_name in subjects:
        subjects.remove(subject_name)
        teacher.subject = ','.join(subjects)
        db.session.commit()
        flash(f'Subject "{subject_name}" removed from your assignments.', 'success')
    else:
        flash(f'Subject "{subject_name}" not found in your assignments.', 'danger')
    return redirect(url_for('teacher_dashboard'))

@app.route('/admin/delete-teacher-subject/<int:teacher_id>/<subject_name>', methods=['POST'])
def admin_delete_teacher_subject(teacher_id, subject_name):
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    teacher = Teacher.query.get(teacher_id)
    if not teacher:
        flash('Teacher not found.', 'danger')
        return redirect(url_for('admin_view_teachers'))
    subjects = [s.strip() for s in teacher.subject.split(',') if s.strip()]
    if subject_name in subjects:
        subjects.remove(subject_name)
        teacher.subject = ','.join(subjects)
        db.session.commit()
        flash(f'Subject "{subject_name}" removed from teacher {teacher.name}.', 'success')
    else:
        flash(f'Subject "{subject_name}" not found for this teacher.', 'danger')
    return redirect(url_for('admin_view_teachers'))

@app.route('/admin/delete-subject/<int:subject_id>', methods=['POST'])
def admin_delete_subject(subject_id):
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    subject = Subject.query.get(subject_id)
    if not subject:
        flash('Subject not found.', 'danger')
        return redirect(url_for('add_subject'))
    # Drop the subject's marks table if it exists
    from sqlalchemy import inspect, text
    normalized_name = normalize_subject_name(subject.name)
    table_name = f"{normalized_name}_marks"
    inspector = inspect(db.engine)
    if inspector.has_table(table_name):
        try:
            with db.engine.connect() as connection:
                connection.execute(text(f'DROP TABLE IF EXISTS {table_name}'))
                connection.commit()
        except Exception as e:
            flash(f'Error dropping marks table for subject: {str(e)}', 'danger')
            return redirect(url_for('add_subject'))
    db.session.delete(subject)
    db.session.commit()
    flash(f'Subject "{subject.name}" and its marks table deleted successfully.', 'success')
    return redirect(url_for('add_subject'))

# ----------------------
# File Upload Routes
# ----------------------

@app.route('/admin/upload-students', methods=['GET', 'POST'])
def upload_students():
    """Handle bulk student upload via CSV/Excel"""
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    
    # Get any existing page messages
    page_messages = get_page_messages('upload_students', clear=False)
    
    if request.method == 'GET':
        # Fetch all unique class names from the Student table
        all_classes = [c[0] for c in db.session.query(Student.student_class).distinct().order_by(Student.student_class).all()]
        return render_template('upload_students.html', all_classes=all_classes, page_messages=page_messages)
    
    if 'file' not in request.files:
        flash_page_message('No file selected', 'error', 'upload_students')
        return render_template('upload_students.html', page_messages=get_page_messages('upload_students'))
    
    file = request.files['file']
    if file.filename == '':
        flash_page_message('No file selected', 'error', 'upload_students')
        return render_template('upload_students.html', page_messages=get_page_messages('upload_students'))
    
    try:
        # Validate file
        if not FileUtils.allowed_file(file.filename):
            flash_page_message('Invalid file type. Please upload CSV or Excel files only.', 'error', 'upload_students')
            return render_template('upload_students.html', page_messages=get_page_messages('upload_students'))
        
        # Get form data
        default_class = request.form.get('default_class')
        custom_class = request.form.get('custom_class_input')
        if default_class == 'custom' and custom_class:
            default_class = custom_class.strip()
        generate_passwords = request.form.get('generate_passwords') == 'on'
        
        # Create temporary file
        temp_file_path, temp_dir = FileUtils.create_temp_file()
        
        try:
            # Save uploaded file
            file.save(temp_file_path)
            
            # Parse file based on type
            file_extension = file.filename.rsplit('.', 1)[1].lower()
            
            if file_extension == 'csv':
                success, data, errors = CSVUtils.parse_csv_file(temp_file_path)
            else:  # Excel files
                success, data, errors = ExcelUtils.parse_excel_file(temp_file_path)
            
            if not success:
                # Use page-specific messages for validation errors
                for error in errors:
                    flash_page_message(error, 'error', 'upload_students')
                return render_template('upload_students.html', page_messages=get_page_messages('upload_students'))
            
            # Process students
            results = {
                'success_count': 0,
                'error_count': 0,
                'errors': [],
                'success_students': []
            }
            
            for row in data:
                try:
                    # Apply default class if specified
                    if default_class:
                        row['student_class'] = default_class
                    
                    # Set default password "student123" if no password provided or if generate_passwords is not checked
                    if not row.get('password') or not generate_passwords:
                        row['password'] = 'student123'
                    elif generate_passwords:
                        # Generate random password if requested
                        import secrets
                        import string
                        alphabet = string.ascii_letters + string.digits
                        row['password'] = ''.join(secrets.choice(alphabet) for _ in range(8))
                    
                    # Validate student data
                    is_valid, validation_errors = ValidationUtils.validate_student_data(row)
                    if not is_valid:
                        results['error_count'] += 1
                        results['errors'].append(f"Row {data.index(row) + 2}: {', '.join(validation_errors)}")
                        continue
                    
                    # Check for duplicate roll number
                    if Student.query.filter_by(roll_no=row['roll_no']).first():
                        results['error_count'] += 1
                        results['errors'].append(f"Row {data.index(row) + 2}: Roll number '{row['roll_no']}' already exists")
                        continue
                    
                    # Generate unique student ID
                    student_id = generate_student_id()
                    
                    # Hash password
                    hashed_password = SecurityUtils.hash_password(row['password'])
                    
                    # Process DOB if provided
                    dob = None
                    if row.get('dob'):
                        try:
                            dob = datetime.strptime(row['dob'], '%Y-%m-%d').date()
                        except ValueError:
                            results['error_count'] += 1
                            results['errors'].append(f"Row {data.index(row) + 2}: Invalid date format for DOB. Use YYYY-MM-DD")
                            continue
                    
                    # Process stream for class 11/12
                    stream = row.get('stream', '').strip() or None
                    class_str = str(row['student_class']).upper()
                    if class_str.startswith('11') or class_str.startswith('12'):
                        if not stream:
                            results['error_count'] += 1
                            results['errors'].append(f"Row {data.index(row) + 2}: Stream is required for Class 11 and 12 students")
                            continue
                    else:
                        stream = None  # Ignore stream for lower classes
                    
                    # Create student
                    student = Student(
                        student_id=student_id,
                        name=row['name'],
                        roll_no=row['roll_no'],
                        student_class=row['student_class'],
                        password=hashed_password,
                        current_class=row['student_class'],
                        dob=dob,
                        stream=stream
                    )
                    
                    db.session.add(student)
                    db.session.flush()  # Get the student ID
                    
                    # Create yearly fee record
                    yearly_fee = get_or_create_yearly_fee(student.id)
                    
                    # Create legacy fee status
                    total_fee_obj = TotalFee.query.filter_by(student_class=row['student_class']).first()
                    total_fee = total_fee_obj.total_fee if total_fee_obj else 0
                    fee_status = FeeStatus(
                        student_id=student.id,
                        total_fee=total_fee,
                        paid_fee=0,
                        due_fee=total_fee,
                        payment_status='Unpaid'
                    )
                    db.session.add(fee_status)
                    
                    results['success_count'] += 1
                    results['success_students'].append({
                        'name': student.name,
                        'student_id': student.student_id,
                        'roll_no': student.roll_no,
                        'student_class': student.student_class
                    })
                    
                except Exception as e:
                    results['error_count'] += 1
                    results['errors'].append(f"Row {data.index(row) + 2}: {str(e)}")
                    continue
            
            # Commit all successful additions
            if results['success_count'] > 0:
                db.session.commit()
                flash_page_message(f'Successfully uploaded {results["success_count"]} students!', 'success', 'upload_students')
                
                # Log the activity
                log_activity(
                    action="bulk_upload_students",
                    user_type="admin",
                    details=f"Uploaded {results['success_count']} students from {file.filename}"
                )
            
            if results['error_count'] > 0:
                flash_page_message(f'{results["error_count"]} students had errors during upload.', 'warning', 'upload_students')
            
            return render_template('upload_students.html', results=results, page_messages=get_page_messages('upload_students'))
            
        finally:
            # Clean up temporary files
            FileUtils.cleanup_temp_files(temp_file_path, temp_dir)
    
    except Exception as e:
        flash_page_message(f'Error processing file: {str(e)}', 'error', 'upload_students')
        return render_template('upload_students.html', page_messages=get_page_messages('upload_students'))

@app.route('/admin/download-template')
def download_template():
    """Download CSV template for student upload"""
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    try:
        # Add stream to columns
        columns = ['name', 'roll_no', 'student_class', 'dob', 'stream', 'password']
        template_content = CSVUtils.create_csv_template(columns)

        # Add sample data with stream
        sample_data = [
            ['John Doe', '12345', '11A', '2007-08-14', 'Mathematics', 'student123'],
            ['Jane Smith', '12346', '12B', '2006-05-20', 'Biology', 'student123'],
            ['Bob Wilson', '12347', '10A', '2008-01-10', '', 'student123']
        ]

        # Create full template with sample data
        output = io.StringIO()
        output.write(template_content)
        writer = csv.writer(output)
        for row in sample_data:
            writer.writerow(row)
        output.seek(0)

        # Log the download
        log_export(
            filename='student_upload_template.csv',
            file_type='csv',
            export_type='template',
            user_type='admin',
            user_id=None,
            file_size=len(output.getvalue())
        )

        # Create response
        response = Response(output.getvalue(), mimetype='text/csv')
        response.headers['Content-Disposition'] = 'attachment; filename=student_upload_template.csv'

        # Add success message to session for upload page
        flash_page_message('Template downloaded successfully! You can now fill it with student data and upload.', 'success', 'upload_students')
        
        return response
        
    except Exception as e:
        flash_page_message(f'Error creating template: {str(e)}', 'error', 'upload_students')
        return redirect(url_for('upload_students'))

@app.route('/admin/demo-page-messages', methods=['GET', 'POST'])
def demo_page_messages():
    """Demo route to show page-specific message functionality"""
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    
    if request.method == 'POST':
        action = request.form.get('action')
        
        if action == 'add_success':
            flash_page_message('This is a test success message!', 'success', 'demo_page_messages')
        elif action == 'add_warning':
            flash_page_message('This is a test warning message!', 'warning', 'demo_page_messages')
        elif action == 'add_error':
            flash_page_message('This is a test error message!', 'error', 'demo_page_messages')
        elif action == 'clear':
            clear_page_messages('demo_page_messages')
    
    # Get messages for this page
    page_messages = get_page_messages('demo_page_messages')
    
    return render_template('demo_page_messages.html', page_messages=page_messages)

@app.route('/admin/debug-class-12')
def debug_class_12():
    """Debug route to check Class 12 student filtering"""
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    
    # Get all students
    all_students = Student.query.all()
    
    # Analyze class data
    class_analysis = {
        'total_students': len(all_students),
        'active_students': 0,
        'class_12_students': 0,
        'all_classes': set(),
        'class_12_variations': [],
        'active_class_12_students': [],
        'query_results': []
    }
    
    for student in all_students:
        # Count active students
        if student.status == 'active':
            class_analysis['active_students'] += 1
        
        # Collect all class values
        if student.student_class:
            class_analysis['all_classes'].add(student.student_class)
        if student.current_class:
            class_analysis['all_classes'].add(student.current_class)
        
        # Check for Class 12 using utility function
        is_class_12_student = is_class_12(student.student_class) or is_class_12(student.current_class)
        class_12_reason = []
        
        if is_class_12(student.student_class):
            class_12_reason.append(f"student_class='{student.student_class}'")
        
        if is_class_12(student.current_class):
            class_12_reason.append(f"current_class='{student.current_class}'")
        
        if is_class_12_student:
            class_analysis['class_12_students'] += 1
            if student.status == 'active':
                class_analysis['active_class_12_students'].append({
                    'id': student.id,
                    'name': student.name,
                    'student_class': student.student_class,
                    'current_class': student.current_class,
                    'status': student.status,
                    'reason': ', '.join(class_12_reason)
                })
    
    # Find Class 12 variations using utility function
    class_analysis['class_12_variations'] = [
        cls for cls in class_analysis['all_classes'] 
        if is_class_12(cls)
    ]
    
    # Test the actual query using direct query instead of utility function
    query_students = Student.query.filter(
        db.or_(
            # Check student_class field for Class 12
            db.or_(
                Student.student_class.ilike('Class 12%'),
                Student.student_class.ilike('12%'),
                Student.student_class == '12',
                Student.student_class == 'Class 12'
            ),
            # Check current_class field for Class 12
            db.or_(
                Student.current_class.ilike('Class 12%'),
                Student.current_class.ilike('12%'),
                Student.current_class == '12',
                Student.current_class == 'Class 12'
            )
        ),
        Student.status == 'active'
    ).all()
    
    for student in query_students:
        class_analysis['query_results'].append({
            'id': student.id,
            'name': student.name,
            'student_class': student.student_class,
            'current_class': student.current_class,
            'status': student.status
        })
    
    return render_template('debug_class_12.html', analysis=class_analysis)

def get_class_subject_count(student_class):
    """
    Determine the number of subjects for a given class.
    Classes 1-10: 6 subjects
    Classes 11-12: 5 subjects
    """
    try:
        # Extract class number from class name (e.g., "10A" -> 10, "Class 12" -> 12)
        import re
        match = re.search(r'(\d+)', str(student_class))
        if match:
            class_num = int(match.group(1))
            if class_num >= 11:
                return 5  # Classes 11-12 have 5 subjects
            else:
                return 6  # Classes 1-10 have 6 subjects
        else:
            # Fallback: if no number found, assume 6 subjects
            return 6
    except Exception as e:
        print(f"Error determining subject count for class '{student_class}': {e}")
        return 6  # Default fallback

def get_exam_max_marks(exam_type, subject_count):
    """
    Get maximum possible marks for an exam type.
    Monthly: 10 marks per subject
    Final: 100 marks per subject
    """
    if exam_type.lower() == 'monthly':
        return subject_count * 10
    else:
        return subject_count * 100

def calculate_student_percentage(student, exam_type, month=None, week=None):
    """
    Calculate student's percentage for a specific exam type.
    Only include relevant subjects for the student's stream/class.
    """
    try:
        # Determine relevant subjects for this student
        class_str = str(student.student_class).upper()
        if (class_str.startswith('11') or class_str.startswith('12')) and getattr(student, 'stream', None):
            relevant_subjects = get_subjects_by_stream(student.stream)
        else:
            relevant_subjects = get_subjects_for_class(student.student_class)
        # Normalize all subject names to title case
        filtered_subjects = [s.title() for s in relevant_subjects]
        all_subjects = get_all_subjects()
        subject_model_map = {subj['name'].title(): subj['model'] for subj in all_subjects if subj['model']}
        marks_dict = {}
        total_marks = 0
        missing_subjects = []
        for subj_name in filtered_subjects:
            model = subject_model_map.get(subj_name)
            if not model:
                marks_dict[subj_name] = 0
                missing_subjects.append(subj_name)
                continue
            try:
                query = model.query.filter_by(student_id=str(student.id), exam_type=exam_type, student_class=student.student_class)
                if exam_type and exam_type.lower() == 'monthly' and month:
                    query = query.filter_by(month=month)
                elif exam_type and exam_type.lower() == 'weekly' and week:
                    query = query.filter_by(month=week)
                mark_obj = query.first()
                if mark_obj:
                    marks_dict[subj_name] = mark_obj.marks
                    total_marks += mark_obj.marks
                else:
                    marks_dict[subj_name] = 0
                    missing_subjects.append(subj_name)
            except Exception as subject_error:
                print(f"WARNING: Error querying marks for subject '{subj_name}': {subject_error}")
                marks_dict[subj_name] = 0
                missing_subjects.append(subj_name)
        subject_count = len(filtered_subjects)
        # Calculate max_marks and percent based on exam type
        if exam_type and exam_type.lower() == 'monthly':
            max_marks = subject_count * 10
        else:
            max_marks = subject_count * 100
        percentage = (total_marks / max_marks * 100) if max_marks > 0 else 0
        return {
            'percentage': round(percentage, 2),
            'total_marks': total_marks,
            'max_marks': max_marks,
            'subject_count': subject_count,
            'marks_dict': marks_dict,
            'missing_subjects': missing_subjects,
            'error': None
        }
    except Exception as e:
        error_msg = f"Error calculating percentage for student {student.name} ({student.student_class}): {str(e)}"
        print(f"ERROR: {error_msg}")
        import traceback
        print(f"TRACEBACK: {traceback.format_exc()}")
        return {
            'percentage': 0,
            'total_marks': 0,
            'max_marks': 0,
            'subject_count': 0,
            'marks_dict': {},
            'missing_subjects': [],
            'error': error_msg
        }

def calculate_class_percentages(student_class, exam_type, month=None, week=None):
    """
    Calculate percentages for all students in a class for a specific exam type.
    
    Returns:
        list: List of dicts with student percentage data
    """
    try:
        students = Student.query.filter_by(student_class=student_class, status='active').all()
        results = []
        
        for student in students:
            percentage_data = calculate_student_percentage(student, exam_type, month, week)
            results.append({
                'student': student,
                'percentage': percentage_data['percentage'],
                'total_marks': percentage_data['total_marks'],
                'max_marks': percentage_data['max_marks'],
                'subject_count': percentage_data['subject_count'],
                'marks_dict': percentage_data['marks_dict'],
                'missing_subjects': percentage_data['missing_subjects'],
                'error': percentage_data['error']
            })
        
        # Sort by percentage (highest first)
        results.sort(key=lambda x: x['percentage'], reverse=True)
        
        return results
        
    except Exception as e:
        error_msg = f"Error calculating class percentages for {student_class}: {str(e)}"
        print(f"ERROR: {error_msg}")
        import traceback
        print(f"TRACEBACK: {traceback.format_exc()}")
        return []

def get_student_progress_summary(student, exam_types=None):
    """
    Get a comprehensive progress summary for a student across all exam types.
    Only include relevant subjects for the student's stream/class.
    """
    try:
        if exam_types is None:
            exam_types = [et.name for et in ExamType.query.all()]
        # Use stream/class-aware subject count
        class_str = str(student.student_class).upper()
        if (class_str.startswith('11') or class_str.startswith('12')) and getattr(student, 'stream', None):
            relevant_subjects = get_subjects_by_stream(student.stream)
        else:
            relevant_subjects = get_subjects_for_class(student.student_class)
        subject_count = len(relevant_subjects)
        progress_summary = {
            'student': student,
            'subject_count': subject_count,
            'exam_results': {},
            'overall_average': 0,
            'best_exam': None,
            'needs_improvement': [],
            'monthly_performance': []  # Add this
        }
        total_percentage = 0
        exam_count = 0
        best_percentage = 0
        # Exam-wise results
        for exam_type in exam_types:
            percentage_data = calculate_student_percentage(student, exam_type)
            # Only keep relevant subjects in marks_dict
            marks_dict = {k: v for k, v in percentage_data['marks_dict'].items() if k in relevant_subjects}
            progress_summary['exam_results'][exam_type] = {
                'percentage': percentage_data['percentage'],
                'total_marks': percentage_data['total_marks'],
                'max_marks': percentage_data['max_marks'],
                'marks_dict': marks_dict,
                'missing_subjects': [s for s in percentage_data['missing_subjects'] if s in relevant_subjects],
                'error': percentage_data['error']
            }
            if percentage_data['error'] is None:
                total_percentage += percentage_data['percentage']
                exam_count += 1
                if percentage_data['percentage'] > best_percentage:
                    best_percentage = percentage_data['percentage']
                    progress_summary['best_exam'] = exam_type
                if percentage_data['percentage'] < 60:
                    progress_summary['needs_improvement'].append(exam_type)
        if exam_count > 0:
            progress_summary['overall_average'] = round(total_percentage / exam_count, 2)
        # Monthly performance: only include months with all subject marks
        months = ['2025-01','2025-02','2025-03','2025-04','2025-05','2025-06','2025-07','2025-08','2025-09','2025-10','2025-11','2025-12']
        all_subjects = get_all_subjects()
        subject_model_map = {subj['name']: subj['model'] for subj in all_subjects if subj['model']}
        for month in months:
            marks_for_month = []
            all_present = True
            for subj in relevant_subjects:
                model = subject_model_map.get(subj)
                mark = None
                if model:
                    mark = model.query.filter_by(
                        student_id=student.id,
                        exam_type='Monthly',
                        student_class=student.student_class,
                        month=month
                    ).first()
                if mark and mark.marks is not None:
                    marks_for_month.append(mark.marks)
                else:
                    all_present = False
                    break
            if all_present:
                total = sum(marks_for_month)
                max_marks = len(relevant_subjects) * 10
                percent = (total / max_marks * 100) if max_marks > 0 else 0
                progress_summary['monthly_performance'].append({
                    'month': month,
                    'total': total,
                    'max_marks': max_marks,
                    'percent': percent
                })
        return progress_summary
    except Exception as e:
        error_msg = f"Error generating progress summary for student {student.name}: {str(e)}"
        print(f"ERROR: {error_msg}")
        import traceback
        print(f"TRACEBACK: {traceback.format_exc()}")
        return None

@app.route('/admin/class-percentages')
def class_percentages():
    """Admin route to view class-wise percentage analysis"""
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    
    classes = db.session.query(Student.student_class).distinct().all()
    # Sort classes by class number
    def class_sort_key(c):
        import re
        m = re.search(r'(\d+)', c[0])
        return int(m.group(1)) if m else 0
    classes = sorted(classes, key=class_sort_key)
    
    selected_class = request.args.get('class')
    selected_exam = request.args.get('exam_type')
    selected_month = request.args.get('month')
    selected_week = request.args.get('week')
    
    class_percentages_data = []
    if selected_class and selected_exam:
        class_percentages_data = calculate_class_percentages(
            selected_class, selected_exam, selected_month, selected_week
        )
    
    exam_types = ExamType.query.all()
    
    return render_template('class_percentages.html',
                         classes=[c[0] for c in classes],
                         selected_class=selected_class,
                         selected_exam=selected_exam,
                         selected_month=selected_month,
                         selected_week=selected_week,
                         exam_types=exam_types,
                         class_percentages=class_percentages_data)

@app.route('/admin/student-progress/<int:student_id>')
def student_progress_report(student_id):
    """Admin route to view detailed student progress report"""
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    
    student = Student.query.get_or_404(student_id)
    progress_summary = get_student_progress_summary(student)
    
    return render_template('student_progress_report.html',
                         student=student,
                         progress_summary=progress_summary)

@app.route('/student/progress-report')
def student_progress_report_view():
    """Student route to view their own progress report"""
    if session.get('user') != 'student':
        return redirect(url_for('student_login'))
    
    student = Student.query.get(session['student_id'])
    progress_summary = get_student_progress_summary(student)
    
    return render_template('student_progress_report.html',
                         student=student,
                         progress_summary=progress_summary)

@app.route('/admin/download-class-percentages')
def download_class_percentages():
    """Download class percentages as CSV"""
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    
    selected_class = request.args.get('class')
    selected_exam = request.args.get('exam_type')
    selected_month = request.args.get('month')
    selected_week = request.args.get('week')
    
    if not selected_class or not selected_exam:
        flash('Please select both class and exam type', 'error')
        return redirect(url_for('class_percentages'))
    
    class_percentages_data = calculate_class_percentages(
        selected_class, selected_exam, selected_month, selected_week
    )
    
    output = io.StringIO()
    writer = csv.writer(output)
    
    # Write header
    header = ['Rank', 'Student Name', 'Roll No', 'Total Marks', 'Max Marks', 'Percentage', 'Subject Count']
    if selected_month:
        header.append('Month')
    if selected_week:
        header.append('Week')
    writer.writerow(header)
    
    # Write data
    for idx, data in enumerate(class_percentages_data, 1):
        row = [
            idx,
            data['student'].name,
            data['student'].roll_no,
            data['total_marks'],
            data['max_marks'],
            f"{data['percentage']}%",
            data['subject_count']
        ]
        if selected_month:
            row.append(selected_month)
        if selected_week:
            row.append(selected_week)
        writer.writerow(row)
    
    output.seek(0)
    filename = f"{selected_class}_{selected_exam}_percentages.csv"
    if selected_month:
        filename = f"{selected_class}_{selected_exam}_{selected_month}_percentages.csv"
    elif selected_week:
        filename = f"{selected_class}_{selected_exam}_{selected_week}_percentages.csv"
    
    return Response(output.getvalue(), mimetype='text/csv', 
                   headers={"Content-Disposition": f"attachment;filename={filename}"})

@app.route('/attendance/mark', methods=['GET', 'POST'])
def mark_attendance():
    user = session.get('user')
    if user not in ['admin', 'teacher']:
        return redirect(url_for('home'))
    # Admin: can select any class. Teacher: only their assigned class.
    if user == 'admin':
        classes = [c[0] for c in db.session.query(Student.student_class).distinct().all()]
        selected_class = request.args.get('class') or request.form.get('class')
    else:
        teacher = Teacher.query.get(session['teacher_id'])
        coordinator = ClassCoordinator.query.filter_by(teacher_id=teacher.id).first()
        assigned_class = coordinator.class_name if coordinator else None
        classes = [assigned_class] if assigned_class else []
        selected_class = assigned_class
    selected_date = request.args.get('date') or request.form.get('date')
    selected_subject = request.args.get('subject') or request.form.get('subject')
    students = []
    attendance_dict = {}
    message = None
    if selected_class and selected_date:
        students = Student.query.filter_by(student_class=selected_class, status='active').all()
        if request.method == 'POST':
            for s in students:
                status = request.form.get(f'status_{s.id}')
                record = StudentAttendance.query.filter_by(student_id=s.id, student_class=selected_class, date=selected_date, subject=selected_subject).first()
                if record:
                    record.status = status
                else:
                    new_att = StudentAttendance(
                        student_id=s.id,
                        student_class=selected_class,
                        date=selected_date,
                        subject=selected_subject,
                        status=status
                    )
                    db.session.add(new_att)
            db.session.commit()
            message = 'Attendance saved successfully!'
            flash(message, 'success')
        for s in students:
            record = StudentAttendance.query.filter_by(student_id=s.id, student_class=selected_class, date=selected_date, subject=selected_subject).first()
            attendance_dict[s.id] = record.status if record else ''
    return render_template('mark_attendance.html',
        classes=classes,
        selected_class=selected_class,
        selected_date=selected_date,
        selected_subject=selected_subject,
        students=students,
        attendance_dict=attendance_dict,
        message=message,
        user=user
    )

@app.route('/attendance/summary/<int:student_id>')
def attendance_summary(student_id=None):
    user = session.get('user')
    # Allow student to view their own summary
    if user == 'student' and (not student_id or student_id != session.get('student_id')):
        student_id = session.get('student_id')
    elif user not in ['admin', 'teacher', 'student']:
        return redirect(url_for('home'))
    student = Student.query.get_or_404(student_id)
    # Get month/year from query params, default to current month
    year = int(request.args.get('year', date.today().year))
    month = int(request.args.get('month', date.today().month))
    days_in_month = calendar.monthrange(year, month)[1]
    # Get all attendance records for this student in this month
    records = StudentAttendance.query.filter_by(student_id=student.id, student_class=student.student_class).filter(
        StudentAttendance.date >= date(year, month, 1),
        StudentAttendance.date <= date(year, month, days_in_month)
    ).all()
    # Map date to status
    status_by_day = {r.date.day: r.status for r in records}
    present = sum(1 for s in status_by_day.values() if s == 'Present')
    total = len(status_by_day)
    percent = (present / days_in_month * 100) if days_in_month else 0
    return render_template('attendance_summary.html',
        student=student,
        year=year,
        month=month,
        days_in_month=days_in_month,
        status_by_day=status_by_day,
        percent=percent
    )

@app.route('/attendance/class-report')
def class_attendance_report():
    user = session.get('user')
    if user not in ['admin', 'teacher']:
        return redirect(url_for('home'))
    if user == 'admin':
        # Admin: show all classes
        classes = db.session.query(Student.student_class).distinct().all()
        classes = [c[0] for c in classes]
    else:
        # Teacher: show only coordinator classes
        teacher = Teacher.query.get(session['teacher_id'])
        coordinator_classes = [cc.class_name for cc in ClassCoordinator.query.filter_by(teacher_id=teacher.id).all()]
        classes = [f"{c} (Class Coordinator)" for c in sorted(coordinator_classes)]
    selected_class = request.args.get('class')
    # Remove label for querying
    selected_class_raw = selected_class.replace(' (Class Coordinator)', '') if selected_class else None
    year = int(request.args.get('year', date.today().year))
    month = int(request.args.get('month', date.today().month))
    days_in_month = calendar.monthrange(year, month)[1]
    students = []
    report = []
    if selected_class_raw:
        students = Student.query.filter_by(student_class=selected_class_raw, status='active').all()
        for s in students:
            records = StudentAttendance.query.filter_by(student_id=s.id, student_class=selected_class_raw).filter(
                StudentAttendance.date >= date(year, month, 1),
                StudentAttendance.date <= date(year, month, days_in_month)
            ).all()
            status_by_day = {r.date.day: r.status for r in records}
            present = sum(1 for st in status_by_day.values() if st == 'Present')
            percent = (present / days_in_month * 100) if days_in_month else 0
            report.append({
                'student': s,
                'percent': percent
            })
    return render_template('class_attendance_report.html',
        classes=classes,
        selected_class=selected_class,
        year=year,
        month=month,
        report=report
    )

@app.route('/admin/class-coordinators', methods=['GET', 'POST'])
def manage_class_coordinators():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    message = None
    # Get all classes and teachers
    all_classes = [c[0] for c in db.session.query(Student.student_class).distinct().order_by(Student.student_class).all()]
    teachers = Teacher.query.all()
    # Handle assignment
    if request.method == 'POST':
        class_name = request.form.get('class_name')
        teacher_id = request.form.get('teacher_id')
        if not class_name or not teacher_id:
            flash('Please select both class and teacher.', 'danger')
        else:
            existing = ClassCoordinator.query.filter_by(class_name=class_name).first()
            if existing:
                existing.teacher_id = teacher_id
                message = f'Updated coordinator for {class_name}.'
            else:
                db.session.add(ClassCoordinator(class_name=class_name, teacher_id=teacher_id))
                message = f'Assigned coordinator for {class_name}.'
            db.session.commit()
            flash(message, 'success')
    # Get all current assignments
    assignments = ClassCoordinator.query.all()
    return render_template('manage_class_coordinators.html',
        all_classes=all_classes,
        teachers=teachers,
        assignments=assignments
    )

@app.route('/teacher/class-marks', methods=['GET'])
def teacher_class_marks():
    if session.get('user') != 'teacher':
        return redirect(url_for('teacher_login'))
    teacher = Teacher.query.get(session['teacher_id'])
    coordinator = ClassCoordinator.query.filter_by(teacher_id=teacher.id).first()
    assigned_class = coordinator.class_name if coordinator else None
    not_coordinator = False
    if not assigned_class:
        not_coordinator = True
    students = Student.query.filter_by(student_class=assigned_class, status='active').all() if not not_coordinator else []
    # --- Stream-wise subject logic ---
    subjects_set = set()
    for s in students:
        class_str = str(s.student_class).upper()
        if (class_str.startswith('11') or class_str.startswith('12')) and s.stream:
            subjects_set.update(get_subjects_by_stream(s.stream))
        else:
            subjects_set.update(get_subjects_for_class(s.student_class))
    subjects = sorted(subjects_set)
    exam_types = [et.name for et in ExamType.query.all()]
    selected_exam = request.args.get('exam_type') or (exam_types[0] if exam_types else 'Monthly')
    selected_month = request.args.get('month') or (date.today().strftime('%Y-%m') if selected_exam == 'Monthly' else None)
    all_subjects = get_all_subjects()
    subject_model_map = {subj['name']: subj['model'] for subj in all_subjects if subj['model']}
    marks_table = []
    if not not_coordinator:
        for s in students:
            row = {'student': s, 'marks': {}}
            for subj in subjects:
                model = subject_model_map.get(subj)
                mark = None
                if model:
                    query = model.query.filter_by(student_id=str(s.id), exam_type=selected_exam, student_class=assigned_class)
                    if selected_exam == 'Monthly' and selected_month:
                        query = query.filter_by(month=selected_month)
                    mark = query.first()
                row['marks'][subj] = mark.marks if mark else ''
            marks_table.append(row)
    months = [
        'January', 'February', 'March', 'April', 'May', 'June',
        'July', 'August', 'September', 'October', 'November', 'December'
    ]
    return render_template('teacher_class_marks.html',
        assigned_class=assigned_class,
        exam_types=exam_types,
        selected_exam=selected_exam,
        selected_month=selected_month,
        not_coordinator=not_coordinator,
        subjects=subjects,
        marks_table=marks_table,
        months=months
    )

@app.route('/admin/class-subjects', methods=['GET', 'POST'])
def manage_class_subjects():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    message = None
    # Get all teachers, classes, and subjects
    teachers = Teacher.query.all()
    all_classes = [c[0] for c in db.session.query(Student.student_class).distinct().order_by(Student.student_class).all()]
    all_subjects = [s.name for s in Subject.query.order_by(Subject.name).all()]
    if request.method == 'POST':
        teacher_id = request.form.get('teacher_id')
        class_name = request.form.get('class_name')
        subject = request.form.get('subject')
        if not teacher_id or not class_name or not subject:
            flash('Please select teacher, class, and subject.', 'danger')
        else:
            existing = ClassSubject.query.filter_by(teacher_id=teacher_id, class_name=class_name, subject=subject).first()
            if not existing:
                db.session.add(ClassSubject(teacher_id=teacher_id, class_name=class_name, subject=subject))
                db.session.commit()
                flash('Subject assigned successfully!', 'success')
            else:
                flash('This assignment already exists.', 'warning')
    assignments = ClassSubject.query.all()
    return render_template('manage_class_subjects.html',
        teachers=teachers,
        all_classes=all_classes,
        all_subjects=all_subjects,
        assignments=assignments
    )

# ----------------------
# Staff Management Module
# ----------------------
class Staff(db.Model):
    __tablename__ = 'staff'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(100), nullable=False)
    role = db.Column(db.String(50), nullable=False)  # e.g., Teacher, Admin, Clerk
    contact = db.Column(db.String(20), nullable=True)
    email = db.Column(db.String(100), unique=True, nullable=False)
    join_date = db.Column(db.Date, nullable=False)
    base_salary = db.Column(db.Integer, nullable=False)
    created_at = db.Column(db.DateTime, default=db.func.now())
    updated_at = db.Column(db.DateTime, default=db.func.now(), onupdate=db.func.now())

@app.route('/admin/staff', methods=['GET'])
def staff_dashboard():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    role_filter = request.args.get('role')
    if role_filter:
        staff_list = Staff.query.filter_by(role=role_filter).order_by(Staff.name).all()
    else:
        staff_list = Staff.query.order_by(Staff.role, Staff.name).all()
    roles = db.session.query(Staff.role).distinct().all()
    roles = [r[0] for r in roles]
    return render_template('staff_dashboard.html', staff_list=staff_list, roles=roles, selected_role=role_filter)

@app.route('/admin/add-staff', methods=['GET', 'POST'])
def add_staff():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    if request.method == 'POST':
        name = request.form['name']
        role = request.form['role']
        contact = request.form['contact']
        email = request.form['email']
        join_date_str = request.form['join_date']
        base_salary = request.form['base_salary']
        try:
            join_date = datetime.strptime(join_date_str, '%Y-%m-%d').date()
        except Exception:
            flash('Invalid join date format. Use YYYY-MM-DD.', 'danger')
            return redirect(url_for('add_staff'))
        # Check for duplicate email
        if Staff.query.filter_by(email=email).first():
            flash('A staff member with this email already exists!', 'danger')
            return redirect(url_for('add_staff'))
        staff = Staff(
            name=name,
            role=role,
            contact=contact,
            email=email,
            join_date=join_date,
            base_salary=base_salary
        )
        db.session.add(staff)
        db.session.commit()
        flash('Staff member added successfully!', 'success')
        return redirect(url_for('staff_dashboard'))
    return render_template('add_staff.html')

@app.route('/admin/update-staff/<int:staff_id>', methods=['GET', 'POST'])
def update_staff(staff_id):
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    staff = Staff.query.get_or_404(staff_id)
    if request.method == 'POST':
        staff.name = request.form['name']
        staff.role = request.form['role']
        staff.contact = request.form['contact']
        staff.email = request.form['email']
        join_date_str = request.form['join_date']
        staff.base_salary = request.form['base_salary']
        try:
            staff.join_date = datetime.strptime(join_date_str, '%Y-%m-%d').date()
        except Exception:
            flash('Invalid join date format. Use YYYY-MM-DD.', 'danger')
            return redirect(url_for('update_staff', staff_id=staff_id))
        db.session.commit()
        flash('Staff member updated successfully!', 'success')
        return redirect(url_for('staff_dashboard'))
    return render_template('update_staff.html', staff=staff)

@app.route('/admin/delete-staff/<int:staff_id>', methods=['POST'])
def delete_staff(staff_id):
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    try:
        staff = Staff.query.get_or_404(staff_id)
        db.session.delete(staff)
        db.session.commit()
        flash('Staff member deleted successfully!', 'success')
    except Exception as e:
        db.session.rollback()
        flash(f'Error deleting staff: {str(e)}', 'danger')
    return redirect(url_for('staff_dashboard'))

# ----------------------
# Staff Attendance & Holiday Models
# ----------------------
class Holiday(db.Model):
    __tablename__ = 'holidays'
    id = db.Column(db.Integer, primary_key=True)
    date = db.Column(db.Date, unique=True, nullable=False)
    reason = db.Column(db.String(255), nullable=False)

class StaffAttendance(db.Model):
    __tablename__ = 'staff_attendance'
    id = db.Column(db.Integer, primary_key=True)
    staff_id = db.Column(db.Integer, db.ForeignKey('staff.id'), nullable=False)
    date = db.Column(db.Date, nullable=False)
    status = db.Column(db.Enum('Present', 'Absent', 'Leave', 'Holiday', 'GovHoliday', name='staff_attendance_status'), nullable=False)
    staff = db.relationship('Staff', backref='attendance_records')

class TeacherAttendance(db.Model):
    __tablename__ = 'teacher_attendance'
    id = db.Column(db.Integer, primary_key=True)
    teacher_id = db.Column(db.Integer, db.ForeignKey('teacher.id'))
    date = db.Column(db.Date, nullable=False)
    status = db.Column(db.Enum('Present', 'Absent', name='teacher_attendance_status'), default='Absent')
    marked_by = db.Column(db.Enum('Teacher', 'Admin', name='teacher_attendance_marked_by'))
    timestamp = db.Column(db.DateTime, server_default=db.func.now())
    __table_args__ = (db.UniqueConstraint('teacher_id', 'date', name='unique_attendance'),)

# ----------------------
# Admin: Manage Holidays
# ----------------------
@app.route('/admin/holidays', methods=['GET', 'POST'])
def manage_holidays():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    if request.method == 'POST':
        date_str = request.form['date']
        reason = request.form['reason']
        try:
            date_obj = datetime.strptime(date_str, '%Y-%m-%d').date()
        except Exception:
            flash('Invalid date format. Use YYYY-MM-DD.', 'danger')
            return redirect(url_for('manage_holidays'))
        if Holiday.query.filter_by(date=date_obj).first():
            flash('Holiday already exists for this date.', 'danger')
        else:
            db.session.add(Holiday(date=date_obj, reason=reason))
            db.session.commit()
            flash('Holiday added!', 'success')
        return redirect(url_for('manage_holidays'))
    holidays = Holiday.query.order_by(Holiday.date).all()
    return render_template('manage_holidays.html', holidays=holidays)

# ----------------------
# Admin: Staff Attendance Calendar
# ----------------------
@app.route('/admin/staff-attendance', methods=['GET', 'POST'])
def staff_attendance_calendar():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    from calendar import monthrange
    year = int(request.args.get('year', datetime.now().year))
    month = int(request.args.get('month', datetime.now().month))
    staff_id = request.args.get('staff_id', type=int)
    staff_list = Staff.query.order_by(Staff.name).all()
    days_in_month = monthrange(year, month)[1]
    calendar_days = []
    holidays = {h.date: h.reason for h in Holiday.query.filter(Holiday.date.between(date(year, month, 1), date(year, month, days_in_month))).all()}
    for day in range(1, days_in_month + 1):
        d = date(year, month, day)
        weekday = d.weekday()
        if weekday == 6:
            calendar_days.append({'date': d, 'status': 'Holiday', 'reason': 'Sunday'})
        elif d in holidays:
            calendar_days.append({'date': d, 'status': 'GovHoliday', 'reason': holidays[d]})
        else:
            calendar_days.append({'date': d, 'status': 'Working', 'reason': ''})
    selected_staff = Staff.query.get(staff_id) if staff_id else None
    attendance_map = {}
    if selected_staff:
        records = StaffAttendance.query.filter_by(staff_id=staff_id).filter(StaffAttendance.date.between(date(year, month, 1), date(year, month, days_in_month))).all()
        attendance_map = {r.date: r.status for r in records}
    if request.method == 'POST' and selected_staff:
        for day in range(1, days_in_month + 1):
            d = date(year, month, day)
            status = request.form.get(f'status_{d}')
            if not status:
                continue
            record = StaffAttendance.query.filter_by(staff_id=staff_id, date=d).first()
            if record:
                record.status = status
            else:
                db.session.add(StaffAttendance(staff_id=staff_id, date=d, status=status))
        db.session.commit()
        flash('Attendance updated!', 'success')
        return redirect(url_for('staff_attendance_calendar', year=year, month=month, staff_id=staff_id))
    return render_template('staff_attendance_calendar.html', year=year, month=month, staff_list=staff_list, selected_staff=selected_staff, calendar_days=calendar_days, attendance_map=attendance_map)

# ----------------------
# Salary Generation Logic
# ----------------------
def calculate_staff_salary(staff_id, year, month):
    staff = Staff.query.get(staff_id)
    if not staff:
        return None
    from calendar import monthrange
    days_in_month = monthrange(year, month)[1]
    records = StaffAttendance.query.filter_by(staff_id=staff_id).filter(StaffAttendance.date.between(date(year, month, 1), date(year, month, days_in_month))).all()
    present_days = sum(1 for r in records if r.status == 'Present')
    leave_days = sum(1 for r in records if r.status == 'Leave')
    total_working_days = sum(1 for d in range(1, days_in_month + 1) if date(year, month, d).weekday() != 6 and not Holiday.query.filter_by(date=date(year, month, d)).first())
    per_day_salary = staff.base_salary / total_working_days if total_working_days else 0
    salary = per_day_salary * (present_days + leave_days)
    return round(salary, 2), present_days, leave_days, total_working_days

# ----------------------
# Staff Salary Model
# ----------------------
class StaffSalary(db.Model):
    __tablename__ = 'staff_salary'
    id = db.Column(db.Integer, primary_key=True)
    staff_id = db.Column(db.Integer, db.ForeignKey('staff.id'), nullable=False)
    month = db.Column(db.String(10), nullable=False)
    year = db.Column(db.Integer, nullable=False)
    base_salary = db.Column(db.Numeric(10,2), nullable=False)
    working_days = db.Column(db.Integer, nullable=False)
    present_days = db.Column(db.Integer, nullable=False)
    absent_days = db.Column(db.Integer, nullable=False)
    leave_days = db.Column(db.Integer, nullable=False)
    holiday_days = db.Column(db.Integer, nullable=False)
    net_salary = db.Column(db.Numeric(10,2), nullable=False)
    status = db.Column(db.Enum('Paid', 'Unpaid', name='salary_status'), default='Unpaid', nullable=False)
    staff = db.relationship('Staff', backref='salary_records')

@app.route('/admin/staff-salary', methods=['GET'])
def view_staff_salary():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    # Filter by month/year if provided
    month = request.args.get('month')
    year = request.args.get('year', type=int)
    staff_id = request.args.get('staff_id', type=int)
    query = StaffSalary.query
    if month:
        query = query.filter_by(month=month)
    if year:
        query = query.filter_by(year=year)
    if staff_id:
        query = query.filter_by(staff_id=staff_id)
    salary_records = query.order_by(StaffSalary.year.desc(), StaffSalary.month.desc()).all()
    staff_list = Staff.query.order_by(Staff.name).all()
    return render_template('view_staff_salary.html', salary_records=salary_records, staff_list=staff_list, selected_month=month, selected_year=year, selected_staff_id=staff_id)

# ----------------------
# Generate Staff Salary from Attendance
# ----------------------
@app.route('/admin/generate-staff-salary', methods=['POST'])
def generate_staff_salary_route():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    staff_id = int(request.form['staff_id'])
    year = int(request.form['year'])
    month = int(request.form['month'])
    from calendar import monthrange
    staff = Staff.query.get(staff_id)
    if not staff:
        flash('Staff not found.', 'danger')
        return redirect(url_for('view_staff_salary'))
    days_in_month = monthrange(year, month)[1]
    records = StaffAttendance.query.filter_by(staff_id=staff_id).filter(
        StaffAttendance.date.between(date(year, month, 1), date(year, month, days_in_month))
    ).all()
    present_days = sum(1 for r in records if r.status == 'Present')
    leave_days = sum(1 for r in records if r.status == 'Leave')
    absent_days = sum(1 for r in records if r.status == 'Absent')
    holiday_days = sum(1 for r in records if r.status in ['Holiday', 'GovHoliday'])
    working_days = sum(1 for d in range(1, days_in_month + 1)
                       if date(year, month, d).weekday() != 6 and not Holiday.query.filter_by(date=date(year, month, d)).first())
    per_day_salary = staff.base_salary / working_days if working_days else 0
    net_salary = per_day_salary * (present_days + leave_days)
    # Check if already exists
    exists = StaffSalary.query.filter_by(staff_id=staff_id, year=year, month=f'{month:02d}').first()
    if exists:
        flash('Salary already generated for this staff and month.', 'warning')
        return redirect(url_for('view_staff_salary', staff_id=staff_id, year=year, month=f'{month:02d}'))
    salary_record = StaffSalary(
        staff_id=staff_id,
        month=f'{month:02d}',
        year=year,
        base_salary=staff.base_salary,
        working_days=working_days,
        present_days=present_days,
        absent_days=absent_days,
        leave_days=leave_days,
        holiday_days=holiday_days,
        net_salary=net_salary,
        status='Unpaid'
    )
    db.session.add(salary_record)
    db.session.commit()
    flash('Salary generated successfully!', 'success')
    return redirect(url_for('view_staff_salary', staff_id=staff_id, year=year, month=f'{month:02d}'))

@app.route('/admin/generate-all-staff-salary', methods=['POST'])
def generate_all_staff_salary_route():
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    year = int(request.form['year'])
    month = int(request.form['month'])
    from calendar import monthrange
    staff_list = Staff.query.all()
    count = 0
    for staff in staff_list:
        days_in_month = monthrange(year, month)[1]
        records = StaffAttendance.query.filter_by(staff_id=staff.id).filter(
            StaffAttendance.date.between(date(year, month, 1), date(year, month, days_in_month))
        ).all()
        present_days = sum(1 for r in records if r.status == 'Present')
        leave_days = sum(1 for r in records if r.status == 'Leave')
        absent_days = sum(1 for r in records if r.status == 'Absent')
        holiday_days = sum(1 for r in records if r.status in ['Holiday', 'GovHoliday'])
        working_days = sum(1 for d in range(1, days_in_month + 1)
                           if date(year, month, d).weekday() != 6 and not Holiday.query.filter_by(date=date(year, month, d)).first())
        per_day_salary = staff.base_salary / working_days if working_days else 0
        net_salary = per_day_salary * (present_days + leave_days)
        exists = StaffSalary.query.filter_by(staff_id=staff.id, year=year, month=f'{month:02d}').first()
        if not exists:
            salary_record = StaffSalary(
                staff_id=staff.id,
                month=f'{month:02d}',
                year=year,
                base_salary=staff.base_salary,
                working_days=working_days,
                present_days=present_days,
                absent_days=absent_days,
                leave_days=leave_days,
                holiday_days=holiday_days,
                net_salary=net_salary,
                status='Unpaid'
            )
            db.session.add(salary_record)
            count += 1
    db.session.commit()
    flash(f'Salary generated for {count} staff for {month:02d}/{year}.', 'success')
    return redirect(url_for('view_staff_salary', month=f'{month:02d}', year=year))

@app.route('/admin/pay-staff-salary/<int:salary_id>', methods=['POST'])
def pay_staff_salary(salary_id):
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    salary = StaffSalary.query.get_or_404(salary_id)
    if salary.status == 'Paid':
        flash('Salary already marked as paid.', 'info')
    else:
        salary.status = 'Paid'
        db.session.commit()
        flash('Salary marked as paid!', 'success')
    return redirect(url_for('view_staff_salary', staff_id=salary.staff_id, month=salary.month, year=salary.year))

# ----------------------
# Run the app
# ----------------------
if __name__ == '__main__':
    app.run(debug=True) 

@app.errorhandler(Exception)
def handle_exception(e):
    # Log the error details to the terminal
    import traceback
    print("=== PRODUCTION ERROR ===")
    print(traceback.format_exc())

    # Show a generic error page to the user
    return render_template("error.html", message="An error occurred. Please contact the administrator."), 500 

# --- Student Update Route ---
@app.route('/admin/update-student/<int:student_id>', methods=['GET', 'POST'])
def update_student(student_id):
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    student = Student.query.get_or_404(student_id)
    if request.method == 'POST':
        try:
            student.name = request.form['name']
            student.roll_no = request.form['roll_no']
            student.student_class = request.form['student_class']
            student.current_class = request.form.get('current_class', student.student_class)
            student.dob = request.form.get('dob', student.dob)
            student.stream = request.form.get('stream', student.stream)
            db.session.commit()
            flash('Student updated successfully!', 'success')
            return redirect(url_for('admin_view_students'))
        except Exception as e:
            db.session.rollback()
            flash(f'Error updating student: {str(e)}', 'danger')
            return redirect(url_for('update_student', student_id=student_id))
    return render_template('update_student.html', student=student)

# --- Teacher Update Route ---
@app.route('/admin/update-teacher/<int:teacher_id>', methods=['GET', 'POST'])
def update_teacher(teacher_id):
    if session.get('user') != 'admin':
        return redirect(url_for('admin_login'))
    teacher = Teacher.query.get_or_404(teacher_id)
    if request.method == 'POST':
        try:
            teacher.name = request.form['name']
            teacher.email = request.form['email']
            teacher.password = request.form.get('password', teacher.password)
            teacher.subject = ','.join(request.form.getlist('subjects'))
            teacher.classes = ','.join(request.form.getlist('classes'))
            db.session.commit()
            flash('Teacher updated successfully!', 'success')
            return redirect(url_for('admin_view_teachers'))
        except Exception as e:
            db.session.rollback()
            flash(f'Error updating teacher: {str(e)}', 'danger')
            return redirect(url_for('update_teacher', teacher_id=teacher_id))
    # Get all subjects and classes for form
    subjects = Subject.query.order_by(Subject.name).all()
    all_classes = [c[0] for c in db.session.query(Student.student_class).distinct().order_by(Student.student_class).all()]
    return render_template('update_teacher.html', teacher=teacher, subjects=subjects, all_classes=all_classes)

# --- Robust error handling for delete routes ---






@app.route('/admin/streams')
def admin_streams():
    # Get all unique streams in use
    streams_in_use = db.session.query(Student.stream).distinct().all()
    streams_in_use = [s[0] for s in streams_in_use if s[0]]
    # Get all defined streams from get_subjects_by_stream mapping
    defined_streams = list({
        'Mathematics', 'Biology', 'Commerce', 'Arts','Agriculture'
    })
    return render_template('streams.html', streams_in_use=streams_in_use, defined_streams=defined_streams)

# Ensure initial streams exist in the database

class Stream(db.Model):
    __tablename__ = 'stream'
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(50), unique=True, nullable=False)
    created_at = db.Column(db.DateTime, default=db.func.now())

def ensure_initial_streams():
    initial_streams = ['Mathematics', 'Biology', 'Agriculture', 'Arts', 'Commerce']
    if Stream.query.count() == 0:
        for s in initial_streams:
            db.session.add(Stream(name=s))
        db.session.commit()
        print('Initial streams added to the stream table.')
    else:
        print('Stream table already populated.')

@app.cli.command("fix-academic-years")
def fix_academic_years():
    """Standardize academic_year format in all subject marks tables to 'YYYY-YYYY'."""
    standardize_academic_year_format()
    print("Academic year format fixed.")

def standardize_academic_year_format():
    """
    Update all subject marks tables to ensure academic_year is in 'YYYY-YYYY' format.
    E.g., '2025' becomes '2025-2026'.
    """
    inspector = inspect(db.engine)
    subject_tables = [t for t in inspector.get_table_names() if t.endswith('_marks')]
    for table_name in subject_tables:
        # Find all distinct academic_years that are not null
        result = db.session.execute(text(f"SELECT DISTINCT academic_year FROM {table_name} WHERE academic_year IS NOT NULL"))
        for row in result:
            year = row[0]
            if year and re.fullmatch(r"\\d{4}", year):
                # Convert '2025' to '2025-2026'
                start = int(year)
                end = start + 1
                new_year = f"{start}-{end}"
                db.session.execute(
                    text(f"UPDATE {table_name} SET academic_year = :new_year WHERE academic_year = :old_year"),
                    {"new_year": new_year, "old_year": year}
                )
    db.session.commit()
    print("Academic year format standardized in all subject marks tables.")

# ... existing code ...

@app.cli.command("fix-academic-years")
def fix_academic_years():
    """Standardize academic_year format in all subject marks tables to 'YYYY-YYYY'."""
    standardize_academic_year_format()
    print("Academic year format fixed.")
# ... existing code ...

def get_dense_ranks_with_year(student_class, exam_type, month=None, week=None, academic_year=None):
    """
    Returns a list of (student, percent, rank) for the class and exam type, using dense ranking,
    filtered by academic_year and month/week as appropriate.
    """
    class_percentages = calculate_class_percentages_with_year(student_class, exam_type, month, week, academic_year)
    ranks = []
    current_rank = 1
    previous_percent = None
    for i, entry in enumerate(class_percentages):
        percent = entry['percentage']
        student = entry['student']
        if percent != previous_percent:
            rank = current_rank
        else:
            rank = ranks[-1][2] if ranks else 1
        ranks.append((student, percent, rank))
        current_rank += 1
        previous_percent = percent
    return ranks

def calculate_class_percentages_with_year(student_class, exam_type, month=None, week=None, academic_year=None):
    """
    Calculate percentages for all students in a class for a specific exam type and academic year.
    Returns list of dicts with student percentage data.
    """
    try:
        students = Student.query.filter_by(student_class=student_class, status='active').all()
        results = []
        for student in students:
            percentage_data = calculate_student_percentage_with_year(student, exam_type, month, week, academic_year)
            results.append({
                'student': student,
                'percentage': percentage_data['percentage'],
                'total_marks': percentage_data['total_marks'],
                'max_marks': percentage_data['max_marks'],
                'subject_count': percentage_data['subject_count'],
                'marks_dict': percentage_data['marks_dict'],
                'missing_subjects': percentage_data['missing_subjects'],
                'error': percentage_data['error']
            })
        results.sort(key=lambda x: x['percentage'], reverse=True)
        return results
    except Exception as e:
        error_msg = f"Error calculating class percentages for {student_class}: {str(e)}"
        print(f"ERROR: {error_msg}")
        import traceback
        print(f"TRACEBACK: {traceback.format_exc()}")
        return []

def calculate_student_percentage_with_year(student, exam_type, month=None, week=None, academic_year=None):
    """
    Calculate student's percentage for a specific exam type and academic year.
    Only include relevant subjects for the student's stream/class.
    """
    try:
        class_str = str(student.student_class).upper()
        if (class_str.startswith('11') or class_str.startswith('12')) and getattr(student, 'stream', None):
            relevant_subjects = get_subjects_by_stream(student.stream)
        else:
            relevant_subjects = get_subjects_for_class(student.student_class)
        filtered_subjects = [s.title() for s in relevant_subjects]
        all_subjects = get_all_subjects()
        subject_model_map = {subj['name'].title(): subj['model'] for subj in all_subjects if subj['model']}
        marks_dict = {}
        total_marks = 0
        missing_subjects = []
        for subj_name in filtered_subjects:
            model = subject_model_map.get(subj_name)
            if not model:
                marks_dict[subj_name] = 0
                missing_subjects.append(subj_name)
                continue
            try:
                query = model.query.filter_by(student_id=str(student.id), exam_type=exam_type, student_class=student.student_class)
                if exam_type and exam_type.lower() == 'monthly' and month:
                    query = query.filter_by(month=month)
                elif exam_type and exam_type.lower() == 'weekly' and week:
                    query = query.filter_by(month=week)
                if academic_year and hasattr(model, 'academic_year'):
                    query = query.filter_by(academic_year=academic_year)
                mark_obj = query.first()
                if mark_obj:
                    marks_dict[subj_name] = mark_obj.marks
                    total_marks += mark_obj.marks
                else:
                    marks_dict[subj_name] = 0
                    missing_subjects.append(subj_name)
            except Exception as subject_error:
                print(f"WARNING: Error querying marks for subject '{subj_name}': {subject_error}")
                marks_dict[subj_name] = 0
                missing_subjects.append(subj_name)
        subject_count = len(filtered_subjects)
        if exam_type and exam_type.lower() == 'monthly':
            max_marks = subject_count * 10
        else:
            max_marks = subject_count * 100
        percentage = (total_marks / max_marks * 100) if max_marks > 0 else 0
        return {
            'percentage': round(percentage, 2),
            'total_marks': total_marks,
            'max_marks': max_marks,
            'subject_count': subject_count,
            'marks_dict': marks_dict,
            'missing_subjects': missing_subjects,
            'error': None
        }
    except Exception as e:
        error_msg = f"Error calculating percentage for student {student.name} ({student.student_class}): {str(e)}"
        print(f"ERROR: {error_msg}")
        import traceback
        print(f"TRACEBACK: {traceback.format_exc()}")
        return {
            'percentage': 0,
            'total_marks': 0,
            'max_marks': 0,
            'subject_count': 0,
            'marks_dict': {},
            'missing_subjects': [],
            'error': error_msg
        }



