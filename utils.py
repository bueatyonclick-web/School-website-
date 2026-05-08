import hashlib
import re
import bcrypt
import csv
import io
import os
import tempfile
import shutil
from datetime import datetime
from typing import Dict, List, Optional, Tuple, Any
from werkzeug.utils import secure_filename
import pandas as pd
from flask import current_app, flash
import logging
from sqlalchemy import inspect

# Configure logging
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

class SecurityUtils:
    """Security utility functions"""
    
    @staticmethod
    def hash_password(password: str) -> str:
        """Hash a password using bcrypt"""
        if not password:
            raise ValueError("Password cannot be empty")
        salt = bcrypt.gensalt()
        hashed = bcrypt.hashpw(password.encode('utf-8'), salt)
        return hashed.decode('utf-8')
    
    @staticmethod
    def verify_password(password: str, hashed_password: str) -> bool:
        """Verify a password against its hash"""
        if not password or not hashed_password:
            return False
        try:
            return bcrypt.checkpw(password.encode('utf-8'), hashed_password.encode('utf-8'))
        except Exception as e:
            logger.error(f"Password verification error: {e}")
            return False
    
    @staticmethod
    def sanitize_input(text: str) -> str:
        """Sanitize user input to prevent XSS"""
        if not text:
            return ""
        # Remove potentially dangerous characters
        text = re.sub(r'[<>"\']', '', text)
        return text.strip()
    
    @staticmethod
    def validate_email(email: str) -> bool:
        """Validate email format"""
        if not email:
            return False
        pattern = r'^[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}$'
        return bool(re.match(pattern, email))
    
    @staticmethod
    def validate_student_id(student_id: str) -> bool:
        """Validate student ID format (SCHYYYYXXX)"""
        if not student_id:
            return False
        pattern = r'^SCH\d{4}\d{3}$'
        return bool(re.match(pattern, student_id))

class FileUtils:
    """File handling utility functions"""
    
    @staticmethod
    def allowed_file(filename: str) -> bool:
        """Check if file extension is allowed"""
        if not filename:
            return False
        
        # Default allowed extensions if config is not available
        default_allowed_extensions = {'csv', 'xlsx', 'xls'}
        
        try:
            # Try to get allowed extensions from Flask config
            if hasattr(current_app, 'config') and 'ALLOWED_EXTENSIONS' in current_app.config:
                allowed_extensions = current_app.config['ALLOWED_EXTENSIONS']
            else:
                # Fallback to default extensions
                allowed_extensions = default_allowed_extensions
        except Exception:
            # If there's any error accessing Flask config, use defaults
            allowed_extensions = default_allowed_extensions
        
        if '.' not in filename:
            return False
            
        file_extension = filename.rsplit('.', 1)[1].lower()
        return file_extension in allowed_extensions
    
    @staticmethod
    def secure_filename_with_timestamp(filename: str) -> str:
        """Create a secure filename with timestamp"""
        if not filename:
            return ""
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        name, ext = os.path.splitext(secure_filename(filename))
        return f"{name}_{timestamp}{ext}"
    
    @staticmethod
    def create_temp_file() -> Tuple[str, str]:
        """Create a temporary file and return path and filename"""
        temp_dir = tempfile.mkdtemp()
        temp_file = tempfile.NamedTemporaryFile(delete=False, dir=temp_dir, suffix='.csv')
        return temp_file.name, temp_dir
    
    @staticmethod
    def cleanup_temp_files(file_path: str, temp_dir: str = None):
        """Clean up temporary files"""
        try:
            if os.path.exists(file_path):
                os.unlink(file_path)
            if temp_dir and os.path.exists(temp_dir):
                shutil.rmtree(temp_dir)
        except Exception as e:
            logger.error(f"Error cleaning up temp files: {e}")

class ValidationUtils:
    """Input validation utility functions"""
    
    @staticmethod
    def validate_student_data(data: Dict[str, Any]) -> Tuple[bool, List[str]]:
        """Validate student data from form or CSV"""
        errors = []
        
        # Required fields
        required_fields = ['name', 'roll_no', 'student_class', 'password']
        for field in required_fields:
            if not data.get(field):
                errors.append(f"{field.replace('_', ' ').title()} is required")
        
        # Validate name
        if data.get('name'):
            name = SecurityUtils.sanitize_input(data['name'])
            if len(name) < 2 or len(name) > 100:
                errors.append("Name must be between 2 and 100 characters")
            if not re.match(r'^[a-zA-Z\s]+$', name):
                errors.append("Name can only contain letters and spaces")
        
        # Validate roll number
        if data.get('roll_no'):
            roll_no = SecurityUtils.sanitize_input(data['roll_no'])
            if len(roll_no) < 1 or len(roll_no) > 20:
                errors.append("Roll number must be between 1 and 20 characters")
        
        # Validate class
        if data.get('student_class'):
            student_class = SecurityUtils.sanitize_input(data['student_class'])
            if not re.match(r'^[A-Za-z0-9\s\-]+$', student_class):
                errors.append("Class name contains invalid characters")
        
        # Validate DOB if provided
        if data.get('dob'):
            try:
                from datetime import datetime
                dob = datetime.strptime(data['dob'], '%Y-%m-%d').date()
                # Check if DOB is reasonable (not in the future and not too old)
                from datetime import date
                today = date.today()
                if dob > today:
                    errors.append("Date of Birth cannot be in the future")
                elif (today - dob).days > 365 * 25:  # More than 25 years old
                    errors.append("Date of Birth seems too old for a student")
            except ValueError:
                errors.append("Invalid date format for DOB. Use YYYY-MM-DD")
        
        # Validate password
        if data.get('password'):
            password = data['password']
            if len(password) < 6:
                errors.append("Password must be at least 6 characters long")
        
        # Validate stream for Class 11 and 12
        student_class = str(data.get('student_class', '')).upper()
        stream = data.get('stream', '').strip() if 'stream' in data else ''
        if student_class.startswith('11') or student_class.startswith('12'):
            if not stream:
                errors.append('Stream is required for Class 11 and 12 students')
        
        return len(errors) == 0, errors
    
    @staticmethod
    def validate_teacher_data(data: Dict[str, Any]) -> Tuple[bool, List[str]]:
        """Validate teacher data from form or CSV"""
        errors = []
        
        # Required fields
        required_fields = ['name', 'email', 'password', 'subject']
        for field in required_fields:
            if not data.get(field):
                errors.append(f"{field.replace('_', ' ').title()} is required")
        
        # Validate name
        if data.get('name'):
            name = SecurityUtils.sanitize_input(data['name'])
            if len(name) < 2 or len(name) > 100:
                errors.append("Name must be between 2 and 100 characters")
        
        # Validate email
        if data.get('email') and not SecurityUtils.validate_email(data['email']):
            errors.append("Invalid email format")
        
        # Validate password
        if data.get('password') and len(data['password']) < 6:
            errors.append("Password must be at least 6 characters long")
        
        return len(errors) == 0, errors

class CSVUtils:
    """CSV handling utility functions"""
    
    @staticmethod
    def parse_csv_file(file_path: str, expected_columns: List[str] = None) -> Tuple[bool, List[Dict], List[str]]:
        """Parse CSV file and return data with validation"""
        errors = []
        data = []
        
        try:
            with open(file_path, 'r', encoding='utf-8') as file:
                reader = csv.DictReader(file)
                
                # Validate headers
                if expected_columns:
                    missing_columns = set(expected_columns) - set(reader.fieldnames or [])
                    if missing_columns:
                        errors.append(f"Missing required columns: {', '.join(missing_columns)}")
                        return False, [], errors
                
                # Process rows
                for row_num, row in enumerate(reader, start=2):  # Start from 2 because row 1 is header
                    try:
                        # Clean and validate row data
                        cleaned_row = {}
                        for key, value in row.items():
                            if key:  # Skip empty column names
                                cleaned_row[key.strip()] = SecurityUtils.sanitize_input(str(value).strip())
                        
                        data.append(cleaned_row)
                        
                    except Exception as e:
                        errors.append(f"Error processing row {row_num}: {str(e)}")
                
        except Exception as e:
            errors.append(f"Error reading CSV file: {str(e)}")
            return False, [], errors
        
        return True, data, errors
    
    @staticmethod
    def create_csv_template(columns: List[str], filename: str = "template.csv") -> str:
        """Create a CSV template with headers"""
        output = io.StringIO()
        writer = csv.writer(output)
        writer.writerow(columns)
        output.seek(0)
        return output.getvalue()

class ExcelUtils:
    """Excel handling utility functions"""
    
    @staticmethod
    def parse_excel_file(file_path: str, expected_columns: List[str] = None) -> Tuple[bool, List[Dict], List[str]]:
        """Parse Excel file and return data with validation"""
        errors = []
        data = []
        
        try:
            # Read Excel file
            df = pd.read_excel(file_path, engine='openpyxl')
            
            # Convert to list of dictionaries
            excel_data = df.to_dict('records')
            
            # Validate headers
            if expected_columns:
                missing_columns = set(expected_columns) - set(df.columns)
                if missing_columns:
                    errors.append(f"Missing required columns: {', '.join(missing_columns)}")
                    return False, [], errors
            
            # Process rows
            for row_num, row in enumerate(excel_data, start=2):
                try:
                    # Clean and validate row data
                    cleaned_row = {}
                    for key, value in row.items():
                        if pd.notna(value):  # Skip NaN values
                            cleaned_row[str(key).strip()] = SecurityUtils.sanitize_input(str(value).strip())
                        else:
                            cleaned_row[str(key).strip()] = ""
                    
                    data.append(cleaned_row)
                    
                except Exception as e:
                    errors.append(f"Error processing row {row_num}: {str(e)}")
            
        except Exception as e:
            errors.append(f"Error reading Excel file: {str(e)}")
            return False, [], errors
        
        return True, data, errors

class DatabaseUtils:
    """Database utility functions"""
    
    @staticmethod
    def safe_delete_records(model, conditions: Dict) -> Tuple[bool, str]:
        """Safely delete records with proper error handling"""
        try:
            query = model.query
            for field, value in conditions.items():
                query = query.filter(getattr(model, field) == value)
            
            deleted_count = query.delete()
            return True, f"Successfully deleted {deleted_count} records"
        except Exception as e:
            logger.error(f"Error deleting records: {e}")
            return False, f"Error deleting records: {str(e)}"
    
    @staticmethod
    def get_distinct_values(model, field: str) -> List[Any]:
        """Get distinct values from a database field"""
        try:
            return [row[0] for row in inspect(db.engine).session.query(getattr(model, field)).distinct().all()]
        except Exception as e:
            logger.error(f"Error getting distinct values: {e}")
            return []

def flash_errors(errors: List[str], category: str = 'error'):
    """Flash multiple errors with category"""
    for error in errors:
        flash(error, category)

def log_activity(action: str, user_type: str, user_id: int = None, details: str = None):
    """Log user activity"""
    timestamp = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    log_entry = f"[{timestamp}] {user_type}"
    if user_id:
        log_entry += f" (ID: {user_id})"
    log_entry += f" - {action}"
    if details:
        log_entry += f": {details}"
    logger.info(log_entry)

def flash_page_message(message: str, category: str = 'info', page: str = None):
    """
    Flash a message that will only appear on a specific page.
    If page is None, uses the current request endpoint.
    """
    try:
        from flask import request, session
        
        if page is None:
            page = request.endpoint or 'unknown'
        
        # Store message in session with page-specific key
        key = f'page_message_{page}'
        if key not in session:
            session[key] = []
        
        session[key].append({
            'message': message,
            'category': category,
            'timestamp': datetime.now().isoformat()
        })
    except RuntimeError:
        # Working outside of request context (e.g., in tests)
        logger.warning(f"Page message not stored (no request context): {message}")
    except Exception as e:
        logger.error(f"Error storing page message: {e}")

def get_page_messages(page: str = None, clear: bool = True):
    """
    Get messages for a specific page and optionally clear them.
    If page is None, uses the current request endpoint.
    """
    try:
        from flask import request, session
        
        if page is None:
            page = request.endpoint or 'unknown'
        
        key = f'page_message_{page}'
        messages = session.get(key, [])
        
        if clear and messages:
            session.pop(key, None)
        
        return messages
    except RuntimeError:
        # Working outside of request context (e.g., in tests)
        return []
    except Exception as e:
        logger.error(f"Error getting page messages: {e}")
        return []

def clear_page_messages(page: str = None):
    """Clear messages for a specific page"""
    try:
        from flask import request, session
        
        if page is None:
            page = request.endpoint or 'unknown'
        
        key = f'page_message_{page}'
        session.pop(key, None)
    except RuntimeError:
        # Working outside of request context (e.g., in tests)
        pass
    except Exception as e:
        logger.error(f"Error clearing page messages: {e}")

def normalize_class_name(class_name: str) -> str:
    """
    Normalize class name to standard format.
    Examples: '12A' -> 'Class 12A', 'class 12' -> 'Class 12'
    """
    if not class_name:
        return class_name
    
    class_name = str(class_name).strip()
    
    # If it already starts with 'Class', just capitalize properly
    if class_name.lower().startswith('class'):
        return 'Class ' + class_name[5:].strip()
    
    # If it's just a number, add 'Class' prefix
    if class_name.isdigit():
        return f'Class {class_name}'
    
    # If it starts with a number, add 'Class' prefix
    if class_name[0].isdigit():
        return f'Class {class_name}'
    
    return class_name

def is_class_12(class_name: str) -> bool:
    """
    Check if a class name represents Class 12.
    Handles various formats: '12', '12A', 'Class 12', 'Class 12A', etc.
    """
    if not class_name:
        return False
    
    class_name = str(class_name).lower().strip()
    
    # Check for exact matches
    if class_name in ['12', 'class 12']:
        return True
    
    # Check for patterns like '12A', '12B', 'Class 12A', etc.
    if class_name.startswith('12') or class_name.startswith('class 12'):
        return True
    
    return False

def get_class_12_students_query():
    """
    Get a comprehensive query for Class 12 students that handles various formats.
    """
    try:
        from flask import current_app
        
        # Get the db instance from the current app
        db = current_app.extensions['sqlalchemy'].db
        
        # Import Student model within the function to avoid circular imports
        from app import Student
        
        return Student.query.filter(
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
        )
    except RuntimeError:
        # Working outside of request context - return None or raise appropriate error
        raise RuntimeError("get_class_12_students_query() must be called within Flask request context")
    except Exception as e:
        logger.error(f"Error in get_class_12_students_query: {e}")
        raise 

def standardize_academic_year_format():
    """
    Update all subject marks tables to ensure academic_year is in 'YYYY-YYYY' format.
    E.g., '2025' becomes '2025-2026'.
    """
    inspector = inspect(db.engine)
    subject_tables = [t for t in inspector.get_table_names() if t.endswith('_marks')]
    for table_name in subject_tables:
        # Find all distinct academic_years that are not null
        result = db.session.execute(f"SELECT DISTINCT academic_year FROM {table_name} WHERE academic_year IS NOT NULL")
        for row in result:
            year = row[0]
            if year and re.fullmatch(r"\d{4}", year):
                # Convert '2025' to '2025-2026'
                start = int(year)
                end = start + 1
                new_year = f"{start}-{end}"
                db.session.execute(
                    f"UPDATE {table_name} SET academic_year = :new_year WHERE academic_year = :old_year",
                    {"new_year": new_year, "old_year": year}
                )
    db.session.commit()
    print("Academic year format standardized in all subject marks tables.") 

def get_current_academic_year():
    """Get current academic year in format 2024-2025"""
    current_year = datetime.now().year
    current_month = datetime.now().month
    # Academic year typically starts in June/July
    if current_month >= 6:  # June onwards
        return f"{current_year}-{current_year + 1}"
    else:
        return f"{current_year - 1}-{current_year}" 

def normalize_month_name(month: str) -> str:
    """
    Normalize month name to title case and strip spaces for consistent comparison.
    E.g., ' january ', 'JANUARY', 'january' -> 'January'
    """
    if not month:
        return ''
    return month.strip().title() 

def get_all_academic_years_from_marks_tables():
    """
    Return a sorted list of all academic years present in any subject marks table.
    """
    from flask import current_app
    from sqlalchemy import text
    db = current_app.extensions['sqlalchemy'].db
    inspector = inspect(db.engine)
    subject_tables = [t for t in inspector.get_table_names() if t.endswith('_marks')]
    years = set()
    for table_name in subject_tables:
        try:
            result = db.session.execute(text(f"SELECT DISTINCT academic_year FROM {table_name} WHERE academic_year IS NOT NULL"))
            for row in result:
                year = row[0]
                if year and len(year) == 9 and '-' in year:
                    years.add(year)
        except Exception as e:
            continue
    # Always include the current academic year
    years.add(get_current_academic_year())
    return sorted(years, reverse=True) 