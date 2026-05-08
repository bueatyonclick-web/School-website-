import pytest
import tempfile
import os
import csv
import pandas as pd
from io import StringIO
from utils import FileUtils, CSVUtils, ExcelUtils, ValidationUtils
from app import app, db, Student, Teacher

class TestFileUpload:
    """Test file upload functionality"""
    
    @pytest.fixture
    def client(self):
        """Create a test client"""
        app.config['TESTING'] = True
        app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///:memory:'
        app.config['WTF_CSRF_ENABLED'] = False
        
        with app.test_client() as client:
            with app.app_context():
                db.create_all()
                yield client
                db.drop_all()
    
    def test_allowed_file_extensions(self):
        """Test file extension validation"""
        valid_files = [
            'students.csv',
            'teachers.xlsx',
            'data.xls',
            'STUDENTS.CSV',
            'Teachers.XLSX'
        ]
        
        invalid_files = [
            'students.txt',
            'teachers.doc',
            'data.pdf',
            'script.py',
            'malicious.exe'
        ]
        
        for filename in valid_files:
            assert FileUtils.allowed_file(filename) == True
        
        for filename in invalid_files:
            assert FileUtils.allowed_file(filename) == False
    
    def test_secure_filename_generation(self):
        """Test secure filename generation with timestamp"""
        original_filename = "students.csv"
        secure_filename = FileUtils.secure_filename_with_timestamp(original_filename)
        
        assert "students" in secure_filename
        assert ".csv" in secure_filename
        assert "_" in secure_filename  # Should contain timestamp separator
        
        # Test with malicious filename
        malicious_filename = "../../../etc/passwd"
        secure_malicious = FileUtils.secure_filename_with_timestamp(malicious_filename)
        
        assert ".." not in secure_malicious
        assert "/" not in secure_malicious
        assert "etc" not in secure_malicious
    
    def test_csv_parsing(self):
        """Test CSV file parsing"""
        # Create test CSV data
        csv_data = """name,roll_no,student_class,password
John Doe,12345,Class 10,password123
Jane Smith,12346,Class 10,password456"""
        
        # Create temporary CSV file
        with tempfile.NamedTemporaryFile(mode='w', suffix='.csv', delete=False) as f:
            f.write(csv_data)
            temp_file = f.name
        
        try:
            # Test parsing
            success, data, errors = CSVUtils.parse_csv_file(temp_file)
            
            assert success == True
            assert len(data) == 2
            assert len(errors) == 0
            
            # Check first row
            first_row = data[0]
            assert first_row['name'] == 'John Doe'
            assert first_row['roll_no'] == '12345'
            assert first_row['student_class'] == 'Class 10'
            assert first_row['password'] == 'password123'
            
        finally:
            # Clean up
            os.unlink(temp_file)
    
    def test_csv_parsing_with_missing_columns(self):
        """Test CSV parsing with missing required columns"""
        # Create CSV with missing columns
        csv_data = """name,roll_no
John Doe,12345"""
        
        with tempfile.NamedTemporaryFile(mode='w', suffix='.csv', delete=False) as f:
            f.write(csv_data)
            temp_file = f.name
        
        try:
            # Test parsing with required columns
            required_columns = ['name', 'roll_no', 'student_class', 'password']
            success, data, errors = CSVUtils.parse_csv_file(temp_file, required_columns)
            
            assert success == False
            assert len(errors) > 0
            assert "Missing required columns" in errors[0]
            
        finally:
            os.unlink(temp_file)
    
    def test_csv_parsing_with_malicious_content(self):
        """Test CSV parsing with potentially malicious content"""
        # Create CSV with XSS attempt
        csv_data = """name,roll_no,student_class,password
<script>alert('xss')</script>,12345,Class 10,password123"""
        
        with tempfile.NamedTemporaryFile(mode='w', suffix='.csv', delete=False) as f:
            f.write(csv_data)
            temp_file = f.name
        
        try:
            # Test parsing
            success, data, errors = CSVUtils.parse_csv_file(temp_file)
            
            assert success == True
            assert len(data) == 1
            
            # Check that XSS content is sanitized
            first_row = data[0]
            assert "<script>" not in first_row['name']
            assert "alert" not in first_row['name']
            assert "xss" in first_row['name']  # Safe content preserved
            
        finally:
            os.unlink(temp_file)
    
    def test_excel_parsing(self):
        """Test Excel file parsing"""
        # Create test data
        data = {
            'name': ['John Doe', 'Jane Smith'],
            'roll_no': ['12345', '12346'],
            'student_class': ['Class 10', 'Class 10'],
            'password': ['password123', 'password456']
        }
        
        # Create temporary Excel file
        with tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as f:
            df = pd.DataFrame(data)
            df.to_excel(f.name, index=False)
            temp_file = f.name
        
        try:
            # Test parsing
            success, excel_data, errors = ExcelUtils.parse_excel_file(temp_file)
            
            assert success == True
            assert len(excel_data) == 2
            assert len(errors) == 0
            
            # Check first row
            first_row = excel_data[0]
            assert first_row['name'] == 'John Doe'
            assert first_row['roll_no'] == '12345'
            assert first_row['student_class'] == 'Class 10'
            assert first_row['password'] == 'password123'
            
        finally:
            os.unlink(temp_file)
    
    def test_csv_template_creation(self):
        """Test CSV template creation"""
        columns = ['name', 'roll_no', 'student_class', 'password']
        template = CSVUtils.create_csv_template(columns)
        
        # Parse the template to verify
        template_io = StringIO(template)
        reader = csv.reader(template_io)
        headers = next(reader)
        
        assert headers == columns
    
    def test_temp_file_creation_and_cleanup(self):
        """Test temporary file creation and cleanup"""
        # Create temp file
        file_path, temp_dir = FileUtils.create_temp_file()
        
        assert os.path.exists(file_path)
        assert os.path.exists(temp_dir)
        
        # Write some data
        with open(file_path, 'w') as f:
            f.write("test data")
        
        # Clean up
        FileUtils.cleanup_temp_files(file_path, temp_dir)
        
        assert not os.path.exists(file_path)
        assert not os.path.exists(temp_dir)
    
    def test_student_data_validation_from_csv(self):
        """Test student data validation from CSV data"""
        valid_csv_data = [
            {
                'name': 'John Doe',
                'roll_no': '12345',
                'student_class': 'Class 10',
                'password': 'password123'
            },
            {
                'name': 'Jane Smith',
                'roll_no': '12346',
                'student_class': 'Class 10',
                'password': 'password456'
            }
        ]
        
        invalid_csv_data = [
            {
                'name': '<script>alert("xss")</script>',
                'roll_no': '',
                'student_class': 'Class@#$%',
                'password': '123'
            }
        ]
        
        # Test valid data
        for row in valid_csv_data:
            is_valid, errors = ValidationUtils.validate_student_data(row)
            assert is_valid == True, f"Validation failed for {row}: {errors}"
            assert len(errors) == 0
        
        # Test invalid data
        for row in invalid_csv_data:
            is_valid, errors = ValidationUtils.validate_student_data(row)
            assert is_valid == False
            assert len(errors) > 0
    
    def test_teacher_data_validation_from_csv(self):
        """Test teacher data validation from CSV data"""
        valid_csv_data = [
            {
                'name': 'John Teacher',
                'email': 'john.teacher@school.com',
                'password': 'password123',
                'subject': 'Mathematics'
            }
        ]
        
        invalid_csv_data = [
            {
                'name': '',
                'email': 'invalid-email',
                'password': '123',
                'subject': ''
            }
        ]
        
        # Test valid data
        for row in valid_csv_data:
            is_valid, errors = ValidationUtils.validate_teacher_data(row)
            assert is_valid == True, f"Validation failed for {row}: {errors}"
            assert len(errors) == 0
        
        # Test invalid data
        for row in invalid_csv_data:
            is_valid, errors = ValidationUtils.validate_teacher_data(row)
            assert is_valid == False
            assert len(errors) > 0
    
    def test_file_size_validation(self, client):
        """Test file size validation"""
        # Create a large file (simulate file too large)
        large_data = "x" * (17 * 1024 * 1024)  # 17MB
        
        with tempfile.NamedTemporaryFile(mode='w', suffix='.csv', delete=False) as f:
            f.write(large_data)
            temp_file = f.name
        
        try:
            # This should fail due to file size limit
            with open(temp_file, 'rb') as f:
                response = client.post('/admin/upload-students', 
                                     data={'file': (f, 'large_file.csv')},
                                     content_type='multipart/form-data')
                
                # Should return error for file too large
                assert response.status_code == 413  # Request Entity Too Large
                
        finally:
            os.unlink(temp_file) 