import pytest
import bcrypt
from flask import session
from utils import SecurityUtils, ValidationUtils
from app import app, db, Student, Teacher

class TestSecurity:
    """Test security-related functionality"""
    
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
    
    def test_password_hashing(self):
        """Test password hashing and verification"""
        password = "test_password123"
        
        # Test hashing
        hashed = SecurityUtils.hash_password(password)
        assert hashed != password
        assert len(hashed) > 0
        
        # Test verification
        assert SecurityUtils.verify_password(password, hashed) == True
        assert SecurityUtils.verify_password("wrong_password", hashed) == False
        assert SecurityUtils.verify_password("", hashed) == False
        assert SecurityUtils.verify_password(password, "") == False
    
    def test_input_sanitization(self):
        """Test input sanitization to prevent XSS"""
        malicious_input = "<script>alert('xss')</script>"
        sanitized = SecurityUtils.sanitize_input(malicious_input)
        
        assert "<script>" not in sanitized
        assert "alert" not in sanitized
        assert "xss" in sanitized  # Should preserve safe content
        
        # Test empty input
        assert SecurityUtils.sanitize_input("") == ""
        assert SecurityUtils.sanitize_input(None) == ""
    
    def test_email_validation(self):
        """Test email validation"""
        valid_emails = [
            "test@example.com",
            "user.name@domain.co.uk",
            "user+tag@example.org"
        ]
        
        invalid_emails = [
            "invalid-email",
            "@example.com",
            "user@",
            "user@.com",
            ""
        ]
        
        for email in valid_emails:
            assert SecurityUtils.validate_email(email) == True
        
        for email in invalid_emails:
            assert SecurityUtils.validate_email(email) == False
    
    def test_student_id_validation(self):
        """Test student ID format validation"""
        valid_ids = [
            "SCH2025001",
            "SCH2024123",
            "SCH2024001"
        ]
        
        invalid_ids = [
            "SCH202501",  # Too short
            "SCH20250001",  # Too long
            "ABC2025001",  # Wrong prefix
            "SCH2025ABC",  # Wrong suffix
            ""
        ]
        
        for student_id in valid_ids:
            assert SecurityUtils.validate_student_id(student_id) == True
        
        for student_id in invalid_ids:
            assert SecurityUtils.validate_student_id(student_id) == False
    
    def test_student_data_validation(self):
        """Test student data validation"""
        valid_data = {
            'name': 'John Doe',
            'roll_no': '12345',
            'student_class': 'Class 10',
            'password': 'password123'
        }
        
        invalid_data = {
            'name': '<script>alert("xss")</script>',
            'roll_no': '',
            'student_class': 'Class@#$%',
            'password': '123'
        }
        
        # Test valid data
        is_valid, errors = ValidationUtils.validate_student_data(valid_data)
        assert is_valid == True
        assert len(errors) == 0
        
        # Test invalid data
        is_valid, errors = ValidationUtils.validate_student_data(invalid_data)
        assert is_valid == False
        assert len(errors) > 0
    
    def test_teacher_data_validation(self):
        """Test teacher data validation"""
        valid_data = {
            'name': 'Jane Smith',
            'email': 'jane.smith@school.com',
            'password': 'password123',
            'subject': 'Mathematics'
        }
        
        invalid_data = {
            'name': '',
            'email': 'invalid-email',
            'password': '123',
            'subject': ''
        }
        
        # Test valid data
        is_valid, errors = ValidationUtils.validate_teacher_data(valid_data)
        assert is_valid == True
        assert len(errors) == 0
        
        # Test invalid data
        is_valid, errors = ValidationUtils.validate_teacher_data(invalid_data)
        assert is_valid == False
        assert len(errors) > 0
    
    def test_sql_injection_prevention(self, client):
        """Test SQL injection prevention in student login"""
        # Create a test student
        with app.app_context():
            student = Student(
                student_id='SCH2025001',
                name='Test Student',
                roll_no='12345',
                student_class='Class 10',
                password='password123'
            )
            db.session.add(student)
            db.session.commit()
        
        # Test normal login
        response = client.post('/student-login', data={
            'student_id': 'SCH2025001',
            'password': 'password123'
        }, follow_redirects=True)
        
        assert response.status_code == 200
        
        # Test SQL injection attempt
        response = client.post('/student-login', data={
            'student_id': "SCH2025001' OR '1'='1",
            'password': 'password123'
        }, follow_redirects=True)
        
        # Should not allow login with SQL injection
        assert b'Invalid student ID or password' in response.data
    
    def test_xss_prevention(self, client):
        """Test XSS prevention in forms"""
        # Test admin login with XSS attempt
        response = client.post('/admin-login', data={
            'username': '<script>alert("xss")</script>',
            'password': 'admin123'
        }, follow_redirects=True)
        
        # Should not execute script
        assert b'<script>' not in response.data
    
    def test_session_security(self, client):
        """Test session security"""
        # Test admin login
        response = client.post('/admin-login', data={
            'username': 'admin',
            'password': 'admin123'
        }, follow_redirects=True)
        
        # Check session is set
        with client.session_transaction() as sess:
            assert 'user' in sess
            assert sess['user'] == 'admin'
        
        # Test logout
        response = client.get('/logout', follow_redirects=True)
        
        # Check session is cleared
        with client.session_transaction() as sess:
            assert 'user' not in sess
    
    def test_unauthorized_access(self, client):
        """Test unauthorized access prevention"""
        # Try to access admin dashboard without login
        response = client.get('/admin-dashboard', follow_redirects=True)
        
        # Should redirect to login
        assert b'admin-login' in response.data or b'login' in response.data.lower()
        
        # Try to access teacher dashboard without login
        response = client.get('/teacher-dashboard', follow_redirects=True)
        
        # Should redirect to login
        assert b'teacher-login' in response.data or b'login' in response.data.lower()
        
        # Try to access student dashboard without login
        response = client.get('/student-dashboard', follow_redirects=True)
        
        # Should redirect to login
        assert b'student-login' in response.data or b'login' in response.data.lower() 