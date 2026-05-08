import pytest
from app import app, db, Student, Subject, ExamType
from flask import session
from datetime import datetime

@pytest.fixture
def client():
    app.config['TESTING'] = True
    app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///:memory:'
    app.config['WTF_CSRF_ENABLED'] = False
    with app.test_client() as client:
        with app.app_context():
            db.create_all()
            # Setup minimal data
            student = Student(
                student_id='SCH2025001',
                name='Test Student',
                roll_no='12345',
                student_class='11A',
                password='password123',
                dob=datetime(2007, 1, 1).date(),
                stream='Mathematics'
            )
            db.session.add(student)
            subject = Subject(name='Mathematics')
            db.session.add(subject)
            exam_type = ExamType(name='Final')
            db.session.add(exam_type)
            db.session.commit()
            # Add marks for two academic years
            from app import create_subject_model
            MathMarks = create_subject_model('Mathematics')
            db.session.add(MathMarks(
                student_id=student.id,
                student_class='11A',
                exam_type='Final',
                marks=95,
                academic_year='2023-2024'
            ))
            db.session.add(MathMarks(
                student_id=student.id,
                student_class='11A',
                exam_type='Final',
                marks=85,
                academic_year='2024-2025'
            ))
            db.session.commit()
            yield client
            db.drop_all()

def login_student(client):
    with client.session_transaction() as sess:
        sess['user'] = 'student'
        # Get student id
        student = Student.query.filter_by(student_id='SCH2025001').first()
        sess['student_id'] = student.id
        sess['student_name'] = student.name

def test_academic_year_dropdown_and_filter(client):
    login_student(client)
    # Access dashboard without specifying academic year (should default to latest)
    response = client.get('/student-dashboard')
    assert response.status_code == 200
    assert b'2024-2025' in response.data or b'2023-2024' in response.data
    # Check both years are in dropdown
    assert b'2023-2024' in response.data
    assert b'2024-2025' in response.data
    # Now select 2023-2024
    response = client.get('/student-dashboard?academic_year=2023-2024')
    assert response.status_code == 200
    # Should show marks for 2023-2024 (95)
    assert b'95' in response.data
    # Should not show 85 (from 2024-2025) in marks table for this year
    assert b'85' not in response.data
    # Now select 2024-2025
    response = client.get('/student-dashboard?academic_year=2024-2025')
    assert response.status_code == 200
    # Should show marks for 2024-2025 (85)
    assert b'85' in response.data
    assert b'95' not in response.data 