# School Management System

A comprehensive, secure, and professional School Management System built with Flask, PostgreSQL, and modern web technologies.

## 🚀 Features

### Core Functionality
- **Student Management**: Add, edit, delete, and view student information
- **Teacher Management**: Manage teacher profiles and assignments
- **Exam Management**: Track student performance across different exam types
- **Fee Management**: Comprehensive fee tracking and payment status
- **Grade Management**: Subject-wise marks and performance analysis
- **AI-Powered Insights**: Personalized study tips and performance analysis

### Security Features
- **Password Hashing**: Secure bcrypt password hashing
- **SQL Injection Prevention**: Parameterized queries throughout
- **XSS Protection**: Input sanitization and validation
- **Session Security**: Secure session management
- **File Upload Security**: Secure file handling with validation

### Advanced Features
- **Bulk Import/Export**: CSV and Excel file support
- **Monthly Comparison**: Student performance tracking over time
- **Hindi Language Support**: Localized interface and AI tips
- **Responsive Design**: Mobile-friendly interface
- **Real-time Analytics**: Performance dashboards and reports

## 🛠️ Installation

### Prerequisites
- Python 3.8+
- PostgreSQL 12+
- pip (Python package manager)

### Step 1: Clone the Repository
```bash
git clone <repository-url>
cd school-management-system
```

### Step 2: Create Virtual Environment
```bash
python -m venv venv
source venv/bin/activate  # On Windows: venv\Scripts\activate
```

### Step 3: Install Dependencies
```bash
pip install -r requirements.txt
```

### Step 4: Database Setup
1. Create PostgreSQL database:
```sql
CREATE DATABASE school_db;
CREATE USER school_user WITH PASSWORD 'your_secure_password';
GRANT ALL PRIVILEGES ON DATABASE school_db TO school_user;
```

2. Set up environment variables (create `.env` file):
```env
DATABASE_URL=postgresql+psycopg2://school_user:your_secure_password@localhost/school_db
SECRET_KEY=your-super-secret-key-change-this-in-production
ADMIN_USERNAME=admin
ADMIN_PASSWORD=secure_admin_password
FLASK_ENV=development
```

### Step 5: Initialize Database
```bash
# Run database migrations
flask db upgrade

# Add initial subjects
python add_initial_subjects.py
```

### Step 6: Run the Application
```bash
python app.py
```

The application will be available at `http://localhost:5000`

## 🔐 Security Configuration

### Production Deployment
1. **Change Default Credentials**:
   - Update admin username/password in `.env`
   - Use strong, unique passwords
   - Enable HTTPS in production

2. **Database Security**:
   - Use dedicated database user with minimal privileges
   - Enable SSL connections
   - Regular database backups

3. **Application Security**:
   - Set `FLASK_ENV=production`
   - Use strong `SECRET_KEY`
   - Enable `SESSION_COOKIE_SECURE=True` with HTTPS

### Security Best Practices
- Regularly update dependencies
- Monitor application logs
- Implement rate limiting
- Use HTTPS in production
- Regular security audits

## 📊 Usage Guide

### Admin Access
- **URL**: `/admin-login`
- **Default Credentials**: admin / admin123 (change in production)
- **Features**:
  - Add/Edit/Delete students and teachers
  - Manage exam types and subjects
  - View performance reports
  - Export data to CSV/Excel
  - Bulk import students via CSV/Excel

### Teacher Access
- **URL**: `/teacher-login`
- **Features**:
  - Add student marks
  - View class performance
  - Generate reports

### Student Access
- **URL**: `/student-login`
- **Features**:
  - View personal performance
  - Check fee status
  - Access AI study tips
  - Monthly performance comparison

## 📁 Project Structure

```
school-management-system/
├── app.py                 # Main application file
├── config.py             # Configuration management
├── utils.py              # Utility functions and security helpers
├── requirements.txt      # Python dependencies
├── README.md            # This file
├── tests/               # Test suite
│   ├── test_security.py
│   └── test_file_upload.py
├── templates/           # HTML templates
├── static/             # Static files (CSS, JS, images)
├── migrations/         # Database migrations
├── uploads/           # File upload directory
└── scripts/           # Utility scripts
    ├── add_initial_subjects.py
    ├── delete_all_students.py
    └── test_teacher_delete.py
```

## 🧪 Testing

### Run All Tests
```bash
pytest tests/
```

### Run Specific Test Categories
```bash
# Security tests
pytest tests/test_security.py

# File upload tests
pytest tests/test_file_upload.py
```

### Test Coverage
```bash
pytest --cov=app --cov=utils tests/
```

## 📈 Performance Optimization

### Database Optimization
- Indexes on frequently queried columns
- Optimized queries avoiding N+1 problems
- Connection pooling for production

### Application Optimization
- Efficient data loading
- Caching for frequently accessed data
- Optimized file upload handling

## 🔧 Configuration Options

### Environment Variables
| Variable | Description | Default |
|----------|-------------|---------|
| `DATABASE_URL` | PostgreSQL connection string | `postgresql+psycopg2://school_user:Hariom047@localhost/school_db` |
| `SECRET_KEY` | Flask secret key | `dev-secret-key-change-in-production` |
| `ADMIN_USERNAME` | Admin login username | `admin` |
| `ADMIN_PASSWORD` | Admin login password | `admin123` |
| `MAX_CONTENT_LENGTH` | Max file upload size (bytes) | `16777216` (16MB) |
| `UPLOAD_FOLDER` | File upload directory | `uploads` |
| `SESSION_COOKIE_SECURE` | Secure session cookies | `False` (True in production) |

### File Upload Configuration
- **Supported Formats**: CSV, XLSX, XLS
- **Max File Size**: 16MB (configurable)
- **Security**: File type validation, sanitization

## 🚨 Security Fixes Applied

### Critical Security Issues Fixed
1. **SQL Injection Vulnerability**: Fixed in `delete_all_students.py`
2. **Password Security**: Implemented bcrypt hashing
3. **Input Validation**: Added comprehensive input sanitization
4. **File Upload Security**: Secure file handling with validation
5. **Session Security**: Improved session management

### Code Quality Improvements
1. **Error Handling**: Comprehensive error handling throughout
2. **Logging**: Added structured logging for debugging
3. **Code Organization**: Modular utility functions
4. **Testing**: Comprehensive test suite
5. **Documentation**: Improved code documentation

## 📝 API Documentation

### Authentication Endpoints
- `POST /admin-login` - Admin authentication
- `POST /teacher-login` - Teacher authentication
- `POST /student-login` - Student authentication
- `GET /logout` - Logout

### Student Management
- `GET /admin/view-students` - View all students
- `POST /admin/add-student` - Add new student
- `POST /admin/delete-student/<id>` - Delete student
- `GET /admin/download-students` - Export students to CSV

### File Upload
- `POST /admin/upload-students` - Bulk import students via CSV/Excel
- `GET /admin/download-template` - Download CSV template

## 🤝 Contributing

1. Fork the repository
2. Create a feature branch
3. Make your changes
4. Add tests for new functionality
5. Ensure all tests pass
6. Submit a pull request

## 📄 License

This project is licensed under the MIT License - see the LICENSE file for details.

## 🆘 Support

For support and questions:
- Create an issue in the repository
- Check the documentation
- Review the test cases for usage examples

## 🔄 Changelog

### Version 2.0.0 (Current)
- **Security**: Fixed SQL injection vulnerabilities
- **Security**: Implemented password hashing
- **Security**: Added input validation and sanitization
- **Features**: Added comprehensive file upload functionality
- **Testing**: Added comprehensive test suite
- **Performance**: Optimized database queries
- **UI/UX**: Improved responsive design

### Version 1.0.0
- Initial release with basic functionality

## ⚠️ Important Notes

1. **Change Default Credentials**: Always change default admin credentials in production
2. **Database Backups**: Regular backups are essential
3. **Security Updates**: Keep dependencies updated
4. **HTTPS**: Use HTTPS in production environments
5. **Monitoring**: Implement application monitoring and logging

---

**⚠️ Security Notice**: This application has been thoroughly reviewed and secured. However, always follow security best practices in production deployments. 