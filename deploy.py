#!/usr/bin/env python3
"""
Deployment script for School Management System
Handles production deployment and security checks
"""

import os
import sys
import subprocess
import argparse
import secrets
import string
from pathlib import Path

def generate_secret_key():
    """Generate a secure secret key"""
    alphabet = string.ascii_letters + string.digits + string.punctuation
    return ''.join(secrets.choice(alphabet) for _ in range(50))

def check_requirements():
    """Check if all requirements are met"""
    print("🔍 Checking deployment requirements...")
    
    # Check Python version
    if sys.version_info < (3, 8):
        print("❌ Python 3.8+ is required")
        return False
    
    # Check if PostgreSQL is available
    try:
        import psycopg2
        print("✅ PostgreSQL driver available")
    except ImportError:
        print("❌ PostgreSQL driver not found. Install with: pip install psycopg2-binary")
        return False
    
    # Check if required packages are installed
    required_packages = [
        'flask', 'flask_sqlalchemy', 'flask_migrate', 
        'bcrypt', 'pandas', 'openpyxl'
    ]
    
    for package in required_packages:
        try:
            __import__(package)
            print(f"✅ {package} available")
        except ImportError:
            print(f"❌ {package} not found")
            return False
    
    print("✅ All requirements met")
    return True

def create_env_file():
    """Create .env file with secure defaults"""
    env_file = Path('.env')
    
    if env_file.exists():
        print("⚠️  .env file already exists. Skipping creation.")
        return True
    
    print("📝 Creating .env file...")
    
    env_content = f"""# Database Configuration
DATABASE_URL=postgresql+psycopg2://school_user:your_secure_password@localhost/school_db

# Flask Configuration
SECRET_KEY={generate_secret_key()}
FLASK_ENV=production
FLASK_DEBUG=False

# Admin Credentials (CHANGE THESE!)
ADMIN_USERNAME=admin
ADMIN_PASSWORD=change_this_password_immediately

# File Upload Configuration
MAX_CONTENT_LENGTH=16777216
UPLOAD_FOLDER=uploads
ALLOWED_EXTENSIONS=csv,xlsx,xls

# Security Configuration
SESSION_COOKIE_SECURE=True
SESSION_COOKIE_HTTPONLY=True
PERMANENT_SESSION_LIFETIME=3600
"""
    
    try:
        with open(env_file, 'w') as f:
            f.write(env_content)
        print("✅ .env file created successfully")
        print("⚠️  IMPORTANT: Change the admin password in .env file!")
        return True
    except Exception as e:
        print(f"❌ Error creating .env file: {e}")
        return False

def setup_database():
    """Setup database and run migrations"""
    print("🗄️  Setting up database...")
    
    try:
        # Run database migrations
        result = subprocess.run(['flask', 'db', 'upgrade'], 
                              capture_output=True, text=True, check=True)
        print("✅ Database migrations completed")
        
        # Add initial subjects
        result = subprocess.run([sys.executable, 'add_initial_subjects.py'], 
                              capture_output=True, text=True, check=True)
        print("✅ Initial subjects added")
        
        return True
    except subprocess.CalledProcessError as e:
        print(f"❌ Database setup failed: {e}")
        if e.stderr:
            print(f"Error details: {e.stderr}")
        return False

def run_security_checks():
    """Run security checks"""
    print("🔒 Running security checks...")
    
    # Check for hardcoded credentials
    with open('app.py', 'r') as f:
        content = f.read()
        if 'admin123' in content:
            print("⚠️  Warning: Hardcoded admin password found in app.py")
        if 'supersecretkey' in content:
            print("⚠️  Warning: Default secret key found in app.py")
    
    # Check if .env file exists
    if not Path('.env').exists():
        print("❌ .env file not found. Run with --create-env to create it.")
        return False
    
    # Check if uploads directory exists
    uploads_dir = Path('uploads')
    if not uploads_dir.exists():
        uploads_dir.mkdir()
        print("✅ Created uploads directory")
    
    print("✅ Security checks completed")
    return True

def run_tests():
    """Run tests to ensure everything works"""
    print("🧪 Running tests...")
    
    try:
        result = subprocess.run([sys.executable, 'run_tests.py', '--coverage'], 
                              capture_output=True, text=True, check=True)
        print("✅ All tests passed")
        return True
    except subprocess.CalledProcessError as e:
        print(f"❌ Tests failed: {e}")
        if e.stderr:
            print(f"Test errors: {e.stderr}")
        return False

def create_production_config():
    """Create production configuration"""
    print("⚙️  Creating production configuration...")
    
    # Create uploads directory
    uploads_dir = Path('uploads')
    uploads_dir.mkdir(exist_ok=True)
    
    # Create logs directory
    logs_dir = Path('logs')
    logs_dir.mkdir(exist_ok=True)
    
    # Create .gitignore if it doesn't exist
    gitignore_file = Path('.gitignore')
    if not gitignore_file.exists():
        gitignore_content = """# Environment variables
.env

# Database
*.db
*.sqlite

# Logs
logs/
*.log

# Uploads
uploads/

# Python
__pycache__/
*.py[cod]
*$py.class
*.so
.Python
env/
venv/
ENV/

# Coverage
htmlcov/
.coverage

# IDE
.vscode/
.idea/
"""
        with open(gitignore_file, 'w') as f:
            f.write(gitignore_content)
        print("✅ .gitignore created")
    
    print("✅ Production configuration completed")
    return True

def main():
    parser = argparse.ArgumentParser(description="Deploy School Management System")
    parser.add_argument("--check-only", action="store_true", help="Only run checks, don't deploy")
    parser.add_argument("--create-env", action="store_true", help="Create .env file")
    parser.add_argument("--skip-tests", action="store_true", help="Skip running tests")
    parser.add_argument("--force", action="store_true", help="Force deployment even if checks fail")
    
    args = parser.parse_args()
    
    print("🚀 School Management System Deployment")
    print("=" * 50)
    
    # Check requirements
    if not check_requirements() and not args.force:
        print("❌ Requirements check failed. Use --force to continue anyway.")
        return 1
    
    # Create .env file if requested
    if args.create_env:
        if not create_env_file():
            return 1
    
    # Run security checks
    if not run_security_checks() and not args.force:
        print("❌ Security checks failed. Use --force to continue anyway.")
        return 1
    
    # Create production configuration
    if not create_production_config():
        return 1
    
    if args.check_only:
        print("\n✅ Check-only mode completed successfully!")
        return 0
    
    # Setup database
    if not setup_database():
        return 1
    
    # Run tests
    if not args.skip_tests:
        if not run_tests():
            print("❌ Tests failed. Use --skip-tests to continue anyway.")
            return 1
    
    print("\n🎉 Deployment completed successfully!")
    print("\n📋 Next steps:")
    print("1. Update admin credentials in .env file")
    print("2. Configure your web server (nginx, Apache)")
    print("3. Set up SSL certificate for HTTPS")
    print("4. Configure database backups")
    print("5. Set up monitoring and logging")
    print("\n🚀 Start the application with: python app.py")
    
    return 0

if __name__ == "__main__":
    sys.exit(main()) 