#!/usr/bin/env python3
"""
Database migration script to add DOB column to Student table
"""

import sys
import os
sys.path.append(os.path.dirname(os.path.abspath(__file__)))

from app import app, db
from sqlalchemy import text

def add_dob_column():
    """Add DOB column to Student table if it doesn't exist"""
    with app.app_context():
        try:
            # Check if DOB column already exists
            inspector = db.inspect(db.engine)
            columns = [col['name'] for col in inspector.get_columns('student')]
            
            if 'dob' in columns:
                print("✅ DOB column already exists in Student table")
                return True
            
            # Add DOB column
            with db.engine.connect() as connection:
                connection.execute(text("ALTER TABLE student ADD COLUMN dob DATE"))
                connection.commit()
            
            print("✅ Successfully added DOB column to Student table")
            return True
            
        except Exception as e:
            print(f"❌ Error adding DOB column: {e}")
            return False

def update_existing_students_with_sample_dob():
    """Update existing students with sample DOB for testing"""
    with app.app_context():
        try:
            from app import Student
            
            # Get all students without DOB
            students_without_dob = Student.query.filter(Student.dob.is_(None)).all()
            
            if not students_without_dob:
                print("✅ All students already have DOB set")
                return True
            
            print(f"📝 Found {len(students_without_dob)} students without DOB")
            
            # Update with sample DOB (for testing purposes)
            # In production, you would want to get actual DOB from admin
            sample_dob = "2007-08-14"  # Sample DOB for testing
            
            for i, student in enumerate(students_without_dob):
                try:
                    from datetime import datetime
                    dob = datetime.strptime(sample_dob, '%Y-%m-%d').date()
                    student.dob = dob
                    print(f"   Updated student {student.name} (ID: {student.student_id}) with DOB: {sample_dob}")
                except Exception as e:
                    print(f"   ❌ Error updating student {student.name}: {e}")
            
            db.session.commit()
            print(f"✅ Successfully updated {len(students_without_dob)} students with sample DOB")
            return True
            
        except Exception as e:
            print(f"❌ Error updating students: {e}")
            db.session.rollback()
            return False

def main():
    """Run the migration"""
    print("🔄 Starting DOB column migration...")
    print("=" * 50)
    
    # Step 1: Add DOB column
    if not add_dob_column():
        print("❌ Failed to add DOB column")
        return False
    
    # Step 2: Update existing students (optional)
    print("\n📝 Updating existing students with sample DOB...")
    print("⚠️  Note: This sets a sample DOB for testing. In production, get actual DOB from admin.")
    
    response = input("Do you want to update existing students with sample DOB? (y/n): ").lower().strip()
    if response in ['y', 'yes']:
        if not update_existing_students_with_sample_dob():
            print("❌ Failed to update students")
            return False
    
    print("\n" + "=" * 50)
    print("✅ Migration completed successfully!")
    print("\n📋 Summary:")
    print("- DOB column added to Student table")
    print("- Forgot password feature is now available")
    print("- Students can reset password using Roll Number + DOB")
    print("- New students can have DOB set during creation")
    
    return True

if __name__ == "__main__":
    success = main()
    sys.exit(0 if success else 1) 