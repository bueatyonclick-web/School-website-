#!/usr/bin/env python3
"""
Script to add initial subjects to the database
Run this script to populate the subjects table with common school subjects
"""

from app import app, db, Subject
from sqlalchemy.exc import IntegrityError

def add_initial_subjects():
    """Add common school subjects to the database"""
    
    # Common subjects
    subjects = [
        "English",
        "Mathematics", 
        "Science",
        "Physics",
        "Chemistry",
        "Biology",
        "History",
        "Geography",
        "Civics",
        "Economics",
        "Computer Science",
        "Physical Education",
        "Art",
        "Music",
        "Hindi",
        "Sanskrit",
        "French",
        "Spanish",
        "Social Science",
    ]
    
    with app.app_context():
        # Check if subjects already exist
        existing_subjects = Subject.query.all()
        existing_names = [s.name.lower() for s in existing_subjects]
        
        added_count = 0
        for subject_name in subjects:
            if subject_name.lower() not in existing_names:
                try:
                    subject = Subject(name=subject_name)
                    db.session.add(subject)
                    db.session.commit()
                    added_count += 1
                    print(f"✅ Added subject: {subject_name}")
                except IntegrityError:
                    db.session.rollback()
                    print(f"⚠️  Subject already exists: {subject_name}")
            else:
                print(f"ℹ️  Subject already exists: {subject_name}")
        
        print(f"\n📊 Summary:")
        print(f"   - Added {added_count} new subjects")
        
        # Show all subjects
        all_subjects = Subject.query.order_by(Subject.name).all()
        print(f"   - Total subjects in database: {len(all_subjects)}")
        
        if all_subjects:
            print("\n📚 All subjects in database:")
            for subject in all_subjects:
                print(f"   • {subject.name} (ID: {subject.id})")
        else:
            print("\n❌ No subjects found in database!")

if __name__ == "__main__":
    add_initial_subjects() 