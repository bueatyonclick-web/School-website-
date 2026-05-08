from app import app, db
from sqlalchemy import inspect, text

with app.app_context():
    insp = inspect(db.engine)
    cols = [col['name'] for col in insp.get_columns('fee_status')]
    print('Columns:', cols)
    if 'academic_year' not in cols:
        db.session.execute(text('ALTER TABLE fee_status ADD COLUMN academic_year VARCHAR(9)'))
        db.session.commit()
        print('academic_year column added.')
    else:
        print('academic_year column already exists.') 