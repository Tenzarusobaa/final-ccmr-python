import os
import pandas as pd
import mysql.connector
from mysql.connector import Error
from flask import Flask, request, jsonify, send_from_directory
from flask_cors import CORS
from werkzeug.utils import secure_filename
import traceback
from datetime import datetime
from dotenv import load_dotenv

# Load environment variables
load_dotenv()

app = Flask(__name__)
CORS(app)  # Enable CORS for all routes

# Configuration
UPLOAD_FOLDER = 'uploads'
ALLOWED_EXTENSIONS = {'xlsx', 'xls', 'csv'}
MAX_FILE_SIZE = 10 * 1024 * 1024  # 10MB

app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
app.config['MAX_CONTENT_LENGTH'] = MAX_FILE_SIZE

# Database configuration from .env
DB_CONFIG = {
    'host': os.getenv('CCMRHOST', 'localhost'),
    'port': os.getenv('CCMRPORT', '3306'),
    'user': os.getenv('CCMRUSER', 'root'),
    'password': os.getenv('CCMRPASSWORD', ''),
    'database': os.getenv('CCMRDATABASE', 'db_ccmr')
}

# Ensure upload folder exists
os.makedirs(UPLOAD_FOLDER, exist_ok=True)

def allowed_file(filename):
    return '.' in filename and filename.rsplit('.', 1)[1].lower() in ALLOWED_EXTENSIONS

def get_db_connection():
    """Create and return a database connection"""
    try:
        connection = mysql.connector.connect(**DB_CONFIG)
        return connection
    except Error as e:
        print(f"Error connecting to MySQL: {e}")
        return None

def validate_student_data(row, row_num):
    """Validate individual student record"""
    errors = []
    
    # Required fields validation
    required_fields = ['ID Number', 'Student Name', 'School Year and Semester']
    for field in required_fields:
        if pd.isna(row.get(field, '')) or str(row[field]).strip() == '':
            errors.append(f"Row {row_num}: {field} is required")
    
    # ID Number validation
    id_number = str(row.get('ID Number', '')).strip()
    if id_number and len(id_number) > 20:
        errors.append(f"Row {row_num}: ID Number exceeds 20 characters")
    
    # Student Name validation
    student_name = str(row.get('Student Name', '')).strip()
    if student_name and len(student_name) > 100:
        errors.append(f"Row {row_num}: Student Name exceeds 100 characters")
    
    # Grade Level validation
    grade_level = row.get('Grade Level')
    if not pd.isna(grade_level):
        try:
            grade_level_str = str(float(grade_level)) if grade_level else None
        except:
            errors.append(f"Row {row_num}: Invalid Grade Level format")
    
    # Birthdate validation
    birthdate = row.get('Birthdate')
    if not pd.isna(birthdate):
        try:
            # Try to parse date if it's a string
            if isinstance(birthdate, str):
                datetime.strptime(birthdate.split()[0], '%Y-%m-%d')
            elif isinstance(birthdate, datetime):
                # Already a datetime object
                pass
            elif isinstance(birthdate, pd.Timestamp):
                # Pandas timestamp
                pass
        except:
            errors.append(f"Row {row_num}: Invalid Birthdate format. Use YYYY-MM-DD")
    
    # School Year validation
    school_year = str(row.get('School Year and Semester', '')).strip()
    if school_year and not pd.isna(school_year):
        # Expected format: 2025-2026-1
        parts = str(school_year).split('-')
        if len(parts) != 3:
            errors.append(f"Row {row_num}: Invalid School Year format. Use YYYY-YYYY-S (e.g., 2025-2026-1)")
    
    return errors

def process_excel_file(file_path):
    """Process Excel file and return data for database insertion"""
    try:
        # Read Excel file
        df = pd.read_excel(file_path)
        
        # Print column names for debugging
        print("Raw columns in file:", df.columns.tolist())
        print("Number of columns:", len(df.columns))
        
        # Clean column names (strip whitespace and normalize)
        df.columns = df.columns.str.strip()
        
        # Print cleaned column names
        print("Cleaned columns:", df.columns.tolist())
        
        # Check for duplicate columns and rename them
        seen_columns = {}
        new_columns = []
        for col in df.columns:
            if col in seen_columns:
                seen_columns[col] += 1
                new_col = f"{col}_{seen_columns[col]}"
                new_columns.append(new_col)
                print(f"Duplicate column '{col}' renamed to '{new_col}'")
            else:
                seen_columns[col] = 0
                new_columns.append(col)
        
        # If we found duplicates, rename the columns
        if any(suffix > 0 for suffix in seen_columns.values()):
            df.columns = new_columns
            print("New columns after renaming duplicates:", df.columns.tolist())
        
        # Now try to find the correct School Year and Semester column
        school_year_columns = []
        for col in df.columns:
            if 'School Year' in col or 'Semester' in col:
                school_year_columns.append(col)
                print(f"Found School Year related column: '{col}'")
        
        if not school_year_columns:
            return [], ["No 'School Year and Semester' column found in the file"], {}
        
        # Use the first School Year column we found
        school_year_col = school_year_columns[0]
        print(f"Using column '{school_year_col}' for School Year and Semester")
        
        # Rename it to standard name for processing
        df.rename(columns={school_year_col: 'School Year and Semester'}, inplace=True)
        
        # Print sample data for debugging
        print("Sample data (first 3 rows):")
        for i, row in df.head(3).iterrows():
            print(f"Row {i}: ID={row.get('ID Number', 'N/A')}, Name={row.get('Student Name', 'N/A')}, Semester={row.get('School Year and Semester', 'N/A')}")
        
        # Ensure required columns exist
        required_columns = ['ID Number', 'Student Name', 'School Year and Semester']
        missing_columns = [col for col in required_columns if col not in df.columns]
        
        if missing_columns:
            return [], [f"Missing required columns: {', '.join(missing_columns)}"], {}
        
        # Process each row
        processed_data = []
        all_errors = []
        successful_rows = 0
        failed_rows = 0
        
        for index, row in df.iterrows():
            row_num = index + 2  # +2 because Excel rows start at 1 and header is row 1
            
            # Validate row
            errors = validate_student_data(row, row_num)
            
            if errors:
                all_errors.extend(errors)
                failed_rows += 1
                continue
            
            # Prepare data for insertion
            student_data = {
                'sd_id_number': str(row.get('ID Number', '')).strip(),
                'sd_student_name': str(row.get('Student Name', '')).strip(),
                'sd_strand': str(row.get('Strand', '')).strip() if not pd.isna(row.get('Strand', '')) else None,
                'sd_grade_level': str(int(float(row.get('Grade Level', 0)))) if not pd.isna(row.get('Grade Level', '')) else None,
                'sd_section': str(row.get('Section', '')).strip() if not pd.isna(row.get('Section', '')) else None,
                'sd_religion': str(row.get('Religion', '')).strip() if not pd.isna(row.get('Religion', '')) else None,
                'sd_previous_school': str(row.get('Previous School', '')).strip() if not pd.isna(row.get('Previous School', '')) else None,
                'sd_gender': str(row.get('Gender', '')).strip() if not pd.isna(row.get('Gender', '')) else None,
                'sd_status': str(row.get('Status', 'Active')).strip() if not pd.isna(row.get('Status', '')) else 'Active',
                'sd_birthdate': None,
                'sd_school_year_sem': 0,  # Default value - you said not to use this
                'sd_school_year_semesterr': None
            }
            
            # Parse birthdate
            birthdate = row.get('Birthdate')
            if not pd.isna(birthdate):
                try:
                    if isinstance(birthdate, datetime):
                        student_data['sd_birthdate'] = birthdate.date()
                    elif isinstance(birthdate, str):
                        student_data['sd_birthdate'] = datetime.strptime(birthdate.split()[0], '%Y-%m-%d').date()
                    elif isinstance(birthdate, pd.Timestamp):
                        student_data['sd_birthdate'] = birthdate.date()
                except Exception as e:
                    print(f"Row {row_num}: Could not parse birthdate {birthdate}: {e}")
            
            # Parse school year
            school_year = str(row.get('School Year and Semester', '')).strip()
            if school_year and not pd.isna(school_year):
                student_data['sd_school_year_semesterr'] = school_year
            else:
                # Skip if school year is missing
                all_errors.append(f"Row {row_num}: School Year and Semester is required")
                failed_rows += 1
                continue
            
            processed_data.append(student_data)
            successful_rows += 1
        
        summary = {
            'total_records': len(df),
            'successful_imports': successful_rows,
            'failed_imports': failed_rows,
            'validation_errors': all_errors[:10]  # Return first 10 errors only
        }
        
        print(f"Processed {successful_rows} successful rows, {failed_rows} failed rows")
        
        return processed_data, all_errors, summary
        
    except Exception as e:
        error_msg = f"Error processing file: {str(e)}"
        print(traceback.format_exc())
        return [], [error_msg], {}

def insert_student_data(student_data_list):
    """Insert student data into database"""
    connection = get_db_connection()
    if not connection:
        return False, "Database connection failed"
    
    cursor = None
    try:
        cursor = connection.cursor()
        
        # Check for duplicate records (same ID and semester)
        insert_count = 0
        duplicate_count = 0
        
        for student in student_data_list:
            # Check if record already exists
            check_query = """
            SELECT COUNT(*) FROM tbl_student_data 
            WHERE sd_id_number = %s AND sd_school_year_semesterr = %s
            """
            
            cursor.execute(check_query, (student['sd_id_number'], student['sd_school_year_semesterr']))
            exists = cursor.fetchone()[0] > 0
            
            if not exists:
                # Insert new record - using sd_school_year_semesterr, not sd_school_year_sem
                insert_query = """
                INSERT INTO tbl_student_data 
                (sd_id_number, sd_student_name, sd_strand, sd_grade_level, sd_section, 
                 sd_religion, sd_previous_school, sd_gender, sd_status, sd_birthdate, 
                 sd_school_year_sem, sd_school_year_semesterr)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """
                
                values = (
                    student['sd_id_number'],
                    student['sd_student_name'],
                    student['sd_strand'],
                    student['sd_grade_level'],
                    student['sd_section'],
                    student['sd_religion'],
                    student['sd_previous_school'],
                    student['sd_gender'],
                    student['sd_status'],
                    student['sd_birthdate'],
                    0,  # sd_school_year_sem is set to 0 (default)
                    student['sd_school_year_semesterr']
                )
                
                cursor.execute(insert_query, values)
                insert_count += 1
            else:
                duplicate_count += 1
                print(f"Duplicate found: ID {student['sd_id_number']}, Semester {student['sd_school_year_semesterr']}")
        
        connection.commit()
        return True, f"Successfully inserted {insert_count} records. Skipped {duplicate_count} duplicates."
        
    except Error as e:
        connection.rollback()
        return False, f"Database error: {str(e)}"
    except Exception as e:
        connection.rollback()
        return False, f"Unexpected error: {str(e)}"
    finally:
        if cursor:
            cursor.close()
        if connection:
            connection.close()

@app.route('/api/import-students', methods=['POST'])
def import_students():
    """Handle Excel file upload and import"""
    # Check if file was uploaded
    if 'file' not in request.files:
        return jsonify({'success': False, 'message': 'No file uploaded'}), 400
    
    file = request.files['file']
    
    # Check if file is empty
    if file.filename == '':
        return jsonify({'success': False, 'message': 'No file selected'}), 400
    
    # Check file extension
    if not allowed_file(file.filename):
        return jsonify({'success': False, 'message': 'Invalid file type. Please upload Excel (.xlsx, .xls) or CSV (.csv) files'}), 400
    
    try:
        # Secure filename and save
        filename = secure_filename(file.filename)
        file_path = os.path.join(app.config['UPLOAD_FOLDER'], filename)
        file.save(file_path)
        
        # Process the file
        student_data, errors, summary = process_excel_file(file_path)
        
        if errors and len(errors) > 0:
            print(f"Validation errors: {errors[:5]}")  # Log first 5 errors
        
        # Insert into database if there's valid data
        if student_data:
            success, db_message = insert_student_data(student_data)
            
            if success:
                response = {
                    'success': True,
                    'message': 'Import completed successfully',
                    'summary': summary,
                    'errors': errors[:10]  # Return first 10 errors only
                }
                return jsonify(response)
            else:
                return jsonify({
                    'success': False,
                    'message': db_message,
                    'summary': summary,
                    'errors': errors[:10]
                }), 500
        else:
            return jsonify({
                'success': False,
                'message': 'No valid data found in file',
                'summary': summary,
                'errors': errors[:10]
            }), 400
            
    except Exception as e:
        print(f"Error during import: {str(e)}")
        print(traceback.format_exc())
        return jsonify({
            'success': False,
            'message': f'Import failed: {str(e)}'
        }), 500

@app.route('/api/health', methods=['GET'])
def health_check():
    """Health check endpoint"""
    return jsonify({'status': 'healthy', 'service': 'student-import-api'})

@app.route('/')
def index():
    """Root endpoint"""
    return jsonify({
        'service': 'Student Data Import API',
        'version': '1.0',
        'endpoints': {
            'POST /api/import-students': 'Import student data from Excel',
            'GET /api/health': 'Health check'
        }
    })

if __name__ == '__main__':
    # Run on port 5001 as specified in frontend
    app.run(host='0.0.0.0', port=5001, debug=True)