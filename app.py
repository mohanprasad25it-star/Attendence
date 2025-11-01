"""
Unified Attendance Backend
Supports both Excel (your original method) and SQLite database
Choose your storage method in CONFIG
"""

from flask import Flask, render_template, request, jsonify
import pandas as pd
import sqlite3
from datetime import datetime, date
from pathlib import Path

app = Flask(__name__, template_folder='Template')

# ==================== CONFIGURATION ====================
CONFIG = {
    'STORAGE_METHOD': 'database',  # Changed to database for better web integration
    # Use std.xlsx (next to app.py). ExcelStorage will create the file if it doesn't exist.
    'EXCEL_FILE': r'E:\pythoder 1\std.xlsx',
    'SHEET_NAME': 'Sheet1',
    'DATABASE_FILE': 'attendance.db',
    'PRESENT_MARK': 'P',
    'ABSENT_MARK': 'A',
    'OD_MARK': 'OD',  # On Duty mark
    'LEAVE_MARK': 'L',  # Leave
    'LATE_MARK': 'LT',  # Late
    'HALFDAY_MARK': 'HD'  # Half Day
}

# Period timings
PERIODS = [
    {"number": 1, "start": "09:00", "end": "09:45"},
    {"number": 2, "start": "09:45", "end": "10:30"},
    {"number": 3, "start": "10:30", "end": "11:15"},
    {"number": 4, "start": "11:30", "end": "12:15"},
    {"number": 5, "start": "12:15", "end": "13:00"},
    {"number": 6, "start": "13:45", "end": "14:30"},
    {"number": 7, "start": "14:30", "end": "15:15"},
    {"number": 8, "start": "15:15", "end": "16:00"}
]

# ==================== DATABASE METHODS ====================

class DatabaseStorage:
    def __init__(self, db_file):
        self.db_file = db_file
        self.init_db()
    
    def init_db(self):
        """Initialize database tables"""
        conn = sqlite3.connect(self.db_file)
        cursor = conn.cursor()
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS students (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                name TEXT NOT NULL UNIQUE,
                roll_number TEXT,
                class TEXT
            )
        ''')
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS attendance (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                student_id INTEGER NOT NULL,
                date DATE NOT NULL,
                period INTEGER NOT NULL,
                status TEXT NOT NULL CHECK(status IN ('P', 'A', 'OD')),
                FOREIGN KEY (student_id) REFERENCES students(id),
                UNIQUE(student_id, date, period)
            )
        ''')
        
        conn.commit()
        conn.close()
    
    def get_students(self):
        """Get all students"""
        conn = sqlite3.connect(self.db_file)
        df = pd.read_sql_query('SELECT * FROM students ORDER BY name', conn)
        conn.close()
        return df
    
    def add_student(self, name, roll_number='', class_name=''):
        """Add a student"""
        conn = sqlite3.connect(self.db_file)
        cursor = conn.cursor()
        try:
            cursor.execute(
                'INSERT INTO students (name, roll_number, class) VALUES (?, ?, ?)',
                (name, roll_number, class_name)
            )
            conn.commit()
            student_id = cursor.lastrowid
            conn.close()
            return True, f"Added: {name}", student_id
        except sqlite3.IntegrityError:
            conn.close()
            return False, f"Student {name} already exists!", None
    
    def mark_attendance(self, student_name, period, status='P', attendance_date=None):
        """Mark attendance for a student"""
        if attendance_date is None:
            attendance_date = date.today().isoformat()
        
        conn = sqlite3.connect(self.db_file)
        cursor = conn.cursor()
        
        # Find student
        cursor.execute('SELECT id, name FROM students WHERE LOWER(name) = LOWER(?)', (student_name,))
        result = cursor.fetchone()
        
        if not result:
            conn.close()
            return False, "Student not found!", None
        
        student_id, actual_name = result
        
        # Mark attendance
        cursor.execute('''
            INSERT INTO attendance (student_id, date, period, status)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(student_id, date, period) 
            DO UPDATE SET status = ?
        ''', (student_id, attendance_date, period, status, status))
        
        conn.commit()
        conn.close()
        
        return True, f"Marked {actual_name} as {status} for Period {period}", actual_name
    
    def get_today_attendance(self, attendance_date=None):
        """Get attendance for a specific date"""
        if attendance_date is None:
            attendance_date = date.today().isoformat()
        
        conn = sqlite3.connect(self.db_file)
        cursor = conn.cursor()
        
        # Get all students with their attendance
        cursor.execute('''
            SELECT s.id, s.name, s.roll_number, s.class
            FROM students s
            ORDER BY s.name
        ''')
        students = cursor.fetchall()
        
        result = []
        for student in students:
            student_id, name, roll, class_name = student
            
            # Get attendance for all periods
            cursor.execute('''
                SELECT period, status
                FROM attendance
                WHERE student_id = ? AND date = ?
            ''', (student_id, attendance_date))
            
            attendance_records = cursor.fetchall()
            attendance = ['A'] * 8  # Default all absent
            
            for period, status in attendance_records:
                attendance[period - 1] = status
            
            result.append({
                'id': student_id,
                'name': name,
                'roll_number': roll,
                'class': class_name,
                'attendance': attendance
            })
        
        conn.close()
        return result

# ==================== EXCEL METHODS ====================

class ExcelStorage:
    def __init__(self, file_path, sheet_name):
        self.file_path = file_path
        self.sheet_name = sheet_name
        self.df = self.load_file()
    
    def load_file(self):
        """Load Excel file"""
        try:
            df = pd.read_excel(self.file_path, sheet_name=self.sheet_name, engine='openpyxl')
            if 'Name' not in df.columns:
                raise ValueError("Excel must contain 'Name' column")
            return df
        except FileNotFoundError:
            # Create new file with basic structure
            df = pd.DataFrame(columns=['Name', 'Roll Number', 'Class'])
            df.to_excel(self.file_path, sheet_name=self.sheet_name, index=False)
            return df
    
    def save_file(self):
        """Save Excel file"""
        with pd.ExcelWriter(self.file_path, engine='openpyxl', mode='w') as writer:
            self.df.to_excel(writer, sheet_name=self.sheet_name, index=False)
    
    def get_students(self):
        """Get all students"""
        return self.df[['Name', 'Roll Number', 'Class']].copy()
    
    def add_student(self, name, roll_number='', class_name=''):
        """Add a student"""
        if name.lower() in self.df['Name'].str.lower().values:
            return False, f"Student {name} already exists!", None
        
        new_row = pd.DataFrame([{
            'Name': name,
            'Roll Number': roll_number,
            'Class': class_name
        }])
        self.df = pd.concat([self.df, new_row], ignore_index=True)
        self.save_file()
        return True, f"Added: {name}", len(self.df) - 1
    
    def mark_attendance(self, student_name, period, status='P', attendance_date=None):
        """Mark attendance for a student"""
        if attendance_date is None:
            attendance_date = date.today().isoformat()
        
        # Column name for this period on this date
        col_name = f"{attendance_date}_P{period}"
        
        # Ensure column exists
        if col_name not in self.df.columns:
            self.df[col_name] = 'A'
        
        # Find student (case-insensitive)
        mask = self.df['Name'].str.lower() == student_name.lower()
        
        if not mask.any():
            return False, "Student not found!", None
        
        actual_name = self.df.loc[mask, 'Name'].values[0]
        self.df.loc[mask, col_name] = status
        self.save_file()
        
        return True, f"Marked {actual_name} as {status} for Period {period}", actual_name
    
    def get_today_attendance(self, attendance_date=None):
        """Get attendance for a specific date"""
        if attendance_date is None:
            attendance_date = date.today().isoformat()
        
        result = []
        
        for _, row in self.df.iterrows():
            attendance = []
            for period in range(1, 9):
                col_name = f"{attendance_date}_P{period}"
                if col_name in self.df.columns:
                    attendance.append(row.get(col_name, 'A'))
                else:
                    attendance.append('A')
            
            result.append({
                'name': row['Name'],
                'roll_number': row.get('Roll Number', ''),
                'class': row.get('Class', ''),
                'attendance': attendance
            })
        
        return result

# ==================== MAIN APPLICATION ====================

class AttendanceSystem:
    def __init__(self, config):
        self.config = config
        
        if config['STORAGE_METHOD'] == 'database':
            self.storage = DatabaseStorage(config['DATABASE_FILE'])
            print(f"Using Database: {config['DATABASE_FILE']}")
        else:
            self.storage = ExcelStorage(config['EXCEL_FILE'], config['SHEET_NAME'])
            print(f"Using Excel: {config['EXCEL_FILE']}")
    
    def add_student(self, name, roll_number='', class_name=''):
        """Add a student"""
        return self.storage.add_student(name, roll_number, class_name)
    
    def mark_present(self, student_name, period):
        """Mark student present"""
        return self.storage.mark_attendance(student_name, period, 'P')
    
    def mark_absent(self, student_name, period):
        """Mark student absent"""
        return self.storage.mark_attendance(student_name, period, 'A')
    
    def mark_od(self, student_name, period):
        """Mark student on duty"""
        return self.storage.mark_attendance(student_name, period, 'OD')
    
    def get_students(self):
        """Get all students"""
        return self.storage.get_students()
    
    def get_attendance_today(self):
        """Get today's attendance"""
        return self.storage.get_today_attendance()
    
    def display_menu(self):
        """Display interactive menu"""
        today = datetime.now().strftime('%Y-%m-%d %A')
        
        while True:
            print("\n" + "="*60)
            print(f"   STUDENT ATTENDANCE SYSTEM - {today}")
            print("="*60)
            print(f"   Storage: {self.config['STORAGE_METHOD'].upper()}")
            print("="*60)
            print("\n1. Mark Attendance (Single Student)")
            print("2. Mark Attendance (Multiple Students)")
            print("3. Mark OD (On Duty)")
            print("4. View Today's Attendance")
            print("5. Add New Student")
            print("6. View All Students")
            print("7. Change Storage Method")
            print("0. Exit")
            print("="*60)
            
            choice = input("\nEnter choice: ").strip()
            
            if choice == '1':
                self.mark_single_attendance()
            elif choice == '2':
                self.mark_multiple_attendance()
            elif choice == '3':
                self.mark_od_attendance()
            elif choice == '4':
                self.view_today_attendance()
            elif choice == '5':
                self.add_student_interactive()
            elif choice == '6':
                self.view_all_students()
            elif choice == '7':
                self.change_storage_method()
            elif choice == '0':
                print("\nThank you! Goodbye! 👋\n")
                break
            else:
                print("❌ Invalid choice!")
    
    def mark_single_attendance(self):
        """Mark attendance for single student"""
        print("\n--- Mark Single Student Attendance ---")
        
        # Display periods
        print("\nPeriods:")
        for p in PERIODS:
            print(f"  {p['number']}. {p['start']}-{p['end']}")
        
        period = int(input("\nEnter Period (1-8): "))
        if not (1 <= period <= 8):
            print("❌ Invalid period!")
            return
        
        name = input("Enter Student Name: ").strip()
        if not name:
            print("❌ Name cannot be empty!")
            return
        
        success, message, _ = self.mark_present(name, period)
        if success:
            print(f"✓ {message}")
        else:
            print(f"❌ {message}")
    
    def mark_multiple_attendance(self):
        """Mark attendance for multiple students"""
        print("\n--- Mark Multiple Students ---")
        
        # Display periods
        print("\nPeriods:")
        for p in PERIODS:
            print(f"  {p['number']}. {p['start']}-{p['end']}")
        
        period = int(input("\nEnter Period (1-8): "))
        if not (1 <= period <= 8):
            print("❌ Invalid period!")
            return
        
        print("\nEnter student names (blank line to finish):")
        
        while True:
            name = input("Student name: ").strip()
            if not name:
                break
            
            success, message, _ = self.mark_present(name, period)
            if success:
                print(f"  ✓ {message}")
            else:
                print(f"  ❌ {message}")
    
    def mark_od_attendance(self):
        """Mark OD (On Duty) for students"""
        print("\n--- Mark OD (On Duty) ---")
        
        # Display periods
        print("\nPeriods:")
        for p in PERIODS:
            print(f"  {p['number']}. {p['start']}-{p['end']}")
        
        period = int(input("\nEnter Period (1-8): "))
        if not (1 <= period <= 8):
            print("❌ Invalid period!")
            return
        
        print("\nEnter student names (blank line to finish):")
        
        while True:
            name = input("Student name: ").strip()
            if not name:
                break
            
            success, message, _ = self.mark_od(name, period)
            if success:
                print(f"  ✓ {message}")
            else:
                print(f"  ❌ {message}")
    
    def view_today_attendance(self):
        """View today's attendance"""
        print("\n--- Today's Attendance ---")
        attendance = self.get_attendance_today()
        
        if not attendance:
            print("No students found!")
            return
        
        print(f"\n{'Name':<25} P1 P2 P3 P4 P5 P6 P7 P8")
        print("-" * 50)
        
        for student in attendance:
            name = student['name']
            att = ' '.join([f"{s:2}" for s in student['attendance']])
            print(f"{name:<25} {att}")
    
    def add_student_interactive(self):
        """Add student interactively"""
        print("\n--- Add New Student ---")
        name = input("Student Name: ").strip()
        if not name:
            print("❌ Name is required!")
            return
        
        roll = input("Roll Number (optional): ").strip()
        class_name = input("Class (optional): ").strip()
        
        success, message, _ = self.add_student(name, roll, class_name)
        if success:
            print(f"✓ {message}")
        else:
            print(f"❌ {message}")
    
    def view_all_students(self):
        """View all students"""
        print("\n--- All Students ---")
        students = self.get_students()
        
        if students.empty:
            print("No students found!")
            return
        
        print(f"\n{'Name':<30} {'Roll No':<15} {'Class':<10}")
        print("-" * 60)
        
        for _, student in students.iterrows():
            name = student.get('Name', student.get('name', ''))
            roll = student.get('Roll Number', student.get('roll_number', '-'))
            class_name = student.get('Class', student.get('class', '-'))
            print(f"{name:<30} {roll:<15} {class_name:<10}")
    
    def change_storage_method(self):
        """Change storage method"""
        print("\n--- Change Storage Method ---")
        print("1. Database (SQLite)")
        print("2. Excel File")
        choice = input("Select: ").strip()
        
        if choice == '1':
            CONFIG['STORAGE_METHOD'] = 'database'
        elif choice == '2':
            CONFIG['STORAGE_METHOD'] = 'excel'
        else:
            print("❌ Invalid choice!")
            return
        
        # Reinitialize storage
        self.__init__(CONFIG)
        print("✓ Storage method changed!")

# ==================== RUN APPLICATION ====================

# Initialize the attendance system
attendance_system = None

def init_attendance_system():
    global attendance_system
    attendance_system = AttendanceSystem(CONFIG)

# ==================== FLASK ROUTES ====================

@app.route('/')
def index():
    """Render the main attendance page"""
    return render_template('index.html', periods=PERIODS)

@app.route('/api/students', methods=['GET'])
def get_students():
    """Get all students"""
    if attendance_system is None:
        init_attendance_system()
    students = attendance_system.get_students()
    return jsonify(students.to_dict(orient='records'))

@app.route('/api/students', methods=['POST'])
def add_student():
    """Add a new student"""
    if attendance_system is None:
        init_attendance_system()
    
    data = request.json
    if not data or 'name' not in data:
        return jsonify({'success': False, 'message': 'Name is required'}), 400
    
    success, message, _ = attendance_system.add_student(
        data['name'],
        data.get('roll_number', ''),
        data.get('class_name', '')
    )
    return jsonify({'success': success, 'message': message})

@app.route('/api/attendance', methods=['POST'])
def mark_attendance():
    """Mark attendance for a student"""
    if attendance_system is None:
        init_attendance_system()
    
    data = request.json
    if not data or not all(k in data for k in ['student_name', 'period', 'status']):
        return jsonify({'success': False, 'message': 'Missing required fields'}), 400
    
    if data['status'] == 'P':
        success, message, _ = attendance_system.mark_present(data['student_name'], data['period'])
    elif data['status'] == 'A':
        success, message, _ = attendance_system.mark_absent(data['student_name'], data['period'])
    elif data['status'] == 'OD':
        success, message, _ = attendance_system.mark_od(data['student_name'], data['period'])
    else:
        return jsonify({'success': False, 'message': 'Invalid status'}), 400
    
    return jsonify({'success': success, 'message': message})

@app.route('/api/attendance', methods=['GET'])
def get_attendance():
    """Get today's attendance"""
    if attendance_system is None:
        init_attendance_system()
    
    attendance = attendance_system.get_attendance_today()
    return jsonify(attendance)

if __name__ == '__main__':
    init_attendance_system()
    app.run(debug=True, port=5000)
if __name__ == '__main__':
    system = AttendanceSystem(CONFIG)
    system.display_menu()