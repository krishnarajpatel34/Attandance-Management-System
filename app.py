from flask import Flask, render_template, request, redirect, url_for, flash, send_file
from flask_sqlalchemy import SQLAlchemy
from sqlalchemy.exc import OperationalError
from datetime import datetime, date
import io
from reportlab.lib.pagesizes import A4
from reportlab.pdfgen import canvas
from dateutil import parser
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

app = Flask(__name__)
app.config['SQLALCHEMY_DATABASE_URI'] = 'sqlite:///attendance.db'
app.config['SQLALCHEMY_TRACK_MODIFICATIONS'] = False
app.config['SECRET_KEY'] = 'change-this-secret'

db = SQLAlchemy(app)

class Student(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    roll_no = db.Column(db.String(50), unique=True, nullable=False)
    name = db.Column(db.String(200), nullable=False)
    program = db.Column(db.String(200), nullable=True)

    def __repr__(self):
        return f"<Student {self.roll_no} - {self.name}>"

class Subject(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    name = db.Column(db.String(200), unique=True, nullable=False)
    code = db.Column(db.String(50), nullable=True)

    def __repr__(self):
        return f"<Subject {self.name}>"

class Attendance(db.Model):
    id = db.Column(db.Integer, primary_key=True)
    student_id = db.Column(db.Integer, db.ForeignKey('student.id'), nullable=False)
    subject_id = db.Column(db.Integer, db.ForeignKey('subject.id'), nullable=True)
    date = db.Column(db.Date, nullable=False)
    present = db.Column(db.Boolean, nullable=False, default=True)

    student = db.relationship('Student', backref=db.backref('attendances', lazy=True))
    subject = db.relationship('Subject', backref=db.backref('attendances', lazy=True))

    __table_args__ = (
        db.UniqueConstraint('student_id', 'date', 'subject_id', name='unique_student_date_subject'),
    )

# Initialize DB helper
@app.cli.command('init-db')
def init_db():
    """Run `flask init-db` to create the database."""
    db.create_all()
    print('Initialized the database.')

@app.route('/')
def index():
    return redirect(url_for('attendance_register'))

# Student registration page
@app.route('/register', methods=['GET', 'POST'])
def register_student():
    if request.method == 'POST':
        roll_no = request.form.get('roll_no').strip()
        name = request.form.get('name').strip()
        program = request.form.get('program').strip()
        if not roll_no or not name:
            flash('Roll number and name are required.', 'error')
            return redirect(url_for('register_student'))
        # Check duplicate roll
        if Student.query.filter_by(roll_no=roll_no).first():
            flash('A student with that roll number already exists.', 'error')
            return redirect(url_for('register_student'))
        student = Student(roll_no=roll_no, name=name, program=program)
        db.session.add(student)
        db.session.commit()
        flash('Student registered successfully.', 'success')
        return redirect(url_for('register_student'))
    return render_template('register_student.html')

# Student deregister page
@app.route('/deregister', methods=['GET', 'POST'])
def deregister_student():
    if request.method == 'POST':
        action = request.form.get('action')
        
        if action == 'delete':
            student_id = request.form.get('student_id')
            student = Student.query.get(student_id)
            
            if not student:
                flash('Student not found.', 'error')
                return redirect(url_for('deregister_student'))
            
            # Delete associated attendance records
            Attendance.query.filter_by(student_id=student_id).delete()
            # Delete student
            db.session.delete(student)
            db.session.commit()
            flash(f'Student {student.name} (Roll No: {student.roll_no}) has been removed successfully.', 'success')
            return redirect(url_for('deregister_student'))
    
    students = Student.query.order_by(Student.roll_no).all()
    return render_template('deregister_student.html', students=students)

# Attendance login page
@app.route('/login', methods=['GET', 'POST'])
def attendance_login():
    if request.method == 'POST':
        roll_no = request.form.get('roll_no').strip()
        if not roll_no:
            flash('Please enter roll number.', 'error')
            return redirect(url_for('attendance_login'))
        student = Student.query.filter_by(roll_no=roll_no).first()
        if not student:
            flash('Student not found. Please register first.', 'error')
            return redirect(url_for('attendance_login'))
        subject_id = request.form.get('subject_id')
        try:
            subject_id = int(subject_id) if subject_id else None
        except Exception:
            subject_id = None

        today = date.today()
        existing = Attendance.query.filter_by(student_id=student.id, date=today, subject_id=subject_id).first()
        if existing:
            # Update existing record to mark present
            existing.present = True
            db.session.commit()
            flash('Attendance updated. You are marked present for today.', 'success')
        else:
            att = Attendance(student_id=student.id, date=today, present=True, subject_id=subject_id)
            db.session.add(att)
            db.session.commit()
            flash('You are marked present for today.', 'success')
        return redirect(url_for('attendance_login'))

    try:
        subjects = Subject.query.order_by(Subject.name).all()
    except OperationalError:
        # Likely missing table: create schema then retry
        try:
            ensure_db_schema()
            subjects = Subject.query.order_by(Subject.name).all()
        except Exception:
            subjects = []
    return render_template('attendance_login.html', today=date.today(), subjects=subjects) 


# Attendance register / view page
@app.route('/registers', methods=['GET'])
def attendance_register():
    # date param in YYYY-MM-DD, default today
    date_str = request.args.get('date')
    subject_id = request.args.get('subject')
    if date_str:
        try:
            selected_date = parser.parse(date_str).date()
        except Exception:
            selected_date = date.today()
            flash('Invalid date format. Showing today.', 'error')
    else:
        selected_date = date.today()

    try:
        subjects = Subject.query.order_by(Subject.name).all()
    except OperationalError:
        try:
            ensure_db_schema()
            subjects = Subject.query.order_by(Subject.name).all()
        except Exception:
            subjects = []

    try:
        selected_subject_id = int(subject_id) if subject_id else (subjects[0].id if subjects else None)
    except Exception:
        selected_subject_id = (subjects[0].id if subjects else None)

    students = Student.query.order_by(Student.roll_no).all()

    # Ensure attendance table has subject_id column; try a test query and create schema if missing
    try:
        # attempt a harmless query that references subject_id to detect missing column
        Attendance.query.filter_by(student_id=None, date=selected_date, subject_id=selected_subject_id).count()
    except OperationalError:
        ensure_db_schema()

    # Build a list of (student, present_bool)
    records = []
    for s in students:
        try:
            att = Attendance.query.filter_by(student_id=s.id, date=selected_date, subject_id=selected_subject_id).first()
        except OperationalError:
            ensure_db_schema()
            att = Attendance.query.filter_by(student_id=s.id, date=selected_date, subject_id=selected_subject_id).first()
        present = bool(att.present) if att else False
        records.append({'id': s.id, 'roll_no': s.roll_no, 'name': s.name, 'program': s.program or '', 'present': present})

    # Summary counts for UI
    total_students = len(records)
    present_count = sum(1 for r in records if r['present'])
    absent_count = total_students - present_count
    percentage = (present_count / total_students * 100) if total_students else None

    return render_template('attendance_register.html', records=records, selected_date=selected_date, subjects=subjects, selected_subject_id=selected_subject_id, total_students=total_students, present_count=present_count, absent_count=absent_count, percentage=percentage)

# Mark attendance for multiple students
@app.route('/mark_attendance', methods=['POST'])
def mark_attendance():
    data = request.get_json()
    date_str = data.get('date')
    subject_id = data.get('subject_id')
    attendance_data = data.get('attendance', {})
    
    try:
        selected_date = parser.parse(date_str).date()
    except Exception:
        return {'success': False, 'message': 'Invalid date format'}, 400
    try:
        subject_id = int(subject_id) if subject_id else None
    except Exception:
        subject_id = None
    
    try:
        for student_id_str, status in attendance_data.items():
            student_id = int(student_id_str)
            student = Student.query.get(student_id)
            if not student:
                continue
            
            # Check if attendance record already exists for this subject
            try:
                existing = Attendance.query.filter_by(student_id=student_id, date=selected_date, subject_id=subject_id).first()
            except OperationalError:
                ensure_db_schema()
                existing = Attendance.query.filter_by(student_id=student_id, date=selected_date, subject_id=subject_id).first()

            if existing:
                existing.present = (status == 'present')
            else:
                att = Attendance(student_id=student_id, date=selected_date, present=(status == 'present'), subject_id=subject_id)
                db.session.add(att)
        
        db.session.commit()
        return {'success': True, 'message': 'Attendance marked successfully'}, 200
    except Exception as e:
        db.session.rollback()
        return {'success': False, 'message': str(e)}, 500

def ensure_db_schema():
    # Create tables and add subject_id column to Attendance if missing
    db.create_all()
    engine = db.get_engine()
    try:
        with engine.connect() as conn:
            res = conn.execute("PRAGMA table_info('attendance')").fetchall()
            cols = [r[1] for r in res]
            if 'subject_id' not in cols:
                try:
                    conn.execute('ALTER TABLE attendance ADD COLUMN subject_id INTEGER')
                except Exception:
                    pass
    except Exception:
        pass

    # Create a default 'General' subject if none exists
    try:
        if not Subject.query.first():
            s = Subject(name='General', code='GEN')
            db.session.add(s)
            db.session.commit()
    except Exception:
        db.session.rollback()

# Register ensure_db_schema to run before first request where available, otherwise run now
try:
    if hasattr(app, 'before_first_request'):
        app.before_first_request(ensure_db_schema)
    else:
        ensure_db_schema()
except Exception:
    # In some environments registration may fail; ensure schema now
    try:
        ensure_db_schema()
    except Exception:
        pass

# Also attempt to ensure the DB schema immediately to avoid race conditions
try:
    ensure_db_schema()
except Exception:
    pass

# Context processor to inject common template variables
@app.context_processor
def inject_common_vars():
    try:
        subject_count = Subject.query.count()
    except Exception:
        subject_count = 0
    try:
        subjects = Subject.query.order_by(Subject.name).all()
    except Exception:
        subjects = []
    return {'subject_count': subject_count, 'all_subjects': subjects}

# Subjects management
@app.route('/subjects', methods=['GET', 'POST'])
def manage_subjects():
    if request.method == 'POST':
        action = request.form.get('action', 'add')
        if action == 'add':
            name = request.form.get('name', '').strip()
            code = request.form.get('code', '').strip()
            if not name:
                flash('Subject name is required.', 'error')
                return redirect(url_for('manage_subjects'))
            if Subject.query.filter_by(name=name).first():
                flash('Subject with that name already exists.', 'error')
                return redirect(url_for('manage_subjects'))
            s = Subject(name=name, code=code or None)
            db.session.add(s)
            db.session.commit()
            flash('Subject added successfully.', 'success')
            return redirect(url_for('manage_subjects'))
        elif action == 'rename':
            try:
                subject_id = int(request.form.get('subject_id'))
            except Exception:
                flash('Invalid subject selected.', 'error')
                return redirect(url_for('manage_subjects'))
            new_name = request.form.get('new_name', '').strip()
            new_code = request.form.get('new_code', '').strip()
            if not new_name:
                flash('New name is required.', 'error')
                return redirect(url_for('manage_subjects'))
            existing = Subject.query.filter_by(name=new_name).first()
            if existing and existing.id != subject_id:
                flash('Another subject with that name already exists.', 'error')
                return redirect(url_for('manage_subjects'))
            subject = Subject.query.get(subject_id)
            if not subject:
                flash('Subject not found.', 'error')
                return redirect(url_for('manage_subjects'))
            subject.name = new_name
            subject.code = new_code or None
            db.session.commit()
            flash('Subject renamed/updated successfully.', 'success')
            return redirect(url_for('manage_subjects'))
        elif action == 'delete':
            try:
                subject_id = int(request.form.get('subject_id'))
            except Exception:
                flash('Invalid subject selected.', 'error')
                return redirect(url_for('manage_subjects'))
            subject = Subject.query.get(subject_id)
            if not subject:
                flash('Subject not found.', 'error')
                return redirect(url_for('manage_subjects'))
            # Prevent deleting default General subject if it's the only one
            if subject.name.lower() == 'general' and Subject.query.count() == 1:
                flash('Cannot delete the default General subject.', 'error')
                return redirect(url_for('manage_subjects'))
            # Reassign attendance records to NULL (subjectless)
            Attendance.query.filter_by(subject_id=subject.id).update({'subject_id': None})
            db.session.delete(subject)
            db.session.commit()
            flash('Subject deleted. Related attendance entries have been preserved (subject unset).', 'success')
            return redirect(url_for('manage_subjects'))
        else:
            flash('Unknown action.', 'error')
            return redirect(url_for('manage_subjects'))

    try:
        subjects = Subject.query.order_by(Subject.name).all()
    except OperationalError:
        try:
            ensure_db_schema()
            subjects = Subject.query.order_by(Subject.name).all()
        except Exception:
            subjects = []
    return render_template('subjects.html', subjects=subjects) 

# Subject-wise percentages
@app.route('/subject_percentages')
def subject_percentages():
    subject_id = request.args.get('subject')
    try:
        subjects = Subject.query.order_by(Subject.name).all()
    except OperationalError:
        try:
            ensure_db_schema()
            subjects = Subject.query.order_by(Subject.name).all()
        except Exception:
            subjects = []

    if subject_id:
        try:
            subject_id = int(subject_id)
            subject = Subject.query.get(subject_id)
        except Exception:
            subject = None
    else:
        subject = subjects[0] if subjects else None

    if not subject:
        flash('No subject found. Add subjects first.', 'error')
        return redirect(url_for('manage_subjects'))

    total_classes = db.session.query(db.func.count(db.distinct(Attendance.date))).filter(Attendance.subject_id == subject.id).scalar() or 0
    students = Student.query.order_by(Student.roll_no).all()
    rows = []
    for s in students:
        present_count = Attendance.query.filter_by(student_id=s.id, subject_id=subject.id, present=True).count()
        percentage = (present_count / total_classes * 100) if total_classes else None
        rows.append({'id': s.id, 'roll_no': s.roll_no, 'name': s.name, 'present_count': present_count, 'total_classes': total_classes, 'percentage': round(percentage, 2) if percentage is not None else None})

    return render_template('subject_percentages.html', subjects=subjects, subject=subject, rows=rows)

# Download subject-wise percentages as CSV or Excel
@app.route('/download_subject_percentages')
def download_subject_percentages():
    subject_id = request.args.get('subject')
    fmt = request.args.get('format', 'csv').lower()

    try:
        subjects = Subject.query.order_by(Subject.name).all()
    except OperationalError:
        try:
            ensure_db_schema()
            subjects = Subject.query.order_by(Subject.name).all()
        except Exception:
            subjects = []

    if subject_id:
        try:
            subject_id = int(subject_id)
            subject = Subject.query.get(subject_id)
        except Exception:
            subject = None
    else:
        subject = subjects[0] if subjects else None

    if not subject:
        return redirect(url_for('manage_subjects'))

    total_classes = db.session.query(db.func.count(db.distinct(Attendance.date))).filter(Attendance.subject_id == subject.id).scalar() or 0
    students = Student.query.order_by(Student.roll_no).all()
    rows = []
    for s in students:
        present_count = Attendance.query.filter_by(student_id=s.id, subject_id=subject.id, present=True).count()
        percentage = (present_count / total_classes * 100) if total_classes else None
        rows.append({'roll_no': s.roll_no, 'name': s.name, 'present_count': present_count, 'total_classes': total_classes, 'percentage': round(percentage, 2) if percentage is not None else None})

    filename_base = f"{subject.name.replace(' ','_').lower()}_percentages"

    if fmt == 'excel' or fmt == 'xlsx':
        # build excel
        wb = Workbook()
        ws = wb.active
        ws.title = f"{subject.name}"
        headers = ['Roll No', 'Name', 'Present Count', 'Total Classes', 'Percentage']
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col)
            cell.value = h
            cell.font = Font(bold=True)
        for r_idx, r in enumerate(rows, 2):
            ws.cell(row=r_idx, column=1).value = r['roll_no']
            ws.cell(row=r_idx, column=2).value = r['name']
            ws.cell(row=r_idx, column=3).value = r['present_count']
            ws.cell(row=r_idx, column=4).value = r['total_classes']
            ws.cell(row=r_idx, column=5).value = r['percentage'] if r['percentage'] is not None else 'N/A'
        buffer = io.BytesIO()
        wb.save(buffer)
        buffer.seek(0)
        filename = f"{filename_base}.xlsx"
        return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
    else:
        # CSV
        import csv
        si = io.StringIO()
        writer = csv.writer(si)
        writer.writerow(['Roll No', 'Name', 'Present Count', 'Total Classes', 'Percentage'])
        for r in rows:
            writer.writerow([r['roll_no'], r['name'], r['present_count'], r['total_classes'], (f"{r['percentage']}%" if r['percentage'] is not None else 'N/A')])
        output = io.BytesIO()
        output.write(si.getvalue().encode('utf-8'))
        output.seek(0)
        filename = f"{filename_base}.csv"
        return send_file(output, as_attachment=True, download_name=filename, mimetype='text/csv')

# PDF download for a date
@app.route('/download_report')
def download_report():
    date_str = request.args.get('date')
    subject_id = request.args.get('subject')
    if date_str:
        try:
            selected_date = parser.parse(date_str).date()
        except Exception:
            selected_date = date.today()
    else:
        selected_date = date.today()

    try:
        subject_id = int(subject_id) if subject_id else None
        try:
            subject = Subject.query.get(subject_id) if subject_id else None
        except OperationalError:
            ensure_db_schema()
            subject = Subject.query.get(subject_id) if subject_id else None
    except Exception:
        subject = None

    students = Student.query.order_by(Student.roll_no).all()

    # Ensure attendance table has subject_id column
    try:
        Attendance.query.filter_by(student_id=None, date=selected_date, subject_id=subject.id if subject else None).count()
    except OperationalError:
        ensure_db_schema()

    buffer = io.BytesIO()
    p = canvas.Canvas(buffer, pagesize=A4)
    width, height = A4

    # Title
    p.setFont('Helvetica-Bold', 16)
    title = 'Attendance Sheet'
    if subject:
        title = f"Attendance Sheet - {subject.name}"
    p.drawCentredString(width/2, height - 40, title)
    
    p.setFont('Helvetica', 10)
    p.drawCentredString(width/2, height - 55, f'Date: {selected_date.strftime("%A, %B %d, %Y") }')

    # Table configuration
    col_widths = [40, 120, 150, 60, 60]  # Roll No, Name, Program, Status, Signature
    x_start = 35
    y_start = height - 80
    row_height = 20
    
    # Header
    headers = ['S.No', 'Roll No', 'Student Name', 'Program', 'Status']
    x_positions = [x_start]
    for i in range(1, len(col_widths)):
        x_positions.append(x_positions[-1] + col_widths[i-1])
    
    # Draw header row
    p.setFont('Helvetica-Bold', 9)
    y = y_start
    for i, header in enumerate(headers):
        p.drawString(x_positions[i] + 2, y - 12, header)
    
    # Draw header border
    p.setLineWidth(1.5)
    p.line(x_start, y - 2, x_start + sum(col_widths), y - 2)
    p.line(x_start, y - row_height, x_start + sum(col_widths), y - row_height)
    
    # Draw vertical lines for header
    x_pos = x_start
    for width in col_widths:
        p.line(x_pos, y - 2, x_pos, y - row_height)
        x_pos += width
    p.line(x_pos, y - 2, x_pos, y - row_height)
    
    # Data rows
    y = y_start - row_height
    p.setFont('Helvetica', 9)
    
    for idx, student in enumerate(students, 1):
        # Check if we need a new page
        if y < 50:
            p.showPage()
            p.setFont('Helvetica-Bold', 16)
            p.drawCentredString(width/2, height - 40, f'Attendance Sheet (Continued)')
            p.setFont('Helvetica', 10)
            p.drawCentredString(width/2, height - 55, f'Date: {selected_date.strftime("%A, %B %d, %Y")}')
            
            # Redraw header
            p.setFont('Helvetica-Bold', 9)
            y = height - 80
            for i, header in enumerate(headers):
                p.drawString(x_positions[i] + 2, y - 12, header)
            p.setLineWidth(1.5)
            p.line(x_start, y - 2, x_start + sum(col_widths), y - 2)
            p.line(x_start, y - row_height, x_start + sum(col_widths), y - row_height)
            x_pos = x_start
            for width in col_widths:
                p.line(x_pos, y - 2, x_pos, y - row_height)
                x_pos += width
            p.line(x_pos, y - 2, x_pos, y - row_height)
            
            y = height - 80 - row_height
            p.setFont('Helvetica', 9)
        
        # Get attendance status for the selected subject (if any)
        att = Attendance.query.filter_by(student_id=student.id, date=selected_date, subject_id=subject.id if subject else None).first()
        status = 'P' if (att and att.present) else 'A'
        
        # Draw row data
        p.drawString(x_positions[0] + 2, y - 12, str(idx))
        p.drawString(x_positions[1] + 2, y - 12, str(student.roll_no))
        p.drawString(x_positions[2] + 2, y - 12, student.name[:20])  # Truncate name if too long
        p.drawString(x_positions[3] + 2, y - 12, (student.program or '')[:15])  # Truncate program
        p.drawCentredString(x_positions[4] + col_widths[4]//2, y - 12, status)
        
        # Draw row borders
        p.setLineWidth(0.5)
        p.line(x_start, y, x_start + sum(col_widths), y)
        x_pos = x_start
        for width in col_widths:
            p.line(x_pos, y, x_pos, y - row_height)
            x_pos += width
        p.line(x_pos, y, x_pos, y - row_height)
        
        y -= row_height
    
    # Draw bottom border
    p.setLineWidth(1.5)
    p.line(x_start, y, x_start + sum(col_widths), y)
    
    p.showPage()
    p.save()
    buffer.seek(0)

    filename = f"attendance_{selected_date.isoformat()}.pdf"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/pdf')

# Excel download for a date
@app.route('/download_excel')
def download_excel():
    date_str = request.args.get('date')
    subject_id = request.args.get('subject')
    if date_str:
        try:
            selected_date = parser.parse(date_str).date()
        except Exception:
            selected_date = date.today()
    else:
        selected_date = date.today()

    try:
        subject_id = int(subject_id) if subject_id else None
        try:
            subject = Subject.query.get(subject_id) if subject_id else None
        except OperationalError:
            ensure_db_schema()
            subject = Subject.query.get(subject_id) if subject_id else None
    except Exception:
        subject = None

    students = Student.query.order_by(Student.roll_no).all()

    # Ensure attendance table has subject_id column
    try:
        Attendance.query.filter_by(student_id=None, date=selected_date, subject_id=subject.id if subject else None).count()
    except OperationalError:
        ensure_db_schema()

    # Create a new workbook
    wb = Workbook()
    ws = wb.active
    ws.title = "Attendance"
    
    # Define styles
    header_fill = PatternFill(start_color="667EEA", end_color="667EEA", fill_type="solid")
    header_font = Font(bold=True, color="FFFFFF", size=12)
    header_alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    
    border = Border(
        left=Side(style='thin'),
        right=Side(style='thin'),
        top=Side(style='thin'),
        bottom=Side(style='thin')
    )
    
    center_alignment = Alignment(horizontal="center", vertical="center")
    
    # Title
    ws.merge_cells('A1:E1')
    title_cell = ws['A1']
    title_cell.value = f'Attendance Sheet - {selected_date.strftime("%A, %B %d, %Y")}'
    title_cell.font = Font(bold=True, size=14, color="333333")
    title_cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 25
    
    # Headers
    headers = ['S.No', 'Roll No', 'Student Name', 'Program', 'Status']
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col)
        cell.value = header
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment
        cell.border = border
    
    ws.row_dimensions[3].height = 20
    
    # Set column widths
    ws.column_dimensions['A'].width = 8
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 25
    ws.column_dimensions['D'].width = 20
    ws.column_dimensions['E'].width = 12
    
    # Data rows
    for idx, student in enumerate(students, 1):
        row = idx + 3
        
        # S.No
        cell = ws.cell(row=row, column=1)
        cell.value = idx
        cell.alignment = center_alignment
        cell.border = border
        
        # Roll No
        cell = ws.cell(row=row, column=2)
        cell.value = student.roll_no
        cell.alignment = center_alignment
        cell.border = border
        
        # Name
        cell = ws.cell(row=row, column=3)
        cell.value = student.name
        cell.border = border
        
        # Program
        cell = ws.cell(row=row, column=4)
        cell.value = student.program or ''
        cell.border = border
        
        # Status
        att = Attendance.query.filter_by(student_id=student.id, date=selected_date, subject_id=subject.id if subject else None).first()
        status = 'P' if (att and att.present) else 'A'
        cell = ws.cell(row=row, column=5)
        cell.value = status
        cell.alignment = center_alignment
        cell.border = border
        
        # Color code the status
        if att and att.present:
            cell.fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
            cell.font = Font(bold=True, color="006100")
        else:
            cell.fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
            cell.font = Font(bold=True, color="9C0006")
        
        ws.row_dimensions[row].height = 18
    
    # Save to buffer
    buffer = io.BytesIO()
    wb.save(buffer)
    buffer.seek(0)
    
    filename = f"attendance_{selected_date.isoformat()}.xlsx"
    return send_file(buffer, as_attachment=True, download_name=filename, mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

if __name__ == '__main__':
    app.run(debug=True)