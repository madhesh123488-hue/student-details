import os
import io
import re
import secrets
import sqlite3
import csv
import zipfile
from functools import wraps
from datetime import datetime, timedelta
from flask import Flask, render_template, request, redirect, url_for, session, send_file, abort

try:
    from fpdf import FPDF
except ImportError:
    FPDF = None

try:
    import xlsxwriter
except ImportError:
    xlsxwriter = None
from werkzeug.security import generate_password_hash, check_password_hash

app = Flask(__name__)
app.config.update(
    SECRET_KEY=os.environ.get("FLASK_SECRET_KEY", "dev-secret-change-me"),
    SESSION_COOKIE_HTTPONLY=True,
    SESSION_COOKIE_SAMESITE="Lax",
    SESSION_COOKIE_SECURE=False,
)
app.secret_key = app.config["SECRET_KEY"]
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "database", "students.db")

# ---------------- Security Configuration ----------------
SESSION_TIMEOUT_MINUTES = 30
MAX_LOGIN_ATTEMPTS = 5
LOCKOUT_MINUTES = 15

# ---------------- Database Setup ----------------
def init_db():
    database_dir = os.path.dirname(DB_PATH)
    if not os.path.exists(database_dir):
        os.makedirs(database_dir, exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()
    # Users table
    c.execute('''CREATE TABLE IF NOT EXISTS users (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    username TEXT UNIQUE,
                    password TEXT,
                    role TEXT,
                    class_name TEXT)''')
    # Students table
    c.execute('''CREATE TABLE IF NOT EXISTS students (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT,
                    roll TEXT,
                    course TEXT,
                    email TEXT,
                    student_class TEXT,
                    status TEXT DEFAULT 'Active',
                    class_a INTEGER DEFAULT 0,
                    class_b INTEGER DEFAULT 0,
                    class_c INTEGER DEFAULT 0)''')
    conn.commit()
    conn.close()


def ensure_schema():
    conn = sqlite3.connect(DB_PATH)
    c = conn.cursor()

    users_columns = {row[1] for row in c.execute("PRAGMA table_info(users)")}
    if "class_name" not in users_columns:
        c.execute("ALTER TABLE users ADD COLUMN class_name TEXT")

    students_columns = {row[1] for row in c.execute("PRAGMA table_info(students)")}
    if "student_class" not in students_columns:
        c.execute("ALTER TABLE students ADD COLUMN student_class TEXT")
    if "status" not in students_columns:
        c.execute("ALTER TABLE students ADD COLUMN status TEXT DEFAULT 'Active'")
    if "class_a" not in students_columns:
        c.execute("ALTER TABLE students ADD COLUMN class_a INTEGER DEFAULT 0")
    if "class_b" not in students_columns:
        c.execute("ALTER TABLE students ADD COLUMN class_b INTEGER DEFAULT 0")
    if "class_c" not in students_columns:
        c.execute("ALTER TABLE students ADD COLUMN class_c INTEGER DEFAULT 0")

    conn.commit()
    conn.close()


def get_db_connection():
    conn = sqlite3.connect(DB_PATH)
    conn.row_factory = sqlite3.Row
    return conn


def get_class_column(class_name):
    mapping = {
        "Class A": "class_a",
        "Class B": "class_b",
        "Class C": "class_c",
    }
    return mapping.get(class_name, "class_a")


def normalize_class_name(class_name):
    return class_name if class_name in ["Class A", "Class B", "Class C"] else "Class A"


def get_students_for_class(conn, class_name):
    normalized_class = normalize_class_name(class_name)
    return conn.execute(
        "SELECT * FROM students WHERE student_class=?",
        (normalized_class,),
    ).fetchall()


def persist_student_class(conn, student_id, class_name):
    class_name = normalize_class_name(class_name)
    conn.execute(
        "UPDATE students SET student_class=?, class_a=?, class_b=?, class_c=? WHERE id=?",
        (
            class_name,
            1 if class_name == "Class A" else 0,
            1 if class_name == "Class B" else 0,
            1 if class_name == "Class C" else 0,
            student_id,
        ),
    )


def login_required(required_role=None):
    def decorator(view_func):
        @wraps(view_func)
        def wrapped(*args, **kwargs):
            if not session.get("user_id"):
                return redirect(url_for("login"))
            if required_role and session.get("role") != required_role:
                if session.get("role") == "admin":
                    return redirect(url_for("admin_dashboard"))
                if session.get("role") == "user":
                    return redirect(url_for("user_dashboard"))
                return redirect(url_for("login"))
            return view_func(*args, **kwargs)
        return wrapped
    return decorator


def sanitize_student_data(form_data):
    name = (form_data.get("name") or "").strip()
    roll = (form_data.get("roll") or "").strip()
    course = (form_data.get("course") or "").strip()
    email = (form_data.get("email") or "").strip()
    status = (form_data.get("status") or "Active").strip() or "Active"

    if not all([name, roll, course, email]) or "@" not in email:
        return None

    return {
        "name": name,
        "roll": roll,
        "course": course,
        "email": email,
        "status": status,
    }


def row_get(row, key, default=None):
    """Safely retrieve a value from a dict-like row (sqlite3.Row or dict)."""
    try:
        value = row[key]
        return default if value is None else value
    except (KeyError, IndexError, TypeError):
        return default


def get_classwise_rows(students):
    ordered_classes = ["Class A", "Class B", "Class C"]
    grouped = {name: [] for name in ordered_classes}
    for student in students:
        class_name = None
        if "student_class" in student.keys():
            class_name = student["student_class"]
        if not class_name and "class_name" in student.keys():
            class_name = student["class_name"]
        if not class_name:
            class_name = "Unassigned"
        if class_name in grouped:
            grouped[class_name].append(student)
        else:
            grouped.setdefault(class_name, []).append(student)
    return grouped


def get_dashboard_summary(students):
    status_counts = {"Active": 0, "Inactive": 0, "Pending": 0}
    for student in students:
        status = (row_get(student, "status", "Active") or "Active").strip() or "Active"
        if status in status_counts:
            status_counts[status] += 1
    class_counts = {}
    for student in students:
        class_name = row_get(student, "student_class", "Unassigned") or "Unassigned"
        class_counts[class_name] = class_counts.get(class_name, 0) + 1
    return {
        "total": len(students),
        "active": status_counts["Active"],
        "inactive": status_counts["Inactive"],
        "pending": status_counts["Pending"],
        "class_counts": class_counts,
    }


def build_pdf_bytes(title, lines):
    if FPDF is None:
        content = "\n".join(lines)
        return content.encode("utf-8"), "text/plain"

    pdf = FPDF()
    pdf.set_auto_page_break(auto=True, margin=15)
    pdf.add_page()
    pdf.set_font("Arial", "B", 16)
    pdf.cell(0, 10, title, ln=True, align="C")
    pdf.ln(4)
    pdf.set_font("Arial", "", 11)

    for line in lines:
        pdf.multi_cell(0, 7, line)

    output = pdf.output(dest="S")
    if isinstance(output, str):
        output = output.encode("latin-1")
    return output, "application/pdf"


# ---------------- Routes ----------------
@app.route('/')
def home():
    return redirect(url_for('login'))


@app.route('/login', methods=['GET', 'POST'])
def login():
    if request.method == 'POST':
        username = request.form['username']
        password = request.form['password']
        now = datetime.now()

        # Check for active lockout for this session
        lockout_until = session.get('lockout_until')
        if lockout_until:
            lockout_time = datetime.fromisoformat(lockout_until)
            if now < lockout_time:
                remaining = int((lockout_time - now).total_seconds() // 60) + 1
                return render_template(
                    'login.html',
                    lockout=f"Account locked. Try again in {remaining} minute(s).",
                )
            else:
                session.pop('lockout_until', None)
                session['failed_attempts'] = 0

        conn = get_db_connection()
        user = conn.execute("SELECT * FROM users WHERE username=?", (username,)).fetchone()
        conn.close()

        if user and check_password_hash(user['password'], password):
            session.clear()
            session['user_id'] = user['id']
            session['role'] = user['role']
            session['username'] = user['username']
            session['class_name'] = user['class_name'] or user['username']
            return redirect(url_for('admin_dashboard' if user['role'] == "admin" else 'user_dashboard'))
        else:
            failed_attempts = session.get('failed_attempts', 0) + 1
            session['failed_attempts'] = failed_attempts
            if failed_attempts >= MAX_LOGIN_ATTEMPTS:
                session['lockout_until'] = (now + timedelta(minutes=LOCKOUT_MINUTES)).isoformat()
                session['failed_attempts'] = 0
                return render_template(
                    'login.html',
                    error=f"Too many failed attempts. Account locked for {LOCKOUT_MINUTES} minutes.",
                )
            remaining = MAX_LOGIN_ATTEMPTS - failed_attempts
            error = f"Invalid credentials. {remaining} attempt(s) remaining."
            return render_template('login.html', error=error)
    return render_template('login.html')


@app.route('/logout')
def logout():
    session.clear()
    return redirect(url_for('login'))


@app.after_request
def add_security_headers(response):
    response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    response.headers["Pragma"] = "no-cache"
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "DENY"
    return response


# ---------------- Admin ----------------
@app.route('/admin/dashboard')
@login_required('admin')
def admin_dashboard():
    selected_class = request.args.get('class', '').strip()
    if selected_class not in ["Class A", "Class B", "Class C"]:
        selected_class = "All"

    conn = get_db_connection()
    students = conn.execute("SELECT * FROM students ORDER BY student_class, name").fetchall()
    conn.close()

    if selected_class != "All":
        students = [student for student in students if student['student_class'] == selected_class]

    grouped_students = get_classwise_rows(students)
    summary = get_dashboard_summary(students)
    return render_template(
        'admin_dashboard.html',
        students=students,
        grouped_students=grouped_students,
        summary=summary,
        selected_class=selected_class,
    )


@app.route('/admin/add', methods=['GET', 'POST'])
@login_required('admin')
def add_student():
    if request.method == 'POST':
        payload = sanitize_student_data(request.form)
        if not payload:
            return render_template('add_student.html', error='Please enter valid student details.')
        selected_class = normalize_class_name(request.form.get('student_class'))
        conn = get_db_connection()
        cursor = conn.execute(
            "INSERT INTO students (name, roll, course, email, student_class, status, class_a, class_b, class_c) VALUES (?,?,?,?,?,?,?,?,?)",
            (
                payload['name'],
                payload['roll'],
                payload['course'],
                payload['email'],
                selected_class,
                payload['status'],
                1 if selected_class == "Class A" else 0,
                1 if selected_class == "Class B" else 0,
                1 if selected_class == "Class C" else 0,
            ),
        )
        conn.commit()
        persist_student_class(conn, cursor.lastrowid, selected_class)
        conn.commit()
        conn.close()
        return redirect(url_for('admin_dashboard'))
    return render_template('add_student.html')


@app.route('/admin/edit/<int:id>', methods=['GET', 'POST'])
@login_required('admin')
def edit_student(id):
    conn = get_db_connection()
    student = conn.execute("SELECT * FROM students WHERE id=?", (id,)).fetchone()
    if request.method == 'POST':
        payload = sanitize_student_data(request.form)
        if not payload:
            conn.close()
            return render_template('edit_student.html', student=student, error='Please enter valid student details.')
        selected_class = normalize_class_name(request.form.get('student_class'))
        conn.execute(
            "UPDATE students SET name=?, roll=?, course=?, email=?, student_class=?, status=?, class_a=?, class_b=?, class_c=? WHERE id=?",
            (
                payload['name'],
                payload['roll'],
                payload['course'],
                payload['email'],
                selected_class,
                payload['status'],
                1 if selected_class == "Class A" else 0,
                1 if selected_class == "Class B" else 0,
                1 if selected_class == "Class C" else 0,
                id,
            ),
        )
        conn.commit()
        conn.close()
        return redirect(url_for('admin_dashboard'))
    conn.close()
    return render_template('edit_student.html', student=student)


@app.route('/user/edit/<int:id>', methods=['GET', 'POST'])
@login_required('user')
def edit_student_user(id):
    class_name = session.get('class_name', '')
    class_column = get_class_column(class_name)
    conn = get_db_connection()
    student = conn.execute(f"SELECT * FROM students WHERE id=? AND {class_column}=1", (id,)).fetchone()
    if not student:
        conn.close()
        return redirect(url_for('user_dashboard'))
    if request.method == 'POST':
        payload = sanitize_student_data(request.form)
        if not payload:
            conn.close()
            return render_template('edit_student.html', student=student, error='Please enter valid student details.')
        conn.execute("UPDATE students SET name=?, roll=?, course=?, email=?, status=? WHERE id=?",
                     (payload['name'], payload['roll'], payload['course'], payload['email'], payload['status'], id))
        conn.commit()
        conn.close()
        return redirect(url_for('user_dashboard'))
    conn.close()
    return render_template('edit_student.html', student=student)


@app.route('/admin/delete/<int:id>')
@login_required('admin')
def delete_student(id):
    conn = get_db_connection()
    conn.execute("DELETE FROM students WHERE id=?", (id,))
    conn.commit()
    conn.close()
    return redirect(url_for('admin_dashboard'))


@app.route('/admin/search', methods=['GET', 'POST'])
@login_required('admin')
def search_student_admin():
    students = []
    keyword = ''

    if request.method == 'POST':
        keyword = request.form.get('keyword', '').strip()
        if keyword:
            conn = get_db_connection()
            students = conn.execute("SELECT * FROM students WHERE name LIKE ? OR roll LIKE ?",
                                    ('%' + keyword + '%', '%' + keyword + '%')).fetchall()
            conn.close()

    return render_template('search.html', students=students, role="admin", keyword=keyword)


@app.route('/admin/view/<int:id>')
@login_required('admin')
def view_student_admin(id):
    conn = get_db_connection()
    student = conn.execute("SELECT * FROM students WHERE id=?", (id,)).fetchone()
    conn.close()
    return render_template('view_student.html', student=student, back_url=url_for('admin_dashboard'))


# ---------------- Export ----------------
@app.route('/admin/export/csv')
@login_required('admin')
def export_csv():
    conn = get_db_connection()
    students = conn.execute("SELECT * FROM students").fetchall()
    conn.close()
    output = io.StringIO()
    writer = csv.writer(output)
    writer.writerow(["Class", "ID", "Name", "Roll", "Course", "Email"])
    grouped_students = get_classwise_rows(students)
    for class_name in ["Class A", "Class B", "Class C"]:
        for s in grouped_students.get(class_name, []):
            writer.writerow([class_name, s['id'], s['name'], s['roll'], s['course'], s['email']])

    response = app.response_class(
        output.getvalue(),
        mimetype='text/csv',
        headers={'Content-Disposition': 'attachment; filename=students_classwise.csv'}
    )
    return response


@app.route('/admin/export/excel')
@login_required('admin')
def export_excel():
    conn = get_db_connection()
    students = conn.execute("SELECT * FROM students").fetchall()
    conn.close()

    if xlsxwriter is None:
        output = io.StringIO()
        output.write("Class,ID,Name,Roll,Course,Email\n")
        grouped_students = get_classwise_rows(students)
        for class_name in ["Class A", "Class B", "Class C"]:
            for s in grouped_students.get(class_name, []):
                output.write(f"{class_name},{s['id']},{s['name']},{s['roll']},{s['course']},{s['email']}\n")

        response = app.response_class(
            output.getvalue(),
            mimetype='text/csv',
            headers={'Content-Disposition': 'attachment; filename=students_classwise.csv'}
        )
        return response

    output = io.BytesIO()
    workbook = xlsxwriter.Workbook(output)
    worksheet = workbook.add_worksheet("Students")

    headers = ["Class", "ID", "Name", "Roll", "Course", "Email"]
    for col, header in enumerate(headers):
        worksheet.write(0, col, header)

    grouped_students = get_classwise_rows(students)
    row = 1
    for class_name in ["Class A", "Class B", "Class C"]:
        for s in grouped_students[class_name]:
            worksheet.write(row, 0, class_name)
            worksheet.write(row, 1, s['id'])
            worksheet.write(row, 2, s['name'])
            worksheet.write(row, 3, s['roll'])
            worksheet.write(row, 4, s['course'])
            worksheet.write(row, 5, s['email'])
            row += 1

    workbook.close()
    output.seek(0)
    return send_file(
        output,
        mimetype='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        as_attachment=True,
        download_name='students_classwise.xlsx'
    )


@app.route('/admin/export/pdf')
@login_required('admin')
def export_pdf():
    conn = get_db_connection()
    students = conn.execute("SELECT * FROM students").fetchall()
    conn.close()

    grouped_students = get_classwise_rows(students)
    zip_buffer = io.BytesIO()

    with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for class_name in ["Class A", "Class B", "Class C"]:
            class_students = grouped_students.get(class_name, [])
            lines = [f"Student Records - {class_name}", ""]
            if class_students:
                for s in class_students:
                    lines.append(f"ID: {s['id']} | Name: {s['name']} | Roll: {s['roll']} | Course: {s['course']} | Email: {s['email']}")
            else:
                lines.append("No students assigned to this class.")

            pdf_bytes, _ = build_pdf_bytes(f"Student Records - {class_name}", lines)
            file_name = f"{class_name.lower().replace(' ', '_')}.pdf"
            archive.writestr(file_name, pdf_bytes)

    zip_buffer.seek(0)
    return send_file(
        zip_buffer,
        mimetype='application/zip',
        as_attachment=True,
        download_name='students_by_class.zip'
    )


@app.route('/admin/export/student_pdf/<int:id>')
@login_required('admin')
def export_student_pdf(id):
    conn = get_db_connection()
    student = conn.execute("SELECT * FROM students WHERE id=?", (id,)).fetchone()
    conn.close()

    if not student:
        return redirect(url_for('admin_dashboard'))

    class_name = student['student_class'] if 'student_class' in student.keys() else 'Unassigned'
    lines = [
        "Student Details",
        "",
        f"ID: {student['id']}",
        f"Name: {student['name']}",
        f"Roll: {student['roll']}",
        f"Course: {student['course']}",
        f"Email: {student['email']}",
        f"Class: {class_name}",
    ]
    pdf_bytes, mimetype = build_pdf_bytes("Student Details", lines)
    return send_file(
        io.BytesIO(pdf_bytes),
        mimetype=mimetype,
        as_attachment=True,
        download_name=f"student_{id}.pdf"
    )


@app.route('/admin/export/class_pdf/<class_name>')
@login_required('admin')
def export_class_pdf(class_name):
    class_name = normalize_class_name(class_name.replace('_', ' '))
    conn = get_db_connection()
    class_column = get_class_column(class_name)
    students = conn.execute(
        f"SELECT * FROM students WHERE student_class=? OR {class_column}=1",
        (class_name,),
    ).fetchall()
    conn.close()

    lines = [f"Student Records - {class_name}", ""]
    if students:
        for s in students:
            lines.append(f"ID: {s['id']} | Name: {s['name']} | Roll: {s['roll']} | Course: {s['course']} | Email: {s['email']}")
    else:
        lines.append("No students assigned to this class.")

    pdf_bytes, mimetype = build_pdf_bytes(f"Student Records - {class_name}", lines)
    return send_file(
        io.BytesIO(pdf_bytes),
        mimetype=mimetype,
        as_attachment=True,
        download_name=f"{class_name.lower().replace(' ', '_')}.pdf"
    )


# ---------------- User ----------------
@app.route('/user/dashboard', methods=['GET', 'POST'])
@login_required('user')
def user_dashboard():
    class_name = normalize_class_name(session.get('class_name', ''))
    class_column = get_class_column(class_name)
    selected_class = request.args.get('class', '').strip()
    if selected_class not in ["Class A", "Class B", "Class C"]:
        selected_class = class_name

    if request.method == 'POST':
        payload = sanitize_student_data(request.form)
        if not payload:
            conn = get_db_connection()
            students = get_students_for_class(conn, class_name)
            conn.close()
            return render_template(
                'user_dashboard.html',
                students=students,
                class_name=class_name,
                selected_class=class_name,
                error='Please enter valid student details.',
            )
        selected_class = class_name
        conn = get_db_connection()
        conn.execute(
            "INSERT INTO students (name, roll, course, email, student_class, status, class_a, class_b, class_c) VALUES (?,?,?,?,?,?,?,?,?)",
            (
                payload['name'],
                payload['roll'],
                payload['course'],
                payload['email'],
                selected_class,
                payload['status'],
                1 if selected_class == "Class A" else 0,
                1 if selected_class == "Class B" else 0,
                1 if selected_class == "Class C" else 0,
            )
        )
        conn.commit()
        conn.close()
        return redirect(url_for('user_dashboard'))

    conn = get_db_connection()
    students = get_students_for_class(conn, selected_class)
    conn.close()
    return render_template('user_dashboard.html', students=students, class_name=selected_class, selected_class=selected_class)


@app.route('/user/search', methods=['GET', 'POST'])
@login_required('user')
def search_student_user():
    students = []
    keyword = ''
    class_name = normalize_class_name(session.get('class_name', ''))
    class_column = get_class_column(class_name)

    if request.method == 'POST':
        keyword = request.form.get('keyword', '').strip()
        if keyword:
            conn = get_db_connection()
            students = conn.execute(
                f"SELECT * FROM students WHERE (student_class=? OR {class_column}=1) AND (name LIKE ? OR roll LIKE ?)",
                (class_name, '%' + keyword + '%', '%' + keyword + '%')
            ).fetchall()
            conn.close()

    return render_template('search.html', students=students, role="user", keyword=keyword)


@app.route('/user/view/<int:id>')
@login_required('user')
def view_student_user(id):
    class_name = session.get('class_name', '')
    class_column = get_class_column(class_name)
    conn = get_db_connection()
    student = conn.execute(f"SELECT * FROM students WHERE id=? AND {class_column}=1", (id,)).fetchone()
    conn.close()
    if not student:
        return redirect(url_for('user_dashboard'))
    return render_template('view_student.html', student=student, back_url=url_for('user_dashboard'))


# ---------------- Run ----------------
if __name__ == "__main__":
    init_db()
    conn = get_db_connection()

    ensure_schema()

    # Default admin
    if not conn.execute("SELECT * FROM users WHERE username=?", ("admin",)).fetchone():
        conn.execute(
            "INSERT INTO users (username, password, role, class_name) VALUES (?,?,?,?)",
            ("admin", generate_password_hash("admin123"), "admin", "Admin")
        )

    # Default user
    if not conn.execute("SELECT * FROM users WHERE username=?", ("user",)).fetchone():
        conn.execute(
            "INSERT INTO users (username, password, role, class_name) VALUES (?,?,?,?)",
            ("user", generate_password_hash("user123"), "user", "Class A")
        )

    conn.commit()
    conn.close()
    app.run()
