import sqlite3
import hashlib
from pathlib import Path


DB_PATH = Path(__file__).parent / "class_management.db"


def get_connection() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, check_same_thread=False)
    conn.row_factory = sqlite3.Row
    return conn


def ensure_column(cur: sqlite3.Cursor, table: str, column: str, definition: str) -> None:
    columns = cur.execute(f"PRAGMA table_info({table})").fetchall()
    names = [c[1] for c in columns]
    if column not in names:
        cur.execute(f"ALTER TABLE {table} ADD COLUMN {column} {definition}")


def migrate_attendance_table(cur: sqlite3.Cursor) -> None:
    row = cur.execute(
        "SELECT sql FROM sqlite_master WHERE type='table' AND name='attendance'"
    ).fetchone()
    if row is None:
        return
    create_sql = row[0] or ""
    if "CHECK(status IN ('P', 'A'))" not in create_sql:
        return

    cur.execute("ALTER TABLE attendance RENAME TO attendance_old")
    cur.execute(
        """
        CREATE TABLE attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            date TEXT NOT NULL,
            status TEXT NOT NULL CHECK(status IN ('P', 'A', 'L')),
            FOREIGN KEY(student_id) REFERENCES students(id),
            UNIQUE(student_id, date)
        )
        """
    )
    cur.execute(
        """
        INSERT INTO attendance (id, student_id, date, status)
        SELECT id, student_id, date, status
        FROM attendance_old
        """
    )
    cur.execute("DROP TABLE attendance_old")


def init_db() -> None:
    conn = get_connection()
    cur = conn.cursor()

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT NOT NULL UNIQUE,
            password_hash TEXT NOT NULL,
            role TEXT NOT NULL CHECK(role IN ('admin', 'teacher'))
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS recycle_bin (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            entity_type TEXT NOT NULL,
            payload TEXT NOT NULL,
            deleted_at TEXT NOT NULL
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS classes (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            class_name TEXT NOT NULL UNIQUE,
            is_active INTEGER NOT NULL DEFAULT 1
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS students (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            roll_no TEXT NOT NULL UNIQUE,
            student_code TEXT UNIQUE,
            name TEXT NOT NULL,
            class_name TEXT NOT NULL,
            section TEXT,
            father_name TEXT,
            contact TEXT,
            father_job TEXT,
            address TEXT,
            admission_number TEXT,
            blood_group TEXT,
            disease TEXT,
            driver_info TEXT,
            remarks TEXT
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS subjects (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            subject_name TEXT NOT NULL UNIQUE,
            teacher_name TEXT
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS attendance (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            date TEXT NOT NULL,
            status TEXT NOT NULL CHECK(status IN ('P', 'A', 'L')),
            FOREIGN KEY(student_id) REFERENCES students(id),
            UNIQUE(student_id, date)
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS assessments (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            assessment_type TEXT NOT NULL CHECK(assessment_type IN ('Quiz', 'Test', 'Exam', 'Assignment', 'Project', 'sessional', 'quiz', 'task', 'subject_exam')),
            subject_id INTEGER NOT NULL,
            max_marks REAL NOT NULL CHECK(max_marks > 0),
            date TEXT NOT NULL,
            FOREIGN KEY(subject_id) REFERENCES subjects(id)
        )
        """
    )

    # New tables for advanced features
    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS teachers (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            name TEXT NOT NULL,
            email TEXT UNIQUE,
            phone TEXT,
            subject_specialization TEXT,
            qualification TEXT,
            experience_years INTEGER DEFAULT 0,
            hire_date TEXT,
            salary REAL DEFAULT 0,
            address TEXT
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS timetable (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            class_name TEXT NOT NULL,
            day_of_week TEXT NOT NULL CHECK(day_of_week IN ('Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday')),
            period TEXT NOT NULL,
            subject_name TEXT NOT NULL,
            teacher_name TEXT NOT NULL,
            room TEXT,
            start_time TEXT,
            end_time TEXT
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS homework (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            class_name TEXT NOT NULL,
            subject_name TEXT NOT NULL,
            title TEXT NOT NULL,
            description TEXT,
            assigned_date TEXT NOT NULL,
            due_date TEXT NOT NULL,
            max_marks REAL DEFAULT 0,
            assigned_by TEXT NOT NULL,
            status TEXT DEFAULT 'pending' CHECK(status IN ('pending', 'completed'))
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS events (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            event_type TEXT NOT NULL CHECK(event_type IN ('Academic', 'Sports', 'Cultural', 'Holiday', 'Meeting', 'Other')),
            start_date TEXT NOT NULL,
            end_date TEXT NOT NULL,
            description TEXT,
            organizer TEXT,
            venue TEXT,
            target_audience TEXT
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS announcements (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            title TEXT NOT NULL,
            content TEXT NOT NULL,
            priority TEXT NOT NULL CHECK(priority IN ('Low', 'Medium', 'High', 'Urgent')),
            announcement_type TEXT NOT NULL CHECK(announcement_type IN ('General', 'Academic', 'Administrative', 'Event', 'Holiday')),
            target_audience TEXT NOT NULL,
            posted_by TEXT NOT NULL,
            posted_date TEXT NOT NULL,
            expiry_date TEXT NOT NULL
        )
        """
    )

    cur.execute(
        """
        CREATE TABLE IF NOT EXISTS marks (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            student_id INTEGER NOT NULL,
            assessment_id INTEGER NOT NULL,
            obtained_marks REAL NOT NULL CHECK(obtained_marks >= 0),
            FOREIGN KEY(student_id) REFERENCES students(id),
            FOREIGN KEY(assessment_id) REFERENCES assessments(id),
            UNIQUE(student_id, assessment_id)
        )
        """
    )

    # Backward compatible schema upgrades for existing databases.
    ensure_column(cur, "students", "student_code", "TEXT")
    ensure_column(cur, "students", "father_name", "TEXT")
    ensure_column(cur, "students", "contact", "TEXT")
    ensure_column(cur, "students", "father_job", "TEXT")
    ensure_column(cur, "students", "address", "TEXT")
    ensure_column(cur, "students", "admission_number", "TEXT")
    ensure_column(cur, "students", "blood_group", "TEXT")
    ensure_column(cur, "students", "disease", "TEXT")
    ensure_column(cur, "students", "driver_info", "TEXT")
    ensure_column(cur, "students", "remarks", "TEXT")
    ensure_column(cur, "subjects", "teacher_name", "TEXT")
    migrate_attendance_table(cur)
    # Keep classes table in sync with historical student classes.
    cur.execute(
        """
        INSERT INTO classes (class_name, is_active)
        SELECT DISTINCT class_name, 1
        FROM students
        WHERE class_name IS NOT NULL AND TRIM(class_name) != ''
        ON CONFLICT(class_name) DO NOTHING
        """
    )

    # Seed default admin if database is fresh.
    admin_hash = hashlib.sha256("admin123".encode("utf-8")).hexdigest()
    cur.execute(
        """
        INSERT INTO users (username, password_hash, role)
        VALUES (?, ?, ?)
        ON CONFLICT(username) DO NOTHING
        """,
        ("admin", admin_hash, "admin"),
    )

    conn.commit()
    conn.close()
