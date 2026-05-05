from datetime import date, datetime, timedelta
import hashlib
import json
from io import BytesIO
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st
from openpyxl.styles import Alignment, Font, PatternFill

from database import get_connection, init_db


st.set_page_config(page_title="Class Management System", page_icon="🎓", layout="wide")
init_db()


def run_query(query: str, params: tuple = (), fetch: bool = False) -> pd.DataFrame | None:
    conn = get_connection()
    cur = conn.cursor()
    cur.execute(query, params)
    data = None
    if fetch:
        rows = cur.fetchall()
        data = pd.DataFrame([dict(r) for r in rows])
    conn.commit()
    conn.close()
    return data


def safe_text(value: object) -> str:
    if value is None:
        return ""
    return str(value)


def archive_records(entity_type: str, rows_df: pd.DataFrame) -> None:
    if rows_df is None or rows_df.empty:
        return
    deleted_at = datetime.now().isoformat(timespec="seconds")
    for _, row in rows_df.iterrows():
        run_query(
            "INSERT INTO recycle_bin (entity_type, payload, deleted_at) VALUES (?, ?, ?)",
            (entity_type, json.dumps(row.to_dict(), default=str), deleted_at),
        )


def get_recycle_bin_items() -> pd.DataFrame:
    return run_query(
        "SELECT id, entity_type, payload, deleted_at FROM recycle_bin ORDER BY id DESC",
        fetch=True,
    )


def restore_recycle_item(item_id: int) -> tuple[bool, str]:
    item = run_query("SELECT * FROM recycle_bin WHERE id = ?", (item_id,), fetch=True)
    if item is None or item.empty:
        return False, "Recycle item not found."
    entity_type = item.iloc[0]["entity_type"]
    payload = json.loads(item.iloc[0]["payload"])

    try:
        if entity_type == "student":
            run_query(
                """
                INSERT INTO students (
                    id, roll_no, student_code, name, class_name, section, father_name, contact, father_job,
                    address, admission_number, blood_group, disease, driver_info, remarks
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    payload.get("id"),
                    safe_text(payload.get("roll_no")),
                    safe_text(payload.get("student_code")),
                    safe_text(payload.get("name")),
                    safe_text(payload.get("class_name")),
                    safe_text(payload.get("section")),
                    safe_text(payload.get("father_name")),
                    safe_text(payload.get("contact")),
                    safe_text(payload.get("father_job")),
                    safe_text(payload.get("address")),
                    safe_text(payload.get("admission_number")),
                    safe_text(payload.get("blood_group")),
                    safe_text(payload.get("disease")),
                    safe_text(payload.get("driver_info")),
                    safe_text(payload.get("remarks")),
                ),
            )
        elif entity_type == "subject":
            run_query(
                "INSERT INTO subjects (id, subject_name, teacher_name) VALUES (?, ?, ?)",
                (payload.get("id"), safe_text(payload.get("subject_name")), safe_text(payload.get("teacher_name"))),
            )
        elif entity_type == "assessment":
            run_query(
                """
                INSERT INTO assessments (id, title, assessment_type, subject_id, max_marks, date)
                VALUES (?, ?, ?, ?, ?, ?)
                """,
                (
                    payload.get("id"),
                    safe_text(payload.get("title")),
                    safe_text(payload.get("assessment_type")),
                    payload.get("subject_id"),
                    payload.get("max_marks"),
                    safe_text(payload.get("date")),
                ),
            )
        elif entity_type == "attendance":
            run_query(
                "INSERT INTO attendance (id, student_id, date, status) VALUES (?, ?, ?, ?)",
                (payload.get("id"), payload.get("student_id"), safe_text(payload.get("date")), safe_text(payload.get("status"))),
            )
        elif entity_type == "mark":
            run_query(
                "INSERT INTO marks (id, student_id, assessment_id, obtained_marks) VALUES (?, ?, ?, ?)",
                (
                    payload.get("id"),
                    payload.get("student_id"),
                    payload.get("assessment_id"),
                    payload.get("obtained_marks"),
                ),
            )
        elif entity_type == "user":
            run_query(
                "INSERT INTO users (id, username, password_hash, role) VALUES (?, ?, ?, ?)",
                (
                    payload.get("id"),
                    safe_text(payload.get("username")),
                    safe_text(payload.get("password_hash")),
                    safe_text(payload.get("role")),
                ),
            )
        else:
            return False, f"Unsupported entity type: {entity_type}"

        run_query("DELETE FROM recycle_bin WHERE id = ?", (item_id,))
        return True, "Item restored."
    except Exception as exc:
        return False, f"Restore failed: {exc}"


def backfill_student_codes() -> None:
    df = run_query(
        "SELECT id, class_name, section, roll_no FROM students WHERE student_code IS NULL OR student_code = ''",
        fetch=True,
    )
    if df is None or df.empty:
        return
    for _, row in df.iterrows():
        code = build_student_code(row["class_name"], row["section"] or "-", row["roll_no"])
        run_query("UPDATE students SET student_code = ? WHERE id = ?", (code, int(row["id"])))


def with_index(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    out = df.reset_index(drop=True).copy()
    out.insert(0, "Index", range(1, len(out) + 1))
    return out


def build_student_code(class_name: str, section: str, roll_no: str) -> str:
    return f"{class_name.strip()}-{section.strip()}-{roll_no.strip()}".upper()


def status_color(value: str) -> str:
    if value == "P":
        return "background-color: #c8f7c5; color: #0b5d1e; font-weight: 700;"
    if value == "A":
        return "background-color: #ffd4d4; color: #8a1111; font-weight: 700;"
    if value == "L":
        return "background-color: #fff4bf; color: #7a5a00; font-weight: 700;"
    return ""


def inject_custom_css() -> None:
    st.markdown(
        """
        <style>
        section[data-testid="stSidebar"] {
            background: linear-gradient(180deg, #0f172a 0%, #1d4ed8 100%);
            color: white;
        }
        .css-1d391kg {
            color: #0f172a;
        }
        .stButton>button, .stDownloadButton>button {
            border-radius: 12px;
            font-weight: 700;
            padding: 0.8rem 1.2rem;
            border: none;
        }
        .stButton>button:hover, .stDownloadButton>button:hover {
            opacity: 0.92;
        }
        .stButton>button {
            background: linear-gradient(135deg, #3b82f6 0%, #22c55e 100%);
            color: white;
        }
        .stDownloadButton>button {
            background: linear-gradient(135deg, #f97316 0%, #ec4899 100%);
            color: white;
        }
        .hero-banner {
            border-radius: 24px;
            padding: 28px 32px;
            margin-bottom: 28px;
            background: linear-gradient(135deg, #34d399 0%, #60a5fa 100%);
            color: white;
            box-shadow: 0 24px 68px rgba(15, 23, 42, 0.16);
        }
        .hero-banner h1 {
            margin: 0 0 0.35rem 0;
            font-size: 2.4rem;
            letter-spacing: -0.04em;
        }
        .hero-banner p {
            margin: 0;
            opacity: 0.95;
            font-size: 1.05rem;
        }
        .task-card {
            border-radius: 20px;
            padding: 22px;
            margin-bottom: 18px;
            background: rgba(255, 255, 255, 0.92);
            box-shadow: 0 18px 40px rgba(15, 23, 42, 0.08);
            border: 1px solid rgba(15, 23, 42, 0.08);
        }
        .task-card h4 {
            margin-top: 0;
        }
        .dashboard-card {
            border-radius: 24px;
            padding: 22px;
            margin-bottom: 18px;
            min-height: 170px;
            color: white;
            box-shadow: 0 20px 52px rgba(15, 23, 42, 0.12);
            position: relative;
            overflow: hidden;
        }
        .dashboard-card h3 {
            margin: 0 0 0.65rem 0;
            font-size: 1.35rem;
            letter-spacing: -0.02em;
        }
        .dashboard-card p {
            margin: 0;
            line-height: 1.6;
            opacity: 0.92;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_app_header() -> None:
    st.markdown(
        """
        <div class="hero-banner">
          <h1>Class Management System</h1>
          <p>Automate classroom workflows, manage attendance, grades, and reports from a modern, colorful dashboard.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_page_card(title: str, description: str, cta_label: str, destination: str, key: str, color: str) -> None:
    st.markdown(
        f"""
        <div class="dashboard-card" style="background: {color};">
          <h3>{title}</h3>
          <p>{description}</p>
        </div>
        """,
        unsafe_allow_html=True,
    )
    if st.button(cta_label, key=key):
        st.session_state["sidebar_menu"] = destination
        st.rerun()


def render_dashboard(class_filter: str) -> None:
    st.subheader("🎨 Dashboard Home")

    # Class filter for dashboard
    dashboard_class_filter = st.selectbox(
        "Filter Dashboard by Class",
        get_classes(),
        index=get_classes().index(class_filter) if class_filter in get_classes() else 0,
        key="dashboard_class_filter"
    )

    st.markdown(
        f"""
        <div class="task-card">
          <h4>Welcome to your automated classroom control center.</h4>
          <p>Currently viewing data for: <strong>{dashboard_class_filter}</strong> | Quickly navigate to any module and keep your school data fresh with one-click maintenance routines.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    metrics = get_dashboard_metrics(dashboard_class_filter)
    c1, c2, c3, c4, c5 = st.columns([1, 1, 1, 1, 1])
    c1.metric("Students", metrics["total_students"], delta=None)
    c2.metric("Active Classes", metrics["active_classes"], delta=None)
    c3.metric("Attendance Records", metrics["attendance_records"], delta=None)
    c4.metric("Assessments", metrics["assessments"], delta=None)
    c5.metric("Missing Codes", metrics["missing_codes"], delta=None)

    # Quick Actions Section
    st.markdown("### ⚡ Quick Actions")
    col1, col2, col3, col4 = st.columns(4)

    with col1:
        if st.button("📊 Generate Report", key="quick_report"):
            st.session_state["sidebar_menu"] = "Report Cards"
            st.rerun()

    with col2:
        if st.button("📝 Mark Attendance", key="quick_attendance"):
            st.session_state["sidebar_menu"] = "Attendance"
            st.rerun()

    with col3:
        if st.button("📈 View Analytics", key="quick_analytics"):
            st.session_state["sidebar_menu"] = "Analytics"
            st.rerun()

    with col4:
        if st.button("🔧 Run Maintenance", key="quick_maintenance"):
            st.session_state["sidebar_menu"] = "Smart Tasks"
            st.rerun()

    # Module Cards
    st.markdown("### 🏗️ Module Access")
    card_data = [
        ("Students", "Add, edit, and manage all student records.", "Go to students", "Students", "card_students", "linear-gradient(135deg, #38bdf8 0%, #7c3aed 100%)"),
        ("Class Management", "Create classes and control which ones are active.", "Manage classes", "Class Management", "card_classes", "linear-gradient(135deg, #f97316 0%, #ef4444 100%)"),
        ("Subjects", "Assign teachers and maintain subject lists.", "Open subjects", "Subjects", "card_subjects", "linear-gradient(135deg, #22c55e 0%, #14b8a6 100%)"),
        ("Attendance", "Record attendance and keep daily attendance logs.", "Open attendance", "Attendance", "card_attendance", "linear-gradient(135deg, #a855f7 0%, #ec4899 100%)"),
        ("Assessments", "Create exams, tests, and evaluation criteria.", "Open assessments", "Assessments", "card_assessments", "linear-gradient(135deg, #facc15 0%, #f97316 100%)"),
        ("Marks", "Track analysis and update student marks.", "Open marks", "Marks", "card_marks", "linear-gradient(135deg, #0ea5e9 0%, #2563eb 100%)"),
        ("Analytics", "View performance charts and insights.", "Open analytics", "Analytics", "card_analytics", "linear-gradient(135deg, #10b981 0%, #0f766e 100%)"),
        ("Smart Tasks", "Run automation routines for maintenance.", "Open smart tasks", "Smart Tasks", "card_smart_tasks", "linear-gradient(135deg, #fb7185 0%, #f43f5e 100%)"),
        ("Report Cards", "Generate student report cards instantly.", "Open reports", "Report Cards", "card_reports", "linear-gradient(135deg, #8b5cf6 0%, #ec4899 100%)"),
    ]

    for i in range(0, len(card_data), 3):
        cols = st.columns(3)
        for col, data in zip(cols, card_data[i : i + 3]):
            with col:
                render_page_card(*data)


def get_scalar_value(query: str, params: tuple = ()) -> int:
    df = run_query(query, params, fetch=True)
    if df is None or df.empty:
        return 0
    return int(df.iloc[0, 0])


def get_dashboard_metrics(class_filter: str) -> dict[str, int]:
    student_filter = ""
    student_params: tuple[str, ...] = ()
    if class_filter != "All":
        student_filter = " WHERE class_name = ?"
        student_params = (class_filter,)

    missing_code_query = "SELECT COUNT(*) FROM students WHERE (student_code IS NULL OR student_code = '')"
    missing_code_params: tuple[str, ...] = ()
    if class_filter != "All":
        missing_code_query += " AND class_name = ?"
        missing_code_params = (class_filter,)

    return {
        "total_students": get_scalar_value(f"SELECT COUNT(*) FROM students{student_filter}", student_params),
        "active_classes": get_scalar_value("SELECT COUNT(*) FROM classes WHERE is_active = 1", ()),
        "attendance_records": get_scalar_value("SELECT COUNT(*) FROM attendance", ()),
        "assessments": get_scalar_value("SELECT COUNT(*) FROM assessments", ()),
        "missing_codes": get_scalar_value(missing_code_query, missing_code_params),
    }


def auto_deactivate_empty_classes() -> int:
    empty_classes = run_query(
        """
        SELECT c.id
        FROM classes c
        LEFT JOIN students s ON c.class_name = s.class_name
        WHERE c.is_active = 1
        GROUP BY c.id
        HAVING COUNT(s.id) = 0
        """,
        fetch=True,
    )
    if empty_classes is None or empty_classes.empty:
        return 0
    for _, row in empty_classes.iterrows():
        run_query("UPDATE classes SET is_active = 0 WHERE id = ?", (int(row["id"]),))
    return len(empty_classes)


def archive_old_attendance(days: int = 365) -> int:
    cutoff = (date.today() - timedelta(days=days)).isoformat()
    old_attendance = run_query(
        "SELECT id, student_id, date, status FROM attendance WHERE date < ?",
        (cutoff,),
        fetch=True,
    )
    if old_attendance is None or old_attendance.empty:
        return 0
    archive_records("attendance", old_attendance)
    ids = tuple(int(v) for v in old_attendance["id"].tolist())
    placeholders = ",".join("?" for _ in ids)
    run_query(f"DELETE FROM attendance WHERE id IN ({placeholders})", ids)
    return len(old_attendance)


def run_smart_maintenance(class_filter: str) -> dict[str, int]:
    return {
        "updated_codes": backfill_student_codes(),
        "deactivated_classes": auto_deactivate_empty_classes(),
        "archived_attendance": archive_old_attendance(365),
        **get_dashboard_metrics(class_filter),
    }


def backfill_student_codes() -> int:
    df = run_query(
        "SELECT id, class_name, section, roll_no FROM students WHERE student_code IS NULL OR student_code = ''",
        fetch=True,
    )
    if df is None or df.empty:
        return 0
    for _, row in df.iterrows():
        code = build_student_code(row["class_name"], row["section"] or "-", row["roll_no"])
        run_query("UPDATE students SET student_code = ? WHERE id = ?", (code, int(row["id"])))
    return len(df)


backfill_student_codes()


def hash_password(password: str) -> str:
    return hashlib.sha256(password.encode("utf-8")).hexdigest()


def authenticate_user(username: str, password: str) -> dict | None:
    users = run_query(
        "SELECT id, username, role, password_hash FROM users WHERE username = ?",
        (username,),
        fetch=True,
    )
    if users is None or users.empty:
        return None
    row = users.iloc[0].to_dict()
    if row["password_hash"] == hash_password(password):
        return {"id": int(row["id"]), "username": row["username"], "role": row["role"]}
    return None


def get_classes() -> list[str]:
    df = run_query(
        "SELECT class_name FROM classes WHERE is_active = 1 ORDER BY class_name",
        fetch=True,
    )
    if df is None or df.empty:
        return ["All"]
    return ["All"] + df["class_name"].tolist()


def get_active_classes_only() -> list[str]:
    df = run_query(
        "SELECT class_name FROM classes WHERE is_active = 1 ORDER BY class_name",
        fetch=True,
    )
    if df is None or df.empty:
        return []
    return df["class_name"].tolist()


def get_all_classes() -> pd.DataFrame:
    df = run_query(
        "SELECT id, class_name, is_active FROM classes ORDER BY class_name",
        fetch=True,
    )
    return df if df is not None else pd.DataFrame()


def add_class_record(class_name: str) -> None:
    run_query(
        "INSERT INTO classes (class_name, is_active) VALUES (?, 1) ON CONFLICT(class_name) DO UPDATE SET is_active = 1",
        (class_name.strip(),),
    )


def set_class_active(class_name: str, is_active: bool) -> None:
    run_query(
        "UPDATE classes SET is_active = ? WHERE class_name = ?",
        (1 if is_active else 0, class_name),
    )


def get_students(class_filter: str = "All") -> pd.DataFrame:
    if class_filter == "All":
        return run_query(
            """
            SELECT id, student_code, roll_no, name, class_name, section, father_name, contact, father_job,
                   address, admission_number, blood_group, disease, driver_info, remarks
            FROM students
            ORDER BY class_name, section, CAST(roll_no AS INTEGER), roll_no
            """,
            fetch=True,
        )
    return run_query(
        """
        SELECT id, student_code, roll_no, name, class_name, section, father_name, contact, father_job,
               address, admission_number, blood_group, disease, driver_info, remarks
        FROM students
        WHERE class_name = ?
        ORDER BY section, CAST(roll_no AS INTEGER), roll_no
        """,
        (class_filter,),
        fetch=True,
    )


def delete_student_record(student_id: int) -> None:
    attendance_rows = run_query("SELECT * FROM attendance WHERE student_id = ?", (student_id,), fetch=True)
    marks_rows = run_query("SELECT * FROM marks WHERE student_id = ?", (student_id,), fetch=True)
    student_row = run_query("SELECT * FROM students WHERE id = ?", (student_id,), fetch=True)
    archive_records("attendance", attendance_rows)
    archive_records("mark", marks_rows)
    archive_records("student", student_row)
    run_query("DELETE FROM attendance WHERE student_id = ?", (student_id,))
    run_query("DELETE FROM marks WHERE student_id = ?", (student_id,))
    run_query("DELETE FROM students WHERE id = ?", (student_id,))


def delete_subject_record(subject_id: int) -> None:
    marks_rows = run_query(
        """
        SELECT * FROM marks
        WHERE assessment_id IN (SELECT id FROM assessments WHERE subject_id = ?)
        """,
        (subject_id,),
        fetch=True,
    )
    assessment_rows = run_query("SELECT * FROM assessments WHERE subject_id = ?", (subject_id,), fetch=True)
    subject_row = run_query("SELECT * FROM subjects WHERE id = ?", (subject_id,), fetch=True)
    archive_records("mark", marks_rows)
    archive_records("assessment", assessment_rows)
    archive_records("subject", subject_row)
    run_query(
        """
        DELETE FROM marks
        WHERE assessment_id IN (SELECT id FROM assessments WHERE subject_id = ?)
        """,
        (subject_id,),
    )
    run_query("DELETE FROM assessments WHERE subject_id = ?", (subject_id,))
    run_query("DELETE FROM subjects WHERE id = ?", (subject_id,))


def delete_assessment_record(assessment_id: int) -> None:
    marks_rows = run_query("SELECT * FROM marks WHERE assessment_id = ?", (assessment_id,), fetch=True)
    assessment_row = run_query("SELECT * FROM assessments WHERE id = ?", (assessment_id,), fetch=True)
    archive_records("mark", marks_rows)
    archive_records("assessment", assessment_row)
    run_query("DELETE FROM marks WHERE assessment_id = ?", (assessment_id,))
    run_query("DELETE FROM assessments WHERE id = ?", (assessment_id,))


def get_subjects() -> pd.DataFrame:
    return run_query(
        "SELECT id, subject_name, COALESCE(teacher_name, '') AS teacher_name FROM subjects ORDER BY subject_name",
        fetch=True,
    )


def get_assessments() -> pd.DataFrame:
    return run_query(
        """
        SELECT a.id, a.title, a.assessment_type, a.max_marks, a.date, s.subject_name
        FROM assessments a
        JOIN subjects s ON s.id = a.subject_id
        ORDER BY a.date DESC
        """,
        fetch=True,
    )


def export_excel(class_filter: str = "All") -> BytesIO:
    students = get_students(class_filter)
    subjects = run_query("SELECT * FROM subjects ORDER BY subject_name", fetch=True)
    student_filter_clause = ""
    params: tuple = ()
    if class_filter != "All":
        student_filter_clause = "WHERE st.class_name = ?"
        params = (class_filter,)

    attendance = run_query(
        f"""
        SELECT st.student_code, st.roll_no, st.name, st.class_name, st.section, a.date, a.status
        FROM attendance a
        JOIN students st ON st.id = a.student_id
        {student_filter_clause}
        ORDER BY a.date DESC, st.roll_no
        """,
        params,
        fetch=True,
    )
    assessments = run_query(
        """
        SELECT a.id, a.title, a.assessment_type, a.max_marks, a.date, s.subject_name
        FROM assessments a
        JOIN subjects s ON s.id = a.subject_id
        ORDER BY a.date DESC
        """,
        fetch=True,
    )
    marks = run_query(
        f"""
        SELECT st.student_code, st.roll_no, st.name, a.title, a.assessment_type, sub.subject_name, a.max_marks, m.obtained_marks
        FROM marks m
        JOIN students st ON st.id = m.student_id
        JOIN assessments a ON a.id = m.assessment_id
        JOIN subjects sub ON sub.id = a.subject_id
        {student_filter_clause}
        ORDER BY st.roll_no
        """,
        params,
        fetch=True,
    )
    analytics = build_student_analytics(class_filter)
    users = run_query("SELECT id, username, role FROM users ORDER BY username", fetch=True)
    attendance_register = build_attendance_register(class_filter)

    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        with_index(students.drop(columns=["id"], errors="ignore")).to_excel(writer, sheet_name="Students", index=False)
        with_index(subjects.drop(columns=["id"], errors="ignore")).to_excel(writer, sheet_name="Subjects", index=False)
        with_index(attendance).to_excel(writer, sheet_name="Attendance", index=False)
        with_index(assessments.drop(columns=["id"], errors="ignore")).to_excel(writer, sheet_name="Assessments", index=False)
        with_index(marks).to_excel(writer, sheet_name="Marks", index=False)
        with_index(analytics).to_excel(writer, sheet_name="Analytics", index=False)
        with_index(users).to_excel(writer, sheet_name="Users", index=False)
        with_index(attendance_register).to_excel(writer, sheet_name="Attendance Register", index=False)
        format_excel_workbook(writer)
    output.seek(0)
    return output


def format_excel_workbook(writer: pd.ExcelWriter) -> None:
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    header_font = Font(color="FFFFFF", bold=True)
    center = Alignment(horizontal="center", vertical="center")
    for sheet in writer.book.worksheets:
        sheet.freeze_panes = "A2"
        max_col = sheet.max_column
        max_row = sheet.max_row
        for col in range(1, max_col + 1):
            cell = sheet.cell(row=1, column=col)
            cell.fill = header_fill
            cell.font = header_font
            cell.alignment = center
            max_len = len(str(cell.value or ""))
            for row in range(2, max_row + 1):
                val = sheet.cell(row=row, column=col).value
                max_len = max(max_len, len(str(val or "")))
            sheet.column_dimensions[sheet.cell(row=1, column=col).column_letter].width = min(max_len + 2, 40)


def build_attendance_register(class_filter: str = "All") -> pd.DataFrame:
    clause = ""
    params: tuple = ()
    if class_filter != "All":
        clause = "WHERE st.class_name = ?"
        params = (class_filter,)
    raw = run_query(
        f"""
        SELECT st.student_code, st.name, st.class_name, st.section, a.date, a.status
        FROM attendance a
        JOIN students st ON st.id = a.student_id
        {clause}
        ORDER BY st.class_name, st.section, CAST(st.roll_no AS INTEGER), st.roll_no
        """,
        params,
        fetch=True,
    )
    if raw is None or raw.empty:
        return pd.DataFrame()
    pivot = raw.pivot_table(
        index=["student_code", "name", "class_name", "section"],
        columns="date",
        values="status",
        aggfunc="first",
    ).reset_index()
    pivot.columns.name = None
    return pivot


def create_class_backup_file(class_name: str) -> Path:
    backups_dir = Path(__file__).parent / "backups"
    backups_dir.mkdir(exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    file_path = backups_dir / f"class_backup_{class_name}_{timestamp}.xlsx".replace(" ", "_")
    payload = export_excel(class_name)
    with open(file_path, "wb") as fp:
        fp.write(payload.getvalue())
    return file_path


def build_student_analytics(class_filter: str = "All") -> pd.DataFrame:
    students = get_students(class_filter)
    if students.empty:
        return pd.DataFrame()

    attendance = run_query(
        """
        SELECT student_id,
               SUM(CASE WHEN status = 'P' THEN 1 ELSE 0 END) AS present_count,
               COUNT(*) AS total_count
        FROM attendance
        GROUP BY student_id
        """,
        fetch=True,
    )
    marks = run_query(
        """
        SELECT m.student_id,
               SUM(m.obtained_marks) AS total_obtained,
               SUM(a.max_marks) AS total_max
        FROM marks m
        JOIN assessments a ON a.id = m.assessment_id
        GROUP BY m.student_id
        """,
        fetch=True,
    )

    report = students.copy()
    report["attendance_percent"] = 0.0
    report["overall_percent"] = 0.0

    if not attendance.empty:
        attendance["attendance_percent"] = (attendance["present_count"] / attendance["total_count"]) * 100
        report = report.merge(attendance[["student_id", "attendance_percent"]], left_on="id", right_on="student_id", how="left")
        report["attendance_percent"] = report["attendance_percent_y"].fillna(0)
        report = report.drop(columns=[c for c in ["student_id", "attendance_percent_x", "attendance_percent_y"] if c in report.columns])

    if not marks.empty:
        marks["overall_percent"] = (marks["total_obtained"] / marks["total_max"]) * 100
        report = report.merge(marks[["student_id", "overall_percent"]], left_on="id", right_on="student_id", how="left")
        report["overall_percent"] = report["overall_percent_y"].fillna(0)
        report = report.drop(columns=[c for c in ["student_id", "overall_percent_x", "overall_percent_y"] if c in report.columns])

    return report[["roll_no", "name", "class_name", "section", "attendance_percent", "overall_percent"]].sort_values("roll_no")


def build_subject_analytics(class_filter: str = "All") -> pd.DataFrame:
    clause = ""
    params: tuple = ()
    if class_filter != "All":
        clause = "WHERE st.class_name = ?"
        params = (class_filter,)

    df = run_query(
        f"""
        SELECT sub.subject_name,
               AVG(m.obtained_marks) AS avg_obtained,
               AVG(a.max_marks) AS avg_max,
               COUNT(*) AS entries
        FROM marks m
        JOIN students st ON st.id = m.student_id
        JOIN assessments a ON a.id = m.assessment_id
        JOIN subjects sub ON sub.id = a.subject_id
        {clause}
        GROUP BY sub.subject_name
        ORDER BY sub.subject_name
        """,
        params,
        fetch=True,
    )
    if df is None or df.empty:
        return pd.DataFrame()
    df["avg_percent"] = (df["avg_obtained"] / df["avg_max"]) * 100
    return df


def build_category_analytics(class_filter: str = "All") -> pd.DataFrame:
    clause = ""
    params: tuple = ()
    if class_filter != "All":
        clause = "WHERE st.class_name = ?"
        params = (class_filter,)
    df = run_query(
        f"""
        SELECT st.student_code, st.name, st.class_name, a.assessment_type,
               SUM(m.obtained_marks) AS obtained, SUM(a.max_marks) AS max_marks
        FROM marks m
        JOIN students st ON st.id = m.student_id
        JOIN assessments a ON a.id = m.assessment_id
        {clause}
        GROUP BY st.student_code, st.name, st.class_name, a.assessment_type
        """,
        params,
        fetch=True,
    )
    if df is None or df.empty:
        return pd.DataFrame()
    df["percent"] = (df["obtained"] / df["max_marks"]) * 100
    return df


def get_assessment_marks_for_student(student_id: int) -> pd.DataFrame:
    return run_query(
        """
        SELECT sub.subject_name, a.title, a.assessment_type, a.max_marks, m.obtained_marks
        FROM marks m
        JOIN assessments a ON a.id = m.assessment_id
        JOIN subjects sub ON sub.id = a.subject_id
        WHERE m.student_id = ?
        ORDER BY sub.subject_name, a.date
        """,
        (student_id,),
        fetch=True,
    )


def get_student_attendance_summary(student_id: int) -> tuple[int, int, float]:
    df = run_query(
        """
        SELECT
            SUM(CASE WHEN status = 'P' THEN 1 ELSE 0 END) AS present_count,
            COUNT(*) AS total_count
        FROM attendance
        WHERE student_id = ?
        """,
        (student_id,),
        fetch=True,
    )
    if df is None or df.empty:
        return 0, 0, 0.0
    present = int(df.iloc[0]["present_count"] or 0)
    total = int(df.iloc[0]["total_count"] or 0)
    percent = (present / total * 100) if total else 0.0
    return present, total, percent


def build_report_card_html(student_row: pd.Series) -> str:
    student_id = int(student_row["id"])
    marks_df = get_assessment_marks_for_student(student_id)
    present, total, attendance_percent = get_student_attendance_summary(student_id)
    total_obtained = float(marks_df["obtained_marks"].sum()) if not marks_df.empty else 0.0
    total_max = float(marks_df["max_marks"].sum()) if not marks_df.empty else 0.0
    overall_percent = (total_obtained / total_max * 100) if total_max else 0.0

    marks_rows = ""
    if marks_df.empty:
        marks_rows = "<tr><td colspan='5'>No marks entered yet.</td></tr>"
    else:
        for _, row in marks_df.iterrows():
            marks_rows += (
                f"<tr><td>{row['subject_name']}</td><td>{row['title']}</td>"
                f"<td>{row['assessment_type']}</td><td>{row['obtained_marks']:.2f}</td><td>{row['max_marks']:.2f}</td></tr>"
            )

    health_info = student_row.get("disease") or "None"
    return f"""
    <html>
    <head>
      <style>
        body {{ font-family: Arial, sans-serif; margin: 24px; background: #f8fafc; }}
        .card {{ background: white; border: 2px solid #1f4e79; border-radius: 12px; padding: 18px; }}
        .school {{ text-align: center; color: #1f4e79; margin-bottom: 12px; }}
        .meta-grid {{ display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }}
        table {{ border-collapse: collapse; width: 100%; margin-top: 12px; }}
        th, td {{ border: 1px solid #333; padding: 8px; text-align: left; }}
        th {{ background: #e6e6e6; }}
        .summary {{ margin-top: 10px; padding: 10px; background: #eef6ff; border-radius: 8px; }}
      </style>
    </head>
    <body>
      <div class="card">
        <div class="school">
          <h1>ABC Public School</h1>
          <h2>Student Report Card</h2>
        </div>
        <div class="meta-grid">
          <p><b>Student ID:</b> {student_row.get('student_code', '-')}</p>
          <p><b>Admission #:</b> {student_row.get('admission_number', '-')}</p>
          <p><b>Name:</b> {student_row['name']}</p>
          <p><b>Father Name:</b> {student_row.get('father_name', '-')}</p>
          <p><b>Class/Section:</b> {student_row['class_name']} / {student_row['section'] or '-'}</p>
          <p><b>Contact:</b> {student_row.get('contact', '-')}</p>
          <p><b>Blood Group:</b> {student_row.get('blood_group', '-')}</p>
          <p><b>Health Notes:</b> {health_info}</p>
        </div>
        <h3>Assessment Detail</h3>
        <table>
          <tr><th>Subject</th><th>Assessment</th><th>Type</th><th>Obtained</th><th>Max</th></tr>
          {marks_rows}
        </table>
        <div class="summary">
          <p><b>Attendance:</b> {present}/{total} ({attendance_percent:.2f}%)</p>
          <p><b>Overall Marks:</b> {total_obtained:.2f}/{total_max:.2f} ({overall_percent:.2f}%)</p>
          <p><b>Remarks:</b> {student_row.get('remarks', '') or 'N/A'}</p>
        </div>
      </div>
    </body>
    </html>
    """


st.title("Class Management System")
inject_custom_css()
if "user" not in st.session_state:
    st.session_state["user"] = None

if st.session_state["user"] is None:
    st.subheader("Login")
    with st.form("login_form"):
        username = st.text_input("Username")
        password = st.text_input("Password", type="password")
        login_btn = st.form_submit_button("Login")
    if login_btn:
        user = authenticate_user(username.strip(), password)
        if user:
            st.session_state["user"] = user
            st.rerun()
        else:
            st.error("Invalid username or password.")
    st.info("Default admin login: username `admin`, password `admin123`")
    st.stop()

user = st.session_state["user"]
if user is None:
    st.error("Session expired. Please log in again.")
    st.stop()

render_app_header()
st.sidebar.success(f"Logged in as {user['username']} ({user['role']})")
if st.sidebar.button("Logout"):
    st.session_state["user"] = None
    st.rerun()

class_filter = st.sidebar.selectbox("Filter by Class", get_classes())

menu_items = [
    "Dashboard",
    "Students",
    "Class Management",
    "Subjects",
    "Attendance",
    "Attendance Register",
    "Assessments",
    "Marks",
    "Analytics",
    "Smart Tasks",
    "Report Cards",
    "Export Excel",
    "About",
]
if user["role"] == "admin":
    menu_items.append("Users")
    menu_items.append("Recycle Bin")
if "sidebar_menu" not in st.session_state or st.session_state["sidebar_menu"] not in menu_items:
    st.session_state["sidebar_menu"] = "Dashboard"
menu = st.sidebar.radio(
    "Menu",
    menu_items,
    index=menu_items.index(st.session_state["sidebar_menu"]),
    key="sidebar_menu",
)

if menu == "Dashboard":
    render_dashboard(class_filter)
elif menu == "Students":
    st.subheader("Add Student")
    active_classes = get_active_classes_only()
    if not active_classes:
        st.warning("No active class found. Create a class first in Class Management.")
        st.stop()
    with st.form("student_form"):
        roll_no = st.text_input("Roll Number")
        name = st.text_input("Student Name")
        class_name = st.selectbox("Class", active_classes)
        section = st.text_input("Section")
        father_name = st.text_input("Father Name")
        contact = st.text_input("Contact Number")
        father_job = st.text_input("Father Job")
        address = st.text_area("Address")
        admission_number = st.text_input("Admission Number")
        blood_group = st.selectbox("Blood Group", ["", "A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-"])
        disease = st.text_input("Any Disease / Medical Condition")
        driver_info = st.text_input("Driver Info")
        remarks = st.text_area("Remarks")
        submit = st.form_submit_button("Save Student")

    if submit:
        if not roll_no or not name or not class_name or not section:
            st.error("Roll number, name, class, and section are required.")
        else:
            try:
                student_code = build_student_code(class_name, section, roll_no)
                run_query(
                    """
                    INSERT INTO students (
                        roll_no, student_code, name, class_name, section, father_name, contact, father_job,
                        address, admission_number, blood_group, disease, driver_info, remarks
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        roll_no.strip(),
                        student_code,
                        name.strip(),
                        class_name.strip(),
                        section.strip(),
                        father_name.strip(),
                        contact.strip(),
                        father_job.strip(),
                        address.strip(),
                        admission_number.strip(),
                        blood_group.strip(),
                        disease.strip(),
                        driver_info.strip(),
                        remarks.strip(),
                    ),
                )
                st.success(f"Student saved. Student ID: {student_code}")
            except Exception as exc:
                st.error(f"Could not save student: {exc}")

    st.subheader("Update Existing Student")
    all_students_for_edit = get_students("All")
    if all_students_for_edit is None or all_students_for_edit.empty:
        st.info("No student available to update.")
    else:
        student_edit_options = {
            f"{(row.get('student_code') or row['roll_no'])} - {row['name']} ({row['class_name']})": int(row["id"])
            for _, row in all_students_for_edit.iterrows()
        }
        selected_student_key = st.selectbox("Select Student to Update", list(student_edit_options.keys()))
        selected_student_id = student_edit_options[selected_student_key]
        selected_student = all_students_for_edit[all_students_for_edit["id"] == selected_student_id].iloc[0]
        with st.form("update_student_form"):
            u_roll_no = st.text_input("Roll Number", value=safe_text(selected_student.get("roll_no")))
            u_name = st.text_input("Student Name", value=safe_text(selected_student.get("name")))
            edit_classes = get_active_classes_only()
            existing_class = safe_text(selected_student.get("class_name"))
            if existing_class and existing_class not in edit_classes:
                edit_classes = edit_classes + [existing_class]
            class_idx = edit_classes.index(existing_class) if existing_class in edit_classes else 0
            u_class_name = st.selectbox("Class", edit_classes, index=class_idx)
            u_section = st.text_input("Section", value=safe_text(selected_student.get("section")))
            u_father_name = st.text_input("Father Name", value=safe_text(selected_student.get("father_name")))
            u_contact = st.text_input("Contact Number", value=safe_text(selected_student.get("contact")))
            u_father_job = st.text_input("Father Job", value=safe_text(selected_student.get("father_job")))
            u_address = st.text_area("Address", value=safe_text(selected_student.get("address")))
            blood_options = ["", "A+", "A-", "B+", "B-", "AB+", "AB-", "O+", "O-"]
            existing_blood = safe_text(selected_student.get("blood_group"))
            blood_idx = blood_options.index(existing_blood) if existing_blood in blood_options else 0
            u_blood_group = st.selectbox("Blood Group", blood_options, index=blood_idx)
            u_admission_number = st.text_input("Admission Number", value=safe_text(selected_student.get("admission_number")))
            u_disease = st.text_input("Any Disease / Medical Condition", value=safe_text(selected_student.get("disease")))
            u_driver_info = st.text_input("Driver Info", value=safe_text(selected_student.get("driver_info")))
            u_remarks = st.text_area("Remarks", value=safe_text(selected_student.get("remarks")))
            update_student_btn = st.form_submit_button("Update Student")
        if update_student_btn:
            if not u_roll_no or not u_name or not u_class_name or not u_section:
                st.error("Roll number, name, class, and section are required.")
            else:
                try:
                    new_code = build_student_code(u_class_name, u_section, u_roll_no)
                    run_query(
                        """
                        UPDATE students
                        SET roll_no = ?, student_code = ?, name = ?, class_name = ?, section = ?,
                            father_name = ?, contact = ?, father_job = ?, address = ?, admission_number = ?,
                            blood_group = ?, disease = ?, driver_info = ?, remarks = ?
                        WHERE id = ?
                        """,
                        (
                            u_roll_no.strip(),
                            new_code,
                            u_name.strip(),
                            u_class_name.strip(),
                            u_section.strip(),
                            u_father_name.strip(),
                            u_contact.strip(),
                            u_father_job.strip(),
                            u_address.strip(),
                            u_admission_number.strip(),
                            u_blood_group.strip(),
                            u_disease.strip(),
                            u_driver_info.strip(),
                            u_remarks.strip(),
                            selected_student_id,
                        ),
                    )
                    st.success("Student updated successfully.")
                    st.rerun()
                except Exception as exc:
                    st.error(f"Could not update student: {exc}")

    st.subheader("All Students")
    students = get_students(class_filter)
    visible_students = students.drop(columns=["id"], errors="ignore")
    st.dataframe(with_index(visible_students), use_container_width=True)

    st.subheader("Delete Student")
    if students.empty:
        st.info("No student available to delete.")
    else:
        student_options = {
            f"{(row.get('student_code') or row['roll_no'])} - {row['name']} ({row['class_name']})": int(row["id"])
            for _, row in students.iterrows()
        }
        selected_student_label = st.selectbox("Select Student to Delete", list(student_options.keys()))
        confirm_delete = st.checkbox("I understand this will delete attendance and marks of this student.")
        if st.button("Delete Selected Student", type="primary"):
            if not confirm_delete:
                st.warning("Please confirm before deleting.")
            else:
                delete_student_record(student_options[selected_student_label])
                st.success("Student record deleted successfully.")
                st.rerun()

elif menu == "Class Management":
    st.subheader("Add New Class")
    with st.form("class_form"):
        new_class_name = st.text_input("Class Name (e.g., 9A, 10-B)")
        add_class_btn = st.form_submit_button("Add / Activate Class")
    if add_class_btn:
        if not new_class_name.strip():
            st.error("Class name is required.")
        else:
            add_class_record(new_class_name)
            st.success("Class saved and activated.")
            st.rerun()

    st.subheader("Passout / Archive Class")
    classes_df = get_all_classes()
    if classes_df is None or classes_df.empty:
        st.info("No class available.")
    else:
        active_df = classes_df[classes_df["is_active"] == 1]
        if active_df.empty:
            st.info("No active class available for passout.")
        else:
            class_options = active_df["class_name"].tolist()
            selected_passout_class = st.selectbox("Select Class for Passout", class_options)
            confirm_passout = st.checkbox(
                "I understand this will archive and deactivate this class.",
                key="confirm_passout_class",
            )
            if st.button("Passout Selected Class", type="primary"):
                if not confirm_passout:
                    st.warning("Please confirm before passout.")
                else:
                    backup_file = create_class_backup_file(selected_passout_class)
                    set_class_active(selected_passout_class, False)
                    st.success(f"Class passout completed. Backup saved: {backup_file}")
                    st.rerun()

    st.subheader("All Classes")
    if classes_df is None or classes_df.empty:
        st.info("No classes found.")
    else:
        display_df = classes_df.copy()
        display_df["status"] = display_df["is_active"].map({1: "Active", 0: "Archived"})
        st.dataframe(with_index(display_df[["class_name", "status"]]), use_container_width=True)

elif menu == "Subjects":
    st.subheader("Add Subject")
    with st.form("subject_form"):
        subject_name = st.text_input("Subject Name")
        teacher_name = st.text_input("Teacher Name")
        submit = st.form_submit_button("Save Subject")
    if submit:
        if not subject_name:
            st.error("Subject name is required.")
        else:
            try:
                run_query(
                    "INSERT INTO subjects (subject_name, teacher_name) VALUES (?, ?)",
                    (subject_name.strip(), teacher_name.strip()),
                )
                st.success("Subject saved.")
            except Exception as exc:
                st.error(f"Could not save subject: {exc}")

    st.subheader("Update Existing Subject")
    subjects_edit_df = get_subjects()
    if subjects_edit_df is None or subjects_edit_df.empty:
        st.info("No subject available to update.")
    else:
        subject_edit_options = {
            f"{row['subject_name']} (Teacher: {row['teacher_name'] or '-'})": int(row["id"])
            for _, row in subjects_edit_df.iterrows()
        }
        selected_subject_key = st.selectbox("Select Subject to Update", list(subject_edit_options.keys()))
        selected_subject_id = subject_edit_options[selected_subject_key]
        selected_subject = subjects_edit_df[subjects_edit_df["id"] == selected_subject_id].iloc[0]
        with st.form("update_subject_form"):
            u_subject_name = st.text_input("Subject Name", value=safe_text(selected_subject.get("subject_name")))
            u_teacher_name = st.text_input("Teacher Name", value=safe_text(selected_subject.get("teacher_name")))
            update_subject_btn = st.form_submit_button("Update Subject")
        if update_subject_btn:
            try:
                run_query(
                    "UPDATE subjects SET subject_name = ?, teacher_name = ? WHERE id = ?",
                    (u_subject_name.strip(), u_teacher_name.strip(), selected_subject_id),
                )
                st.success("Subject updated successfully.")
                st.rerun()
            except Exception as exc:
                st.error(f"Could not update subject: {exc}")

    st.subheader("All Subjects")
    subjects_df = get_subjects()
    st.dataframe(with_index(subjects_df), use_container_width=True)

    st.subheader("Delete Subject")
    if subjects_df is None or subjects_df.empty:
        st.info("No subject available to delete.")
    else:
        subject_options = {
            f"{row['subject_name']} (Teacher: {row['teacher_name'] or '-'})": int(row["id"])
            for _, row in subjects_df.iterrows()
        }
        selected_subject = st.selectbox("Select Subject to Delete", list(subject_options.keys()))
        confirm_subject_delete = st.checkbox(
            "I understand this will delete related assessments and marks.",
            key="confirm_subject_delete",
        )
        if st.button("Delete Selected Subject", type="primary"):
            if not confirm_subject_delete:
                st.warning("Please confirm before deleting.")
            else:
                delete_subject_record(subject_options[selected_subject])
                st.success("Subject and related data deleted.")
                st.rerun()

elif menu == "Attendance":
    st.subheader("Mark Attendance")
    students = get_students(class_filter)
    if students.empty:
        st.warning("Add students first.")
    else:
        selected_date = st.date_input("Date", value=date.today())
        st.caption("Quick key: P = Present, A = Absent, L = Leave")
        with st.form("attendance_form"):
            for _, row in students.iterrows():
                c1, c2 = st.columns([2, 1])
                with c1:
                    code = row["student_code"] if row["student_code"] else build_student_code(row["class_name"], row["section"] or "-", row["roll_no"])
                    st.write(f"{code} | {row['name']}")
                with c2:
                    st.selectbox(
                        "Status",
                        options=["P", "A", "L"],
                        key=f"att_{selected_date.isoformat()}_{row['id']}",
                        label_visibility="collapsed",
                    )
            save_attendance = st.form_submit_button("Save Attendance")
        if save_attendance:
            for _, row in students.iterrows():
                run_query(
                    """
                    INSERT INTO attendance (student_id, date, status)
                    VALUES (?, ?, ?)
                    ON CONFLICT(student_id, date) DO UPDATE SET status=excluded.status
                    """,
                    (
                        int(row["id"]),
                        selected_date.isoformat(),
                        st.session_state[f"att_{selected_date.isoformat()}_{row['id']}"],
                    ),
                )
            st.success("Attendance saved.")

        st.subheader("Update Single Attendance Entry")
        attendance_single = run_query(
            f"""
            SELECT a.id, st.student_code, st.name, a.date, a.status
            FROM attendance a
            JOIN students st ON st.id = a.student_id
            WHERE a.date = ? {"AND st.class_name = ?" if class_filter != "All" else ""}
            ORDER BY st.class_name, st.section, CAST(st.roll_no AS INTEGER), st.roll_no
            """,
            (selected_date.isoformat(), class_filter) if class_filter != "All" else (selected_date.isoformat(),),
            fetch=True,
        )
        if attendance_single is None or attendance_single.empty:
            st.info("No attendance entry found for selected date.")
        else:
            att_options = {
                f"{row['student_code']} - {row['name']} ({row['date']})": int(row["id"])
                for _, row in attendance_single.iterrows()
            }
            selected_att_key = st.selectbox("Select Entry to Update", list(att_options.keys()))
            selected_att_id = att_options[selected_att_key]
            selected_att_row = attendance_single[attendance_single["id"] == selected_att_id].iloc[0]
            current_status = safe_text(selected_att_row.get("status")) if safe_text(selected_att_row.get("status")) in ["P", "A", "L"] else "P"
            new_att_status = st.selectbox(
                "New Status",
                ["P", "A", "L"],
                index=["P", "A", "L"].index(current_status),
                key="single_att_update_status",
            )
            if st.button("Update Attendance Entry"):
                run_query("UPDATE attendance SET status = ? WHERE id = ?", (new_att_status, selected_att_id))
                st.success("Attendance entry updated.")
                st.rerun()

        attendance_view = run_query(
            f"""
            SELECT st.student_code, st.name, st.class_name, st.section, a.date, a.status
            FROM attendance a
            JOIN students st ON st.id = a.student_id
            WHERE a.date = ? {"AND st.class_name = ?" if class_filter != "All" else ""}
            ORDER BY st.class_name, st.section, CAST(st.roll_no AS INTEGER), st.roll_no
            """,
            (selected_date.isoformat(), class_filter) if class_filter != "All" else (selected_date.isoformat(),),
            fetch=True,
        )
        st.subheader(f"Attendance Records - {selected_date.isoformat()}")
        if attendance_view is None or attendance_view.empty:
            st.info("No attendance marked for this date.")
        else:
            styled = with_index(attendance_view).style.map(status_color, subset=["status"])
            st.dataframe(styled, use_container_width=True)

        st.subheader("Delete Attendance Data")
        confirm_attendance_delete = st.checkbox(
            f"Delete all attendance for {selected_date.isoformat()}",
            key="confirm_attendance_delete",
        )
        if st.button("Delete Attendance of Selected Date", type="primary"):
            if not confirm_attendance_delete:
                st.warning("Please confirm before deleting.")
            else:
                if class_filter == "All":
                    rows = run_query("SELECT * FROM attendance WHERE date = ?", (selected_date.isoformat(),), fetch=True)
                    archive_records("attendance", rows)
                    run_query("DELETE FROM attendance WHERE date = ?", (selected_date.isoformat(),))
                else:
                    rows = run_query(
                        """
                        SELECT * FROM attendance
                        WHERE date = ?
                          AND student_id IN (SELECT id FROM students WHERE class_name = ?)
                        """,
                        (selected_date.isoformat(), class_filter),
                        fetch=True,
                    )
                    archive_records("attendance", rows)
                    run_query(
                        """
                        DELETE FROM attendance
                        WHERE date = ?
                          AND student_id IN (SELECT id FROM students WHERE class_name = ?)
                        """,
                        (selected_date.isoformat(), class_filter),
                    )
                st.success("Attendance deleted for selected date.")
                st.rerun()

elif menu == "Attendance Register":
    st.subheader("Attendance Register (All Dates)")
    register_df = build_attendance_register(class_filter)
    if register_df is None or register_df.empty:
        st.info("No attendance records available yet.")
    else:
        st.dataframe(with_index(register_df), use_container_width=True)
        register_output = BytesIO()
        with pd.ExcelWriter(register_output, engine="openpyxl") as writer:
            with_index(register_df).to_excel(writer, sheet_name="Attendance Register", index=False)
            format_excel_workbook(writer)
        register_output.seek(0)
        st.download_button(
            "Download Attendance Register (Excel)",
            data=register_output,
            file_name=f"attendance_register_{class_filter}_{date.today().isoformat()}.xlsx".replace(" ", "_"),
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

elif menu == "Assessments":
    st.subheader("Create Assessment")
    subjects = get_subjects()
    if subjects.empty:
        st.warning("Add subjects first.")
    else:
        with st.form("assessment_form"):
            title = st.text_input("Title (e.g., Quiz 1)")
            assessment_type = st.selectbox("Type", ["sessional", "quiz", "task", "subject_exam"])
            subject_name = st.selectbox("Subject", subjects["subject_name"].tolist())
            max_marks = st.number_input("Max Marks", min_value=1.0, value=20.0, step=1.0)
            a_date = st.date_input("Date", value=date.today())
            submit = st.form_submit_button("Save Assessment")
        if submit:
            subject_id = int(subjects.loc[subjects["subject_name"] == subject_name, "id"].iloc[0])
            run_query(
                "INSERT INTO assessments (title, assessment_type, subject_id, max_marks, date) VALUES (?, ?, ?, ?, ?)",
                (title.strip(), assessment_type, subject_id, max_marks, a_date.isoformat()),
            )
            st.success("Assessment saved.")

    st.subheader("Update Existing Assessment")
    assessments_edit_df = get_assessments()
    if assessments_edit_df is None or assessments_edit_df.empty:
        st.info("No assessment available to update.")
    else:
        assessment_edit_options = {
            f"{row['title']} | {row['assessment_type']} | {row['subject_name']} | {row['date']}": int(row["id"])
            for _, row in assessments_edit_df.iterrows()
        }
        selected_assessment_key = st.selectbox("Select Assessment to Update", list(assessment_edit_options.keys()))
        selected_assessment_id = assessment_edit_options[selected_assessment_key]
        selected_assessment = assessments_edit_df[assessments_edit_df["id"] == selected_assessment_id].iloc[0]
        subject_names = subjects["subject_name"].tolist() if subjects is not None and not subjects.empty else []
        with st.form("update_assessment_form"):
            u_title = st.text_input("Title", value=safe_text(selected_assessment.get("title")))
            u_type_values = ["sessional", "quiz", "task", "subject_exam"]
            selected_type = safe_text(selected_assessment.get("assessment_type"))
            type_idx = u_type_values.index(selected_type) if selected_type in u_type_values else 0
            u_type = st.selectbox("Type", u_type_values, index=type_idx)
            current_sub_name = safe_text(selected_assessment.get("subject_name"))
            current_sub_idx = subject_names.index(current_sub_name) if current_sub_name in subject_names else 0
            u_subject_name = st.selectbox("Subject", subject_names, index=current_sub_idx)
            u_max_marks = st.number_input("Max Marks", min_value=1.0, value=float(selected_assessment.get("max_marks")))
            u_date = st.date_input("Date", value=pd.to_datetime(selected_assessment.get("date")).date())
            update_assessment_btn = st.form_submit_button("Update Assessment")
        if update_assessment_btn:
            try:
                u_subject_id = int(subjects.loc[subjects["subject_name"] == u_subject_name, "id"].iloc[0])
                run_query(
                    """
                    UPDATE assessments
                    SET title = ?, assessment_type = ?, subject_id = ?, max_marks = ?, date = ?
                    WHERE id = ?
                    """,
                    (u_title.strip(), u_type, u_subject_id, u_max_marks, u_date.isoformat(), selected_assessment_id),
                )
                st.success("Assessment updated successfully.")
                st.rerun()
            except Exception as exc:
                st.error(f"Could not update assessment: {exc}")

    st.subheader("All Assessments")
    assessments_df = get_assessments()
    st.dataframe(with_index(assessments_df), use_container_width=True)

    st.subheader("Delete Assessment")
    if assessments_df is None or assessments_df.empty:
        st.info("No assessment available to delete.")
    else:
        assessment_options = {
            f"{row['title']} | {row['assessment_type']} | {row['subject_name']} | {row['date']}": int(row["id"])
            for _, row in assessments_df.iterrows()
        }
        selected_assessment = st.selectbox("Select Assessment to Delete", list(assessment_options.keys()))
        confirm_assessment_delete = st.checkbox(
            "I understand this will delete related marks.",
            key="confirm_assessment_delete",
        )
        if st.button("Delete Selected Assessment", type="primary"):
            if not confirm_assessment_delete:
                st.warning("Please confirm before deleting.")
            else:
                delete_assessment_record(assessment_options[selected_assessment])
                st.success("Assessment and related marks deleted.")
                st.rerun()

elif menu == "Marks":
    st.subheader("Enter Marks")
    students = get_students(class_filter)
    assessments = get_assessments()
    if students.empty or assessments.empty:
        st.warning("Add students and assessments first.")
    else:
        assessment_label = st.selectbox(
            "Select Assessment",
            [f"{r['title']} | {r['assessment_type']} | {r['subject_name']} | Max {r['max_marks']}" for _, r in assessments.iterrows()],
        )
        selected = assessments.iloc[
            [f"{r['title']} | {r['assessment_type']} | {r['subject_name']} | Max {r['max_marks']}" for _, r in assessments.iterrows()].index(
                assessment_label
            )
        ]
        assessment_id = int(selected["id"])
        max_marks = float(selected["max_marks"])

        with st.form("marks_form"):
            for _, row in students.iterrows():
                st.number_input(
                    f"{row['roll_no']} - {row['name']}",
                    min_value=0.0,
                    max_value=max_marks,
                    value=0.0,
                    step=1.0,
                    key=f"mark_{assessment_id}_{row['id']}",
                )
            save_marks = st.form_submit_button("Save Marks")
        if save_marks:
            for _, row in students.iterrows():
                run_query(
                    """
                    INSERT INTO marks (student_id, assessment_id, obtained_marks)
                    VALUES (?, ?, ?)
                    ON CONFLICT(student_id, assessment_id) DO UPDATE SET obtained_marks=excluded.obtained_marks
                    """,
                    (int(row["id"]), assessment_id, float(st.session_state[f"mark_{assessment_id}_{row['id']}"])),
                )
            st.success("Marks saved.")

        st.subheader("Update Single Student Mark")
        single_marks = run_query(
            """
            SELECT m.id, st.student_code, st.name, m.obtained_marks
            FROM marks m
            JOIN students st ON st.id = m.student_id
            WHERE m.assessment_id = ?
            ORDER BY st.class_name, st.section, CAST(st.roll_no AS INTEGER), st.roll_no
            """,
            (assessment_id,),
            fetch=True,
        )
        if single_marks is None or single_marks.empty:
            st.info("No marks saved yet for this assessment.")
        else:
            mark_options = {
                f"{row['student_code']} - {row['name']}": int(row["id"])
                for _, row in single_marks.iterrows()
            }
            selected_mark_key = st.selectbox("Select Student Mark to Update", list(mark_options.keys()))
            selected_mark_id = mark_options[selected_mark_key]
            selected_mark_row = single_marks[single_marks["id"] == selected_mark_id].iloc[0]
            updated_mark_value = st.number_input(
                "Updated Mark",
                min_value=0.0,
                max_value=max_marks,
                value=float(selected_mark_row.get("obtained_marks")),
                step=1.0,
                key="single_mark_update_value",
            )
            if st.button("Update Selected Mark"):
                run_query("UPDATE marks SET obtained_marks = ? WHERE id = ?", (float(updated_mark_value), selected_mark_id))
                st.success("Mark updated successfully.")
                st.rerun()

        marks_view = run_query(
            f"""
            SELECT st.roll_no, st.name, a.title, a.assessment_type, sub.subject_name, a.max_marks, m.obtained_marks
            FROM marks m
            JOIN students st ON st.id = m.student_id
            JOIN assessments a ON a.id = m.assessment_id
            JOIN subjects sub ON sub.id = a.subject_id
            {"WHERE st.class_name = ?" if class_filter != "All" else ""}
            ORDER BY st.roll_no
            """,
            (class_filter,) if class_filter != "All" else (),
            fetch=True,
        )
        st.subheader("Marks Records")
        st.dataframe(with_index(marks_view), use_container_width=True)

        st.subheader("Delete Marks Data")
        confirm_marks_delete = st.checkbox(
            "I understand this will delete all marks for selected assessment.",
            key="confirm_marks_delete",
        )
        if st.button("Delete Marks of Selected Assessment", type="primary"):
            if not confirm_marks_delete:
                st.warning("Please confirm before deleting.")
            else:
                if class_filter == "All":
                    rows = run_query("SELECT * FROM marks WHERE assessment_id = ?", (assessment_id,), fetch=True)
                    archive_records("mark", rows)
                    run_query("DELETE FROM marks WHERE assessment_id = ?", (assessment_id,))
                else:
                    rows = run_query(
                        """
                        SELECT * FROM marks
                        WHERE assessment_id = ?
                          AND student_id IN (SELECT id FROM students WHERE class_name = ?)
                        """,
                        (assessment_id, class_filter),
                        fetch=True,
                    )
                    archive_records("mark", rows)
                    run_query(
                        """
                        DELETE FROM marks
                        WHERE assessment_id = ?
                          AND student_id IN (SELECT id FROM students WHERE class_name = ?)
                        """,
                        (assessment_id, class_filter),
                    )
                st.success("Marks deleted for selected assessment.")
                st.rerun()

elif menu == "Analytics":
    st.subheader("Student Performance Analysis")
    analytics = build_student_analytics(class_filter)
    if analytics.empty:
        st.warning("No analytics available yet.")
    else:
        st.dataframe(with_index(analytics), use_container_width=True)
        c1, c2, c3 = st.columns(3)
        c1.metric("Average Attendance %", f"{analytics['attendance_percent'].mean():.2f}")
        c2.metric("Average Overall %", f"{analytics['overall_percent'].mean():.2f}")
        c3.metric("Top Overall %", f"{analytics['overall_percent'].max():.2f}")
        st.bar_chart(
            analytics.set_index("name")[["attendance_percent", "overall_percent"]],
            use_container_width=True,
        )
        fig_3d = px.scatter_3d(
            analytics,
            x="attendance_percent",
            y="overall_percent",
            z="roll_no",
            color="class_name",
            hover_name="name",
            title="3D Student Performance View",
        )
        st.plotly_chart(fig_3d, use_container_width=True)
        st.markdown("### Subject Strength / Weakness")
        subject_analytics = build_subject_analytics(class_filter)
        if subject_analytics.empty:
            st.info("No subject analysis available yet.")
        else:
            st.dataframe(with_index(subject_analytics), use_container_width=True)
            st.bar_chart(subject_analytics.set_index("subject_name")["avg_percent"], use_container_width=True)

        st.markdown("### Category Wise Deep Analysis")
        category_df = build_category_analytics(class_filter)
        if category_df.empty:
            st.info("No category analysis available yet.")
        else:
            st.dataframe(with_index(category_df), use_container_width=True)
            cat_chart = px.bar(
                category_df,
                x="student_code",
                y="percent",
                color="assessment_type",
                barmode="group",
                title="Assessment Category Performance by Student",
            )
            st.plotly_chart(cat_chart, use_container_width=True)

elif menu == "Report Cards":
    st.subheader("Printable Report Cards")
    students = get_students(class_filter)
    if students.empty:
        st.warning("No students available for this class filter.")
    else:
        labels = [f"{r['roll_no']} - {r['name']} ({r['class_name']})" for _, r in students.iterrows()]
        selected_label = st.selectbox("Select Student", labels)
        selected_idx = labels.index(selected_label)
        selected_student = students.iloc[selected_idx]
        html = build_report_card_html(selected_student)
        st.components.v1.html(html, height=700, scrolling=True)
        st.download_button(
            "Download Report Card (HTML)",
            data=html.encode("utf-8"),
            file_name=f"report_card_{selected_student['roll_no']}.html",
            mime="text/html",
        )

elif menu == "Export Excel":
    st.subheader("Export All Records")
    file = export_excel(class_filter)
    st.download_button(
        label="Download Excel Report",
        data=file,
        file_name=f"class_report_{class_filter}_{date.today().isoformat()}.xlsx".replace(" ", "_"),
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )

elif menu == "Users" and user["role"] == "admin":
    st.subheader("User Management")
    with st.form("user_form"):
        new_username = st.text_input("Username")
        new_password = st.text_input("Password", type="password")
        new_role = st.selectbox("Role", ["teacher", "admin"])
        create_user = st.form_submit_button("Create User")
    if create_user:
        if not new_username or not new_password:
            st.error("Username and password are required.")
        else:
            try:
                run_query(
                    "INSERT INTO users (username, password_hash, role) VALUES (?, ?, ?)",
                    (new_username.strip(), hash_password(new_password), new_role),
                )
                st.success("User created.")
            except Exception as exc:
                st.error(f"Could not create user: {exc}")

    users = run_query("SELECT id, username, role FROM users ORDER BY username", fetch=True)
    st.dataframe(with_index(users), use_container_width=True)
    st.subheader("Update Existing User")
    if users is None or users.empty:
        st.info("No user available to update.")
    else:
        user_edit_options = {
            f"{row['username']} ({row['role']})": int(row["id"])
            for _, row in users.iterrows()
        }
        selected_user_key = st.selectbox("Select User to Update", list(user_edit_options.keys()))
        selected_user_id = user_edit_options[selected_user_key]
        selected_user_row = users[users["id"] == selected_user_id].iloc[0]
        with st.form("update_user_form"):
            u_username = st.text_input("Username", value=safe_text(selected_user_row.get("username")))
            role_values = ["teacher", "admin"]
            current_role = safe_text(selected_user_row.get("role"))
            role_idx = role_values.index(current_role) if current_role in role_values else 0
            u_role = st.selectbox("Role", role_values, index=role_idx)
            u_new_password = st.text_input("New Password (optional)", type="password")
            update_user_btn = st.form_submit_button("Update User")
        if update_user_btn:
            try:
                if u_new_password.strip():
                    run_query(
                        "UPDATE users SET username = ?, role = ?, password_hash = ? WHERE id = ?",
                        (u_username.strip(), u_role, hash_password(u_new_password.strip()), selected_user_id),
                    )
                else:
                    run_query(
                        "UPDATE users SET username = ?, role = ? WHERE id = ?",
                        (u_username.strip(), u_role, selected_user_id),
                    )
                st.success("User updated successfully.")
                st.rerun()
            except Exception as exc:
                st.error(f"Could not update user: {exc}")

    st.subheader("Delete User")
    if users is None or users.empty:
        st.info("No user available to delete.")
    else:
        deletable_users = users[users["id"] != user["id"]]
        if deletable_users.empty:
            st.info("No other user available to delete.")
        else:
            user_options = {
                f"{row['username']} ({row['role']})": int(row["id"])
                for _, row in deletable_users.iterrows()
            }
            selected_user = st.selectbox("Select User to Delete", list(user_options.keys()))
            confirm_user_delete = st.checkbox(
                "I understand this user account will be removed.",
                key="confirm_user_delete",
            )
            if st.button("Delete Selected User", type="primary"):
                if not confirm_user_delete:
                    st.warning("Please confirm before deleting.")
                else:
                    user_row = run_query("SELECT * FROM users WHERE id = ?", (user_options[selected_user],), fetch=True)
                    archive_records("user", user_row)
                    run_query("DELETE FROM users WHERE id = ?", (user_options[selected_user],))
                    st.success("User deleted successfully.")
                    st.rerun()

elif menu == "Recycle Bin" and user["role"] == "admin":
    st.subheader("Recycle Bin")
    trash = get_recycle_bin_items()
    if trash is None or trash.empty:
        st.info("Recycle Bin is empty.")
    else:
        preview = trash[["id", "entity_type", "deleted_at"]].copy()
        st.dataframe(with_index(preview), use_container_width=True)
        options = {
            f"#{int(r['id'])} | {r['entity_type']} | {r['deleted_at']}": int(r["id"])
            for _, r in trash.iterrows()
        }
        selected_item = st.selectbox("Select Item to Restore", list(options.keys()))
        if st.button("Restore Selected Item"):
            ok, message = restore_recycle_item(options[selected_item])
            if ok:
                st.success(message)
                st.rerun()
            else:
                st.error(message)
        if st.button("Empty Recycle Bin", type="primary"):
            run_query("DELETE FROM recycle_bin")
            st.success("Recycle Bin cleared.")
            st.rerun()

elif menu == "Smart Tasks":
    render_app_header()
    st.subheader("🚀 Smart Automation Hub")
    st.markdown(
        """
        <div class="task-card">
          <h4>Smart routines that keep your classroom running smoothly.</h4>
          <p>Backfill missing student codes, clean up empty classes, archive old attendance data, and view quick performance metrics in one place.</p>
        </div>
        """,
        unsafe_allow_html=True,
    )

    task_metrics = get_dashboard_metrics(class_filter)
    c1, c2, c3, c4, c5 = st.columns([1, 1, 1, 1, 1])
    c1.metric("Students", task_metrics["total_students"], delta=None)
    c2.metric("Active Classes", task_metrics["active_classes"], delta=None)
    c3.metric("Attendance Records", task_metrics["attendance_records"], delta=None)
    c4.metric("Assessments", task_metrics["assessments"], delta=None)
    c5.metric("Missing Codes", task_metrics["missing_codes"], delta=None)

    with st.expander("Routine Task Actions", expanded=True):
        if st.button("Run Full Automation Suite"):
            with st.spinner("Running routine maintenance..."):
                results = run_smart_maintenance(class_filter)
            st.success("Routine tasks completed successfully.")
            st.info(
                f"Updated {results['updated_codes']} student code(s), deactivated {results['deactivated_classes']} empty class(es), archived {results['archived_attendance']} old attendance record(s)."
            )

        if st.button("Backfill Missing Student Codes"):
            count = backfill_student_codes()
            st.success(f"Updated {count} student code(s).")

        if st.button("Deactivate Empty Classes"):
            count = auto_deactivate_empty_classes()
            st.success(f"Deactivated {count} empty class(es).")

        if st.button("Archive Attendance Older Than 1 Year"):
            count = archive_old_attendance(365)
            st.success(f"Archived {count} attendance record(s) older than 1 year.")

    st.markdown("### 📌 Recommendations")
    st.markdown(
        "- Run the full automation suite weekly to keep records clean and up to date.\n"
        "- Use the analytics section to validate progress and student performance.\n"
        "- Archive aging attendance data only after verifying reports."
    )

elif menu == "About":
    st.subheader("📚 About Class Management System")

    # Project Overview
    st.markdown("""
    ### 🎯 **Project Overview**
    The **Class Management System** is a comprehensive web application designed to streamline educational administration tasks.
    Built with modern web technologies, it provides an intuitive interface for managing student data, attendance, assessments, and generating insightful reports.
    """)

    # Key Features
    st.markdown("### ✨ **Key Features**")
    col1, col2 = st.columns(2)

    with col1:
        st.markdown("""
        **👥 Student Management**
        - Add, edit, and manage student records
        - Organize students by classes
        - Track student information efficiently

        **📊 Attendance Tracking**
        - Daily attendance recording
        - Visual attendance registers
        - Attendance percentage calculations

        **📈 Assessment & Grading**
        - Create and manage assessments
        - Record student marks
        - Generate performance reports
        """)

    with col2:
        st.markdown("""
        **📋 Report Generation**
        - Individual student report cards
        - Class-wise performance analytics
        - Excel export functionality

        **🔐 User Management**
        - Role-based access (Admin/Teacher)
        - Secure authentication system
        - User permission controls

        **📊 Data Visualization**
        - Interactive charts and graphs
        - Performance trend analysis
        - Attendance statistics
        """)

    # Technology Stack
    st.markdown("### 🛠️ **Technology Stack**")
    tech_col1, tech_col2, tech_col3 = st.columns(3)

    with tech_col1:
        st.markdown("""
        **Frontend & UI**
        - Streamlit
        - Custom CSS styling
        - Responsive design
        """)

    with tech_col2:
        st.markdown("""
        **Backend & Database**
        - Python 3.14
        - SQLite database
        - Secure data storage
        """)

    with tech_col3:
        st.markdown("""
        **Data & Analytics**
        - Pandas for data processing
        - Plotly for visualizations
        - Excel integration
        """)

    # How to Use
    st.markdown("### 🚀 **Getting Started**")
    st.info("""
    **Default Login Credentials:**
    - **Username:** `admin`
    - **Password:** `admin123`

    **Quick Start:**
    1. Create classes in 'Class Management'
    2. Add students in the 'Students' section
    3. Set up subjects and assessments
    4. Start recording attendance and marks
    5. Generate reports and analytics
    """)

    # Developer Information
    st.markdown("### 👨‍💻 **Developer**")
    st.markdown("""
    **Created by:** Shoaib Hassan
    **GitHub:** [github.com/shhhoaib](https://github.com/shhhoaib)
    **Project Repository:** [Class Management System](https://github.com/shhhoaib/class-management-system)

    This project demonstrates modern web application development using Python and Streamlit,
    showcasing best practices in data management, user interface design, and educational software development.
    """)

    # Version & Updates
    st.markdown("### 📅 **Version Information**")
    st.success("**Current Version:** v1.0.0 - Initial Release")
    st.markdown("""
    **Recent Updates:**
    - ✅ Complete student management system
    - ✅ Attendance tracking with visualizations
    - ✅ Assessment and grading functionality
    - ✅ Report generation and export features
    - ✅ User authentication and role management
    - ✅ Responsive web interface
    """)

    # Contact & Support
    st.markdown("### 📞 **Support & Feedback**")
    st.markdown("""
    For questions, bug reports, or feature requests:
    - 📧 **Email:** [your-email@example.com]
    - 🐛 **Issues:** [GitHub Issues](https://github.com/shhhoaib/class-management-system/issues)
    - 📖 **Documentation:** [README.md](https://github.com/shhhoaib/class-management-system/blob/main/README.md)

    ---
    *Built with ❤️ using Streamlit and Python*
    """)
