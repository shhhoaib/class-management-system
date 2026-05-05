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
        :root {
            color-scheme: dark;
        }
        html, body, [data-testid="stAppViewContainer"] {
            background: #050816;
            color: #f8fafc;
        }
        section[data-testid="stSidebar"] {
            background: linear-gradient(180deg, #080b1f 0%, #151a3d 100%);
            color: #e2e8f0;
            border-right: 1px solid rgba(148, 163, 184, 0.18);
        }
        .sidebar-card {
            border-radius: 22px;
            padding: 18px 20px;
            margin-bottom: 18px;
            background: rgba(15, 23, 42, 0.85);
            border: 1px solid rgba(255, 255, 255, 0.08);
            box-shadow: 0 16px 40px rgba(0, 0, 0, 0.28);
        }
        .sidebar-card h2 {
            margin: 0 0 8px 0;
            font-size: 1.55rem;
            color: #a5f3fc;
        }
        .sidebar-card p {
            margin: 0;
            color: #cbd5e1;
            line-height: 1.6;
        }
        .stButton>button, .stDownloadButton>button {
            border-radius: 16px;
            font-weight: 700;
            padding: 0.95rem 1.4rem;
            border: none;
            transition: transform 0.18s ease, box-shadow 0.18s ease, opacity 0.18s ease;
            box-shadow: 0 14px 28px rgba(14, 28, 79, 0.3);
        }
        .stButton>button:hover, .stDownloadButton>button:hover {
            opacity: 0.97;
            transform: translateY(-2px);
            box-shadow: 0 18px 34px rgba(14, 28, 79, 0.35);
        }
        .stButton>button {
            background: linear-gradient(135deg, #7c3aed 0%, #1d4ed8 100%);
            color: #f8fafc;
            text-shadow: 0 1px 2px rgba(15, 23, 42, 0.5);
        }
        .stDownloadButton>button {
            background: linear-gradient(135deg, #c2410c 0%, #ec4899 100%);
            color: #f8fafc;
            text-shadow: 0 1px 2px rgba(15, 23, 42, 0.5);
        }
        .hero-banner {
            border-radius: 28px;
            padding: 32px 38px;
            margin-bottom: 26px;
            background: linear-gradient(135deg, #0f172a 0%, #0f172a 40%, #1e3a8a 100%);
            color: #f8fafc;
            box-shadow: 0 28px 70px rgba(0, 0, 0, 0.35);
            border: 1px solid rgba(148, 163, 184, 0.16);
        }
        .top-nav-bar {
            display: flex;
            flex-wrap: wrap;
            gap: 0.85rem;
            margin-bottom: 20px;
            padding: 14px 0;
            border-bottom: 1px solid rgba(255, 255, 255, 0.08);
        }
        .top-nav-item {
            background: rgba(255, 255, 255, 0.06);
            color: #e2e8f0;
            padding: 0.8rem 1.2rem;
            border-radius: 999px;
            border: 1px solid rgba(148, 163, 184, 0.12);
            box-shadow: 0 10px 24px rgba(0, 0, 0, 0.18);
            font-weight: 700;
            transition: transform 0.18s ease, background 0.18s ease;
        }
        .top-nav-item:hover {
            transform: translateY(-1px);
            background: rgba(56, 189, 248, 0.16);
        }
        .hero-banner h1 {
            margin: 0 0 0.45rem 0;
            font-size: 2.6rem;
            letter-spacing: -0.05em;
            text-shadow: 0 2px 20px rgba(56, 189, 248, 0.18);
        }
        .hero-banner p {
            margin: 0;
            opacity: 0.88;
            font-size: 1.05rem;
        }
        .hero-meta {
            display: flex;
            flex-wrap: wrap;
            gap: 0.85rem;
            margin-top: 18px;
        }
        .hero-chip {
            background: rgba(59, 130, 246, 0.16);
            color: #c7d2fe;
            padding: 0.7rem 1rem;
            border-radius: 999px;
            border: 1px solid rgba(148, 163, 184, 0.18);
            box-shadow: 0 14px 24px rgba(56, 189, 248, 0.12);
            font-size: 0.95rem;
            font-weight: 700;
        }
        .task-card, .dashboard-card {
            border-radius: 24px;
            padding: 22px;
            margin-bottom: 18px;
            background: rgba(15, 23, 42, 0.92);
            box-shadow: 0 24px 60px rgba(0, 0, 0, 0.28);
            border: 1px solid rgba(148, 163, 184, 0.12);
            color: #e2e8f0;
        }
        .dashboard-card::before {
            content: '';
            position: absolute;
            top: 18px;
            right: 18px;
            width: 52px;
            height: 52px;
            border-radius: 50%;
            background: radial-gradient(circle at center, rgba(56, 189, 248, 0.92), rgba(59, 130, 246, 0.18) 55%, transparent 72%);
            filter: blur(4px);
            opacity: 0.95;
            z-index: 0;
        }
        .dashboard-card:hover {
            transform: translateY(-2px);
            transition: transform 0.18s ease;
        }
        .card-icon {
            position: absolute;
            top: 18px;
            left: 18px;
            width: 48px;
            height: 48px;
            border-radius: 16px;
            display: flex;
            align-items: center;
            justify-content: center;
            font-size: 1.4rem;
            background: rgba(255, 255, 255, 0.12);
            border: 1px solid rgba(255, 255, 255, 0.14);
            box-shadow: inset 0 1px 0 rgba(255, 255, 255, 0.12);
            color: #f8fafc;
        }
        .dashboard-card > * {
            position: relative;
            z-index: 1;
        }
        .dashboard-card::before {
            content: '';
            position: absolute;
            top: 18px;
            right: 18px;
            width: 52px;
            height: 52px;
            border-radius: 50%;
            background: radial-gradient(circle at center, rgba(56, 189, 248, 0.92), rgba(59, 130, 246, 0.18) 55%, transparent 72%);
            filter: blur(4px);
            opacity: 0.95;
            z-index: 0;
        }
        .dashboard-card > * {
            position: relative;
            z-index: 1;
        }
        .dashboard-card {
            min-height: 170px;
            position: relative;
            overflow: hidden;
        }
        .dashboard-card h3 {
            margin: 0 0 0.75rem 0;
            font-size: 1.45rem;
            letter-spacing: -0.02em;
        }
        .dashboard-card p {
            margin: 0;
            line-height: 1.65;
            opacity: 0.88;
        }
        .stRadio > div {
            gap: 0.5rem;
        }
        .stRadio label {
            border-radius: 18px;
            padding: 0.9rem 1rem;
            background: rgba(15, 23, 42, 0.86);
            border: 1px solid rgba(148, 163, 184, 0.14);
            box-shadow: inset 0 0 0 1px rgba(255, 255, 255, 0.02);
            color: #e2e8f0;
            transition: transform 0.15s ease, background 0.15s ease;
        }
        .stRadio label:hover {
            transform: translateX(3px);
        }
        .stRadio input:checked + label {
            background: linear-gradient(135deg, #2563eb 0%, #8b5cf6 100%);
            color: #f8fafc;
            border-color: rgba(255, 255, 255, 0.25);
            box-shadow: 0 12px 28px rgba(37, 99, 235, 0.28);
        }
        .css-ffhzg2 {
            background-color: transparent;
        }
        .css-1v3fvcr {
            background-color: rgba(15, 23, 42, 0.7);
            border: 1px solid rgba(148, 163, 184, 0.1);
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def render_app_header() -> None:
    st.markdown(
        """
        <div class="hero-banner">
          <div class="top-nav-bar">
            <div class="top-nav-item">Dashboard</div>
            <div class="top-nav-item">Students</div>
            <div class="top-nav-item">Teachers</div>
            <div class="top-nav-item">Reports</div>
            <div class="top-nav-item">Analytics</div>
          </div>
          <h1>Class Management System</h1>
          <p>Automate classroom workflows, manage attendance, grades, and reports from a modern, colorful dashboard.</p>
          <div class="hero-meta">
            <div class="hero-chip">✨ Dark mode UX</div>
            <div class="hero-chip">📈 Insights & analytics</div>
            <div class="hero-chip">⚡ Fast classroom control</div>
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )


def render_page_card(title: str, description: str, cta_label: str, destination: str, key: str, color: str) -> None:
    icon_map = {
        'Students': '👥',
        'Teachers': '👨‍🏫',
        'Timetable': '📅',
        'Homework': '📝',
        'Events': '🎉',
        'Announcements': '📢',
        'Grade Book': '📚',
        'Reports': '📊',
        'Smart Tasks': '⚙️',
    }
    icon = icon_map.get(title, '✨')
    st.markdown(
        f"""
        <div class="dashboard-card" style="background: {color};">
          <div class="card-icon">{icon}</div>
          <h3>{title}</h3>
          <p>{description}</p>
          <div style="margin-top: 15px;">
        """,
        unsafe_allow_html=True,
    )

    # Create button inside the card
    button_clicked = st.button(cta_label, key=key)

    st.markdown("</div></div>", unsafe_allow_html=True)

    if button_clicked:
        # Update session state for navigation
        st.session_state["navigate_to"] = destination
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

    with st.expander("Danger Zone: Reset All School Data", expanded=False):
        st.warning("This will permanently delete all school data except user accounts.")
        confirm_reset = st.checkbox("I understand this action cannot be undone.", key="home_reset_confirm")
        if st.button("Reset All School Data", key="home_reset_button"):
            if not confirm_reset:
                st.error("Please confirm the reset before continuing.")
            else:
                clear_all_school_data()
                st.success("All school data has been reset. User accounts are preserved.")
                st.rerun()

    # Module Cards
    st.markdown("### 🏗️ Module Access")
    card_data = [
        ("Students", "Add, edit, and manage all student records.", "Go to students", "Students", "card_students", "linear-gradient(135deg, #38bdf8 0%, #7c3aed 100%)"),
        ("Teachers", "Manage teacher profiles and assignments.", "Manage teachers", "Teachers", "card_teachers", "linear-gradient(135deg, #06b6d4 0%, #0891b2 100%)"),
        ("Timetable", "Create and manage class schedules.", "View timetable", "Timetable", "card_timetable", "linear-gradient(135deg, #8b5cf6 0%, #7c3aed 100%)"),
        ("Homework", "Assign and track homework assignments.", "Manage homework", "Homework", "card_homework", "linear-gradient(135deg, #f97316 0%, #ea580c 100%)"),
        ("Events", "Schedule school events and activities.", "Manage events", "Events", "card_events", "linear-gradient(135deg, #ec4899 0%, #db2777 100%)"),
        ("Announcements", "Create notices and communications.", "View announcements", "Announcements", "card_announcements", "linear-gradient(135deg, #22c55e 0%, #16a34a 100%)"),
        ("Grade Book", "Comprehensive grade management system.", "Open grade book", "Grade Book", "card_grades", "linear-gradient(135deg, #f59e0b 0%, #d97706 100%)"),
        ("Reports", "Generate detailed reports and analytics.", "View reports", "Reports", "card_reports", "linear-gradient(135deg, #ef4444 0%, #dc2626 100%)"),
        ("Smart Tasks", "Run automation routines for maintenance.", "Open smart tasks", "Smart Tasks", "card_smart_tasks", "linear-gradient(135deg, #fb7185 0%, #f43f5e 100%)"),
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


def clear_all_school_data() -> int:
    tables = [
        "attendance",
        "marks",
        "assessments",
        "homework",
        "timetable",
        "events",
        "announcements",
        "teachers",
        "students",
        "subjects",
        "classes",
        "recycle_bin",
    ]
    deleted_rows = 0
    for table in tables:
        count_df = run_query(f"SELECT COUNT(*) as count FROM {table}", fetch=True)
        deleted_rows += 0 if count_df is None or count_df.empty else int(count_df.iloc[0, 0])
        run_query(f"DELETE FROM {table}")
    return deleted_rows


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

st.sidebar.markdown(
    """
    <div class="sidebar-card">
        <h2>School Command Center</h2>
        <p>Use the menu below to access attendance, grades, timetable, and classroom automation.</p>
    </div>
    """,
    unsafe_allow_html=True,
)

class_filter = st.sidebar.selectbox("Filter by Class", get_classes())

menu_items = [
    "Dashboard",
    "Students",
    "Class Management",
    "Subjects",
    "Teachers",
    "Timetable",
    "Attendance",
    "Attendance Register",
    "Assessments",
    "Marks",
    "Grade Book",
    "Homework",
    "Events",
    "Announcements",
    "Reports",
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

# Handle navigation from dashboard buttons
if "navigate_to" in st.session_state and st.session_state["navigate_to"]:
    st.session_state["sidebar_menu"] = st.session_state["navigate_to"]
    st.session_state["navigate_to"] = None

menu = st.sidebar.radio(
    "Menu",
    menu_items,
    index=menu_items.index(st.session_state["sidebar_menu"]),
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

        with st.expander("Danger Zone: Reset All School Data", expanded=False):
            st.warning("This will permanently delete all students, classes, teachers, schedules, homework, events, announcements, assessments, marks, attendance records, and recycle bin data. User accounts will not be deleted.")
            confirm_reset = st.checkbox("I understand this action cannot be undone.")
            if st.button("Reset All School Data", key="reset_all_data"):
                if not confirm_reset:
                    st.error("Please confirm the reset before continuing.")
                else:
                    clear_all_school_data()
                    st.success("All school data has been reset. User accounts are preserved.")
                    st.rerun()

    st.markdown("### 📌 Recommendations")
    st.markdown(
        "- Run the full automation suite weekly to keep records clean and up to date.\n"
        "- Use the analytics section to validate progress and student performance.\n"
        "- Archive aging attendance data only after verifying reports."
    )

elif menu == "Teachers":
    st.subheader("👨‍🏫 Teacher Management")

    # Add Teacher Form
    with st.form("teacher_form"):
        col1, col2 = st.columns(2)
        with col1:
            teacher_name = st.text_input("Teacher Name")
            email = st.text_input("Email")
            phone = st.text_input("Phone")
        with col2:
            subject_specialization = st.text_input("Subject Specialization")
            qualification = st.text_input("Qualification")
            experience_years = st.number_input("Experience (Years)", min_value=0, max_value=50)

        hire_date = st.date_input("Hire Date")
        salary = st.number_input("Monthly Salary", min_value=0.0, step=1000.0)
        address = st.text_area("Address")

        add_teacher = st.form_submit_button("Add Teacher")

    if add_teacher:
        if not teacher_name or not email:
            st.error("Teacher name and email are required.")
        else:
            try:
                run_query(
                    """
                    INSERT INTO teachers (
                        name, email, phone, subject_specialization, qualification,
                        experience_years, hire_date, salary, address
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        teacher_name.strip(),
                        email.strip(),
                        phone.strip(),
                        subject_specialization.strip(),
                        qualification.strip(),
                        experience_years,
                        hire_date.isoformat(),
                        salary,
                        address.strip(),
                    ),
                )
                st.success("Teacher added successfully.")
            except Exception as exc:
                st.error(f"Could not add teacher: {exc}")

    # Display Teachers
    teachers = run_query("SELECT * FROM teachers ORDER BY name", fetch=True)
    if teachers is not None and not teachers.empty:
        st.dataframe(with_index(teachers), use_container_width=True)

        # Update Teacher
        st.subheader("Update Teacher Information")
        teacher_options = {f"{row['name']} ({row['email']})": int(row['id']) for _, row in teachers.iterrows()}
        selected_teacher = st.selectbox("Select Teacher to Update", list(teacher_options.keys()))

        if selected_teacher:
            teacher_id = teacher_options[selected_teacher]
            teacher_data = teachers[teachers['id'] == teacher_id].iloc[0]

            with st.form("update_teacher_form"):
                col1, col2 = st.columns(2)
                with col1:
                    u_name = st.text_input("Name", value=safe_text(teacher_data.get('name')))
                    u_email = st.text_input("Email", value=safe_text(teacher_data.get('email')))
                    u_phone = st.text_input("Phone", value=safe_text(teacher_data.get('phone')))
                with col2:
                    u_subject = st.text_input("Subject Specialization", value=safe_text(teacher_data.get('subject_specialization')))
                    u_qualification = st.text_input("Qualification", value=safe_text(teacher_data.get('qualification')))
                    u_experience = st.number_input("Experience (Years)", value=int(teacher_data.get('experience_years', 0)), min_value=0)

                u_salary = st.number_input("Salary", value=float(teacher_data.get('salary', 0)), step=1000.0)
                u_address = st.text_area("Address", value=safe_text(teacher_data.get('address')))

                update_teacher = st.form_submit_button("Update Teacher")

            if update_teacher:
                try:
                    run_query(
                        """
                        UPDATE teachers SET
                            name=?, email=?, phone=?, subject_specialization=?,
                            qualification=?, experience_years=?, salary=?, address=?
                        WHERE id=?
                        """,
                        (
                            u_name.strip(), u_email.strip(), u_phone.strip(),
                            u_subject.strip(), u_qualification.strip(), u_experience,
                            u_salary, u_address.strip(), teacher_id
                        ),
                    )
                    st.success("Teacher updated successfully.")
                except Exception as exc:
                    st.error(f"Could not update teacher: {exc}")

elif menu == "Timetable":
    st.subheader("📅 Class Timetable")

    # Days and periods configuration
    days = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"]
    periods = [f"Period {i}" for i in range(1, 9)]  # 8 periods per day

    # Add Timetable Entry
    with st.form("timetable_form"):
        col1, col2, col3 = st.columns(3)
        with col1:
            selected_class = st.selectbox("Class", get_active_classes_only())
            selected_day = st.selectbox("Day", days)
        with col2:
            selected_period = st.selectbox("Period", periods)
            subject_options = run_query("SELECT subject_name FROM subjects ORDER BY subject_name", fetch=True)
            subject_list = subject_options['subject_name'].tolist() if subject_options is not None and 'subject_name' in subject_options.columns else ["No subjects available"]
            selected_subject = st.selectbox("Subject", subject_list)
        with col3:
            teacher_options = run_query("SELECT name FROM teachers ORDER BY name", fetch=True)
            teacher_list = teacher_options['name'].tolist() if teacher_options is not None and 'name' in teacher_options.columns else ["No teachers available"]
            selected_teacher = st.selectbox("Teacher", teacher_list)
            room = st.text_input("Room/Classroom")

        if selected_subject == "No subjects available":
            st.warning("No subjects are registered yet. Please add subjects in the Subjects menu first.")
        if selected_teacher == "No teachers available":
            st.warning("No teachers are registered yet. Please add teachers in the Teachers menu first.")

        start_time = st.time_input("Start Time")
        end_time = st.time_input("End Time")

        add_timetable = st.form_submit_button("Add Timetable Entry")

    if add_timetable:
        if selected_subject == "No subjects available" or selected_teacher == "No teachers available":
            st.error("Cannot add timetable entry until a subject and a teacher are registered.")
        else:
            try:
                run_query(
                    """
                    INSERT INTO timetable (
                        class_name, day_of_week, period, subject_name, teacher_name,
                        room, start_time, end_time
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        selected_class, selected_day, selected_period, selected_subject,
                        selected_teacher, room, start_time.strftime("%H:%M"), end_time.strftime("%H:%M")
                    ),
                )
                st.success("Timetable entry added successfully.")
            except Exception as exc:
                st.error(f"Could not add timetable entry: {exc}")

    # Display Timetable
    st.subheader("Current Timetable")

    # Filter by class
    timetable_class_filter = st.selectbox("Filter by Class", ["All"] + get_active_classes_only(), key="timetable_filter")

    if timetable_class_filter == "All":
        timetable = run_query("SELECT * FROM timetable ORDER BY day_of_week, period", fetch=True)
    else:
        timetable = run_query(
            "SELECT * FROM timetable WHERE class_name = ? ORDER BY day_of_week, period",
            (timetable_class_filter,), fetch=True
        )

    if timetable is not None and not timetable.empty:
        st.dataframe(with_index(timetable), use_container_width=True)
    else:
        st.info("No timetable entries found.")

elif menu == "Homework":
    st.subheader("📝 Homework Management")

    # Add Homework Assignment
    with st.form("homework_form"):
        col1, col2 = st.columns(2)
        with col1:
            hw_class = st.selectbox("Class", get_active_classes_only())
            subject_options = run_query("SELECT subject_name FROM subjects ORDER BY subject_name", fetch=True)
            subject_list = subject_options['subject_name'].tolist() if subject_options is not None and 'subject_name' in subject_options.columns else ["No subjects available"]
            hw_subject = st.selectbox("Subject", subject_list)
        with col2:
            assigned_date = st.date_input("Assigned Date")
            due_date = st.date_input("Due Date")

        title = st.text_input("Homework Title")
        description = st.text_area("Description")
        max_marks = st.number_input("Maximum Marks", min_value=0, max_value=100)

        teacher_options = run_query("SELECT name FROM teachers ORDER BY name", fetch=True)
        teacher_list = teacher_options['name'].tolist() if teacher_options is not None and 'name' in teacher_options.columns else ["No teachers available"]
        assigned_by = st.selectbox("Assigned By", teacher_list)

        if hw_subject == "No subjects available":
            st.warning("No subjects are registered yet. Please add subjects in the Subjects menu first.")
        if assigned_by == "No teachers available":
            st.warning("No teachers are registered yet. Please add teachers in the Teachers menu first.")

        add_homework = st.form_submit_button("Assign Homework")

    if add_homework:
        if hw_subject == "No subjects available" or assigned_by == "No teachers available":
            st.error("Cannot assign homework until subjects and teachers are registered.")
        else:
            try:
                run_query(
                    """
                    INSERT INTO homework (
                        class_name, subject_name, title, description, assigned_date,
                        due_date, max_marks, assigned_by
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    (
                        hw_class, hw_subject, title.strip(), description.strip(),
                        assigned_date.isoformat(), due_date.isoformat(), max_marks, assigned_by
                    ),
                )
                st.success("Homework assigned successfully.")
            except Exception as exc:
                st.error(f"Could not assign homework: {exc}")

    # Display Homework
    homework_class_filter = st.selectbox("Filter by Class", ["All"] + get_active_classes_only(), key="homework_filter")

    if homework_class_filter == "All":
        homework = run_query("SELECT * FROM homework ORDER BY due_date", fetch=True)
    else:
        homework = run_query(
            "SELECT * FROM homework WHERE class_name = ? ORDER BY due_date",
            (homework_class_filter,), fetch=True
        )

    if homework is not None and not homework.empty:
        st.dataframe(with_index(homework), use_container_width=True)

        # Mark Homework as Completed
        st.subheader("Mark Homework as Completed")
        pending_homework = homework[homework['due_date'] >= date.today().isoformat()]
        if not pending_homework.empty:
            hw_options = {f"{row['title']} - {row['class_name']} ({row['due_date']})": int(row['id'])
                         for _, row in pending_homework.iterrows()}
            selected_hw = st.selectbox("Select Homework to Complete", list(hw_options.keys()))

            if st.button("Mark as Completed"):
                hw_id = hw_options[selected_hw]
                run_query("UPDATE homework SET status = 'completed' WHERE id = ?", (hw_id,))
                st.success("Homework marked as completed.")
        else:
            st.info("No pending homework assignments.")
    else:
        st.info("No homework assignments found.")

elif menu == "Events":
    st.subheader("🎉 School Events Management")

    # Add Event
    with st.form("event_form"):
        col1, col2 = st.columns(2)
        with col1:
            event_title = st.text_input("Event Title")
            event_type = st.selectbox("Event Type", ["Academic", "Sports", "Cultural", "Holiday", "Meeting", "Other"])
            start_date = st.date_input("Start Date")
        with col2:
            organizer = st.text_input("Organizer")
            venue = st.text_input("Venue")
            end_date = st.date_input("End Date")

        description = st.text_area("Description")
        target_audience = st.multiselect("Target Audience", ["All Students", "Teachers", "Parents", "Staff", "Specific Classes"])

        add_event = st.form_submit_button("Add Event")

    if add_event:
        try:
            run_query(
                """
                INSERT INTO events (
                    title, event_type, start_date, end_date, description,
                    organizer, venue, target_audience
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    event_title.strip(), event_type, start_date.isoformat(),
                    end_date.isoformat(), description.strip(), organizer.strip(),
                    venue.strip(), ",".join(target_audience)
                ),
            )
            st.success("Event added successfully.")
        except Exception as exc:
            st.error(f"Could not add event: {exc}")

    # Display Events
    events_filter = st.selectbox("Filter Events", ["All", "Upcoming", "Past", "This Month"], key="events_filter")

    today = date.today().isoformat()
    current_month = date.today().strftime("%Y-%m")

    if events_filter == "All":
        events = run_query("SELECT * FROM events ORDER BY start_date DESC", fetch=True)
    elif events_filter == "Upcoming":
        events = run_query("SELECT * FROM events WHERE start_date >= ? ORDER BY start_date", (today,), fetch=True)
    elif events_filter == "Past":
        events = run_query("SELECT * FROM events WHERE end_date < ? ORDER BY start_date DESC", (today,), fetch=True)
    else:  # This Month
        events = run_query("SELECT * FROM events WHERE strftime('%Y-%m', start_date) = ? ORDER BY start_date", (current_month,), fetch=True)

    if events is not None and not events.empty:
        st.dataframe(with_index(events), use_container_width=True)
    else:
        st.info("No events found for the selected filter.")

elif menu == "Announcements":
    st.subheader("📢 Announcements & Notices")

    # Add Announcement
    with st.form("announcement_form"):
        col1, col2 = st.columns(2)
        with col1:
            title = st.text_input("Announcement Title")
            priority = st.selectbox("Priority", ["Low", "Medium", "High", "Urgent"])
            announcement_type = st.selectbox("Type", ["General", "Academic", "Administrative", "Event", "Holiday"])
        with col2:
            target_audience = st.multiselect("Target Audience", ["All", "Students", "Teachers", "Parents", "Staff"])
            expiry_date = st.date_input("Expiry Date")

        content = st.text_area("Announcement Content")
        posted_by = st.text_input("Posted By")

        add_announcement = st.form_submit_button("Post Announcement")

    if add_announcement:
        try:
            run_query(
                """
                INSERT INTO announcements (
                    title, content, priority, announcement_type, target_audience,
                    posted_by, expiry_date, posted_date
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                """,
                (
                    title.strip(), content.strip(), priority, announcement_type,
                    ",".join(target_audience), posted_by.strip(),
                    expiry_date.isoformat(), date.today().isoformat()
                ),
            )
            st.success("Announcement posted successfully.")
        except Exception as exc:
            st.error(f"Could not post announcement: {exc}")

    # Display Announcements
    announcements = run_query(
        "SELECT * FROM announcements WHERE expiry_date >= ? ORDER BY posted_date DESC, priority DESC",
        (date.today().isoformat(),), fetch=True
    )

    if announcements is not None and not announcements.empty:
        for _, announcement in announcements.iterrows():
            priority_color = {
                "Low": "#22c55e",
                "Medium": "#f59e0b",
                "High": "#f97316",
                "Urgent": "#ef4444"
            }.get(announcement['priority'], "#6b7280")

            st.markdown(
                f"""
                <div style="border-left: 4px solid {priority_color}; padding: 15px; margin: 10px 0; background: rgba(255,255,255,0.9); border-radius: 8px;">
                    <h4 style="margin: 0; color: {priority_color};">{announcement['title']} <small>({announcement['priority']})</small></h4>
                    <p style="margin: 5px 0; color: #666;"><strong>Type:</strong> {announcement['announcement_type']} | <strong>Posted:</strong> {announcement['posted_date']} | <strong>By:</strong> {announcement['posted_by']}</p>
                    <p style="margin: 10px 0;">{announcement['content']}</p>
                    <p style="margin: 5px 0; font-size: 0.9em; color: #666;"><strong>Target:</strong> {announcement['target_audience']} | <strong>Expires:</strong> {announcement['expiry_date']}</p>
                </div>
                """,
                unsafe_allow_html=True
            )
    else:
        st.info("No active announcements.")

elif menu == "Grade Book":
    st.subheader("📊 Grade Book")

    # Grade Book Filters
    col1, col2, col3 = st.columns(3)
    with col1:
        gb_class = st.selectbox("Select Class", ["All"] + get_active_classes_only(), key="gb_class")
    with col2:
        gb_subject = st.selectbox("Select Subject", ["All"] + run_query("SELECT subject_name FROM subjects ORDER BY subject_name", fetch=True)['subject_name'].tolist(), key="gb_subject")
    with col3:
        gb_assessment_type = st.selectbox("Assessment Type", ["All", "Quiz", "Test", "Exam", "Assignment", "Project"], key="gb_type")

    # Build query based on filters
    query = """
        SELECT
            s.roll_no, s.name, s.class_name, sub.subject_name,
            a.title, a.assessment_type, a.max_marks, m.obtained_marks,
            ROUND((m.obtained_marks * 100.0 / a.max_marks), 2) as percentage,
            CASE
                WHEN (m.obtained_marks * 100.0 / a.max_marks) >= 90 THEN 'A+'
                WHEN (m.obtained_marks * 100.0 / a.max_marks) >= 80 THEN 'A'
                WHEN (m.obtained_marks * 100.0 / a.max_marks) >= 70 THEN 'B+'
                WHEN (m.obtained_marks * 100.0 / a.max_marks) >= 60 THEN 'B'
                WHEN (m.obtained_marks * 100.0 / a.max_marks) >= 50 THEN 'C'
                ELSE 'F'
            END as grade
        FROM marks m
        JOIN students s ON s.id = m.student_id
        JOIN assessments a ON a.id = m.assessment_id
        JOIN subjects sub ON sub.id = a.subject_id
    """

    params = []
    conditions = []

    if gb_class != "All":
        conditions.append("s.class_name = ?")
        params.append(gb_class)

    if gb_subject != "All":
        conditions.append("sub.subject_name = ?")
        params.append(gb_subject)

    if gb_assessment_type != "All":
        conditions.append("a.assessment_type = ?")
        params.append(gb_assessment_type)

    if conditions:
        query += " WHERE " + " AND ".join(conditions)

    query += " ORDER BY s.class_name, s.roll_no, sub.subject_name, a.date"

    grade_book = run_query(query, tuple(params), fetch=True)

    if grade_book is not None and not grade_book.empty:
        st.dataframe(with_index(grade_book), use_container_width=True)

        # Grade Summary
        st.subheader("Grade Summary")
        summary = grade_book.groupby('grade').size().reset_index(name='count')
        summary['percentage'] = (summary['count'] / summary['count'].sum() * 100).round(2)

        col1, col2 = st.columns(2)
        with col1:
            st.bar_chart(summary.set_index('grade')['count'])

        with col2:
            st.dataframe(summary, use_container_width=True)
    else:
        st.info("No grade book data found for the selected filters.")

elif menu == "Reports":
    st.subheader("📋 Advanced Reports")

    report_type = st.selectbox("Report Type", [
        "Student Performance Report",
        "Class Performance Report",
        "Subject Analysis Report",
        "Attendance Report",
        "Teacher Workload Report",
        "Homework Completion Report"
    ])

    if report_type == "Student Performance Report":
        student_id = st.selectbox("Select Student",
            {f"{row['roll_no']} - {row['name']} ({row['class_name']})": int(row['id'])
             for _, row in run_query("SELECT id, roll_no, name, class_name FROM students ORDER BY class_name, roll_no", fetch=True).iterrows()})

        if st.button("Generate Student Report"):
            # Generate comprehensive student report
            student_data = run_query("SELECT * FROM students WHERE id = ?", (student_id,), fetch=True)
            attendance = run_query("""
                SELECT COUNT(*) as total_days,
                       SUM(CASE WHEN status = 'P' THEN 1 ELSE 0 END) as present_days
                FROM attendance WHERE student_id = ?
            """, (student_id,), fetch=True)

            marks = run_query("""
                SELECT sub.subject_name, a.title, a.assessment_type, a.max_marks, m.obtained_marks
                FROM marks m
                JOIN assessments a ON a.id = m.assessment_id
                JOIN subjects sub ON sub.id = a.subject_id
                WHERE m.student_id = ?
                ORDER BY sub.subject_name
            """, (student_id,), fetch=True)

            if student_data is not None and not student_data.empty:
                student = student_data.iloc[0]

                st.subheader(f"Performance Report: {student['name']}")

                # Basic Info
                col1, col2, col3 = st.columns(3)
                col1.metric("Roll Number", student['roll_no'])
                col2.metric("Class", student['class_name'])
                col3.metric("Section", student.get('section', 'N/A'))

                # Attendance
                if attendance is not None and not attendance.empty:
                    att = attendance.iloc[0]
                    total_days = att['total_days'] or 0
                    present_days = att['present_days'] or 0
                    attendance_pct = (present_days / total_days * 100) if total_days > 0 else 0

                    st.subheader("Attendance Summary")
                    col1, col2, col3 = st.columns(3)
                    col1.metric("Total Days", total_days)
                    col2.metric("Present Days", present_days)
                    col3.metric("Attendance %", f"{attendance_pct:.1f}%")

                # Academic Performance
                if marks is not None and not marks.empty:
                    st.subheader("Academic Performance")

                    # Subject-wise analysis
                    subject_performance = marks.groupby('subject_name').agg({
                        'obtained_marks': 'sum',
                        'max_marks': 'sum'
                    }).reset_index()
                    subject_performance['percentage'] = (subject_performance['obtained_marks'] / subject_performance['max_marks'] * 100).round(2)

                    st.dataframe(subject_performance, use_container_width=True)

                    # Overall performance
                    total_obtained = marks['obtained_marks'].sum()
                    total_max = marks['max_marks'].sum()
                    overall_pct = (total_obtained / total_max * 100) if total_max > 0 else 0

                    st.subheader("Overall Performance")
                    col1, col2, col3 = st.columns(3)
                    col1.metric("Total Marks Obtained", f"{total_obtained:.1f}")
                    col2.metric("Total Marks Possible", f"{total_max:.1f}")
                    col3.metric("Overall Percentage", f"{overall_pct:.1f}%")

    elif report_type == "Class Performance Report":
        class_name = st.selectbox("Select Class", get_active_classes_only())

        if st.button("Generate Class Report"):
            # Class-wide performance analysis
            class_students = run_query("SELECT id, roll_no, name FROM students WHERE class_name = ? ORDER BY roll_no", (class_name,), fetch=True)

            if class_students is not None and not class_students.empty:
                st.subheader(f"Class Performance Report: {class_name}")

                # Individual student performance
                student_performance = []
                for _, student in class_students.iterrows():
                    marks = run_query("""
                        SELECT SUM(m.obtained_marks) as obtained, SUM(a.max_marks) as max_marks
                        FROM marks m
                        JOIN assessments a ON a.id = m.assessment_id
                        WHERE m.student_id = ?
                    """, (int(student['id']),), fetch=True)

                    attendance = run_query("""
                        SELECT COUNT(*) as total, SUM(CASE WHEN status = 'P' THEN 1 ELSE 0 END) as present
                        FROM attendance WHERE student_id = ?
                    """, (int(student['id']),), fetch=True)

                    obtained = marks.iloc[0]['obtained'] if marks is not None and not marks.empty else 0
                    max_marks = marks.iloc[0]['max_marks'] if marks is not None and not marks.empty else 0
                    attendance_pct = 0
                    if attendance is not None and not attendance.empty:
                        total = attendance.iloc[0]['total'] or 0
                        present = attendance.iloc[0]['present'] or 0
                        attendance_pct = (present / total * 100) if total > 0 else 0

                    percentage = (obtained / max_marks * 100) if max_marks > 0 else 0

                    student_performance.append({
                        'Roll No': student['roll_no'],
                        'Name': student['name'],
                        'Marks Obtained': obtained,
                        'Max Marks': max_marks,
                        'Percentage': round(percentage, 2),
                        'Attendance %': round(attendance_pct, 2)
                    })

                df_performance = pd.DataFrame(student_performance)
                st.dataframe(df_performance, use_container_width=True)

                # Class statistics
                st.subheader("Class Statistics")
                col1, col2, col3, col4 = st.columns(4)
                col1.metric("Total Students", len(df_performance))
                col2.metric("Avg Percentage", f"{df_performance['Percentage'].mean():.1f}%")
                col3.metric("Avg Attendance", f"{df_performance['Attendance %'].mean():.1f}%")
                col4.metric("Pass Rate", f"{(df_performance['Percentage'] >= 50).sum() / len(df_performance) * 100:.1f}%")

    elif report_type == "Subject Analysis Report":
        subject_name = st.selectbox("Select Subject",
            run_query("SELECT subject_name FROM subjects ORDER BY subject_name", fetch=True)['subject_name'].tolist())

        if st.button("Generate Subject Report"):
            subject_analysis = run_query("""
                SELECT
                    s.class_name,
                    COUNT(DISTINCT m.student_id) as students_attempted,
                    AVG(m.obtained_marks) as avg_marks,
                    AVG(a.max_marks) as avg_max_marks,
                    AVG(m.obtained_marks/a.max_marks * 100) as avg_percentage,
                    COUNT(*) as total_assessments
                FROM marks m
                JOIN assessments a ON a.id = m.assessment_id
                JOIN subjects sub ON sub.id = a.subject_id
                JOIN students s ON s.id = m.student_id
                WHERE sub.subject_name = ?
                GROUP BY s.class_name
                ORDER BY s.class_name
            """, (subject_name,), fetch=True)

            if subject_analysis is not None and not subject_analysis.empty:
                st.subheader(f"Subject Analysis: {subject_name}")
                st.dataframe(subject_analysis, use_container_width=True)

                # Visualization
                fig = px.bar(subject_analysis, x='class_name', y='avg_percentage',
                           title=f'Average Performance in {subject_name} by Class')
                st.plotly_chart(fig, use_container_width=True)

    elif report_type == "Attendance Report":
        attendance_class = st.selectbox("Select Class", ["All"] + get_active_classes_only())
        start_date = st.date_input("Start Date")
        end_date = st.date_input("End Date")

        if st.button("Generate Attendance Report"):
            if attendance_class == "All":
                attendance_data = run_query("""
                    SELECT
                        s.roll_no, s.name, s.class_name,
                        COUNT(*) as total_days,
                        SUM(CASE WHEN a.status = 'P' THEN 1 ELSE 0 END) as present_days,
                        ROUND(SUM(CASE WHEN a.status = 'P' THEN 1 ELSE 0 END) * 100.0 / COUNT(*), 2) as attendance_percentage
                    FROM attendance a
                    JOIN students s ON s.id = a.student_id
                    WHERE a.date BETWEEN ? AND ?
                    GROUP BY s.id, s.roll_no, s.name, s.class_name
                    ORDER BY s.class_name, s.roll_no
                """, (start_date.isoformat(), end_date.isoformat()), fetch=True)
            else:
                attendance_data = run_query("""
                    SELECT
                        s.roll_no, s.name, s.class_name,
                        COUNT(*) as total_days,
                        SUM(CASE WHEN a.status = 'P' THEN 1 ELSE 0 END) as present_days,
                        ROUND(SUM(CASE WHEN a.status = 'P' THEN 1 ELSE 0 END) * 100.0 / COUNT(*), 2) as attendance_percentage
                    FROM attendance a
                    JOIN students s ON s.id = a.student_id
                    WHERE s.class_name = ? AND a.date BETWEEN ? AND ?
                    GROUP BY s.id, s.roll_no, s.name, s.class_name
                    ORDER BY s.roll_no
                """, (attendance_class, start_date.isoformat(), end_date.isoformat()), fetch=True)

            if attendance_data is not None and not attendance_data.empty:
                st.subheader(f"Attendance Report ({start_date} to {end_date})")
                st.dataframe(attendance_data, use_container_width=True)

                # Summary statistics
                avg_attendance = attendance_data['attendance_percentage'].mean()
                below_75 = (attendance_data['attendance_percentage'] < 75).sum()

                col1, col2, col3 = st.columns(3)
                col1.metric("Average Attendance", f"{avg_attendance:.1f}%")
                col2.metric("Students Below 75%", below_75)
                col3.metric("Total Students", len(attendance_data))

    elif report_type == "Teacher Workload Report":
        if st.button("Generate Teacher Workload Report"):
            teacher_workload = run_query("""
                SELECT
                    t.name as teacher_name,
                    t.subject_specialization,
                    COUNT(DISTINCT sub.id) as subjects_teaching,
                    COUNT(DISTINCT tt.id) as timetable_entries,
                    COUNT(DISTINCT h.id) as homework_assigned
                FROM teachers t
                LEFT JOIN subjects sub ON sub.teacher_name = t.name
                LEFT JOIN timetable tt ON tt.teacher_name = t.name
                LEFT JOIN homework h ON h.assigned_by = t.name
                GROUP BY t.id, t.name, t.subject_specialization
                ORDER BY timetable_entries DESC
            """, fetch=True)

            if teacher_workload is not None and not teacher_workload.empty:
                st.subheader("Teacher Workload Analysis")
                st.dataframe(teacher_workload, use_container_width=True)

                # Visualization
                fig = px.bar(teacher_workload, x='teacher_name', y='timetable_entries',
                           title='Teacher Workload by Timetable Entries')
                st.plotly_chart(fig, use_container_width=True)

    elif report_type == "Homework Completion Report":
        hw_class = st.selectbox("Select Class", get_active_classes_only())

        if st.button("Generate Homework Report"):
            homework_status = run_query("""
                SELECT
                    h.title,
                    h.subject_name,
                    h.assigned_date,
                    h.due_date,
                    h.assigned_by,
                    CASE WHEN h.status = 'completed' THEN 'Completed' ELSE 'Pending' END as status,
                    COUNT(*) as total_assignments
                FROM homework h
                WHERE h.class_name = ?
                GROUP BY h.id, h.title, h.subject_name, h.assigned_date, h.due_date, h.assigned_by, h.status
                ORDER BY h.due_date DESC
            """, (hw_class,), fetch=True)

            if homework_status is not None and not homework_status.empty:
                st.subheader(f"Homework Status Report: {hw_class}")
                st.dataframe(homework_status, use_container_width=True)

                # Completion statistics
                completed = homework_status[homework_status['status'] == 'Completed'].shape[0]
                total = homework_status.shape[0]
                completion_rate = (completed / total * 100) if total > 0 else 0

                col1, col2, col3 = st.columns(3)
                col1.metric("Total Assignments", total)
                col2.metric("Completed", completed)
                col3.metric("Completion Rate", f"{completion_rate:.1f}%")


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
