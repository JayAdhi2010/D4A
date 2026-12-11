"""Student Grade Manager - Streamlit dashboard.

Run with:
    pip install -r requirements.txt
    streamlit run app.py

Student records live in st.session_state for the current browser session.
"""
from __future__ import annotations

import csv
import io
import math
from datetime import datetime
from typing import Dict, List, Optional, Tuple

import streamlit as st
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


st.set_page_config(
    page_title="Student Grade Manager",
    page_icon="🎓",
    layout="wide",
    initial_sidebar_state="expanded",
)

Student = Dict[str, object]
Students = Dict[str, Student]
OPERATIONS = {
    "Add Student": "nav_add",
    "Edit Student Marks": "nav_edit",
    "Delete Student": "nav_delete",
    "Show Students": "nav_show",
    "Quit Application": "nav_quit",
}


# ------------------------- Session state -------------------------
def initialize_session_state() -> None:
    """Initialize state once; never recreate records during normal reruns."""
    if "students" not in st.session_state or not isinstance(st.session_state.students, dict):
        st.session_state.students = {}
    defaults = {
        "exit_confirmed": False,
        "delete_widget_version": 0,
        "flash_message": None,
        "flash_type": "success",
    }
    for key, value in defaults.items():
        if key not in st.session_state:
            st.session_state[key] = value
    for operation, key in OPERATIONS.items():
        if key not in st.session_state:
            st.session_state[key] = operation == "Show Students"


def activate_operation(operation: str) -> None:
    """Make sidebar checkboxes mutually exclusive."""
    if st.session_state.get(OPERATIONS[operation], False):
        for other_operation, key in OPERATIONS.items():
            if other_operation != operation:
                st.session_state[key] = False


def confirm_exit() -> None:
    st.session_state.exit_confirmed = True


def return_to_application() -> None:
    st.session_state.exit_confirmed = False
    st.session_state.nav_quit = False
    st.session_state.nav_show = True
    for operation, key in OPERATIONS.items():
        if operation not in ("Quit Application", "Show Students"):
            st.session_state[key] = False


# ------------------------- Grade and CRUD logic -------------------------
def normalize_student_id(student_id: str) -> str:
    """Trim and case-fold IDs for duplicate detection."""
    return student_id.strip().casefold()


def calculate_grade(marks: float) -> str:
    """Grade scale: A 90-100, B 80-89, C 70-79, D 60-69, F below 60."""
    score = float(marks)
    if not math.isfinite(score) or not 0 <= score <= 100:
        raise ValueError("Marks must be a number between 0 and 100.")
    if score >= 90:
        return "A"
    if score >= 80:
        return "B"
    if score >= 70:
        return "C"
    if score >= 60:
        return "D"
    return "F"


def add_student(students: Students, student_id: str, name: str, marks: float) -> Tuple[bool, str]:
    """Validate and add a student without replacing any existing record."""
    clean_id, clean_name = student_id.strip(), name.strip()
    if not clean_id:
        return False, "Student ID cannot be empty."
    if not clean_name:
        return False, "Student Name cannot be empty or whitespace."
    key = normalize_student_id(clean_id)
    if key in students:
        return False, "❌ Student ID already exists! Please enter a unique ID."
    try:
        score = float(marks)
        grade = calculate_grade(score)
    except (TypeError, ValueError):
        return False, "Student Marks must be a valid number between 0 and 100."
    students[key] = {"student_id": clean_id, "name": clean_name, "marks": score, "grade": grade}
    return True, "✅ Student added successfully!"


def edit_student(students: Students, student_id: str, new_marks: float) -> Tuple[bool, str]:
    """Update marks and recalculate the selected student's grade."""
    key = normalize_student_id(student_id)
    if key not in students:
        return False, "Student ID was not found."
    try:
        score = float(new_marks)
        grade = calculate_grade(score)
    except (TypeError, ValueError):
        return False, "Marks must be a valid number between 0 and 100."
    students[key]["marks"] = score
    students[key]["grade"] = grade
    return True, "✅ Student marks updated successfully!"


def delete_student(students: Students, student_id: str) -> Tuple[bool, str, Optional[Student]]:
    """Delete exactly the selected student and return the removed record."""
    key = normalize_student_id(student_id)
    if key not in students:
        return False, "Student ID was not found.", None
    return True, "🗑️ Student deleted successfully!", students.pop(key)


def calculate_statistics(students: Students) -> Optional[Dict[str, float]]:
    """Calculate student count, average, maximum, and minimum marks."""
    if not students:
        return None
    marks = [float(record["marks"]) for record in students.values()]
    return {
        "total_students": float(len(marks)),
        "average": sum(marks) / len(marks),
        "highest": max(marks),
        "lowest": min(marks),
    }


# ------------------------- Terminal reporting -------------------------
def print_terminal_report(action_message: str, students: Students) -> None:
    """Print a fresh terminal report only after a successful data change."""
    print(f"\n{action_message}")
    print("=" * 58)
    print("                 STUDENT GRADE MANAGER")
    print("=" * 58)
    records = sorted(students.values(), key=lambda r: str(r["student_id"]).casefold())
    if not records:
        print("No student records available.")
    else:
        print(f"{'ID':<13}{'Name':<25}{'Marks':>9}  {'Grade':>6}")
        print("-" * 58)
        for record in records:
            print(
                f"{str(record['student_id']):<13}"
                f"{str(record['name']):<25}"
                f"{float(record['marks']):>9.2f}  "
                f"{str(record['grade']):>6}"
            )
    stats = calculate_statistics(students)
    print("-" * 58)
    if stats is None:
        print("Total Students : 0")
        print("Class Average  : N/A")
        print("Highest Marks  : N/A")
        print("Lowest Marks   : N/A")
    else:
        print(f"Total Students : {int(stats['total_students'])}")
        print(f"Class Average  : {stats['average']:.2f}")
        print(f"Highest Marks  : {stats['highest']:.2f}")
        print(f"Lowest Marks   : {stats['lowest']:.2f}")
    print("=" * 58)


# ------------------------- Styling -------------------------
def inject_custom_css() -> None:
    st.markdown(
        """
        <style>
        @import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Manrope:wght@600;700;800&display=swap');
        .stApp{background:radial-gradient(circle at 88% 0%,rgba(124,58,237,.08),transparent 28rem),linear-gradient(180deg,#F8FAFF 0%,#F1F5FF 100%);color:#172033;font-family:'DM Sans',sans-serif}
        [data-testid="stHeader"]{background:rgba(248,250,255,.82)}
        .block-container{max-width:1450px;padding-top:1.7rem;padding-bottom:3rem}
        section[data-testid="stSidebar"]{background:linear-gradient(180deg,#0F172A 0%,#172554 100%);border-right:1px solid rgba(255,255,255,.08)}
        section[data-testid="stSidebar"] *{color:#F8FAFC}
        section[data-testid="stSidebar"] [data-testid="stCaptionContainer"]{color:#CBD5E1!important}
        .hero{position:relative;overflow:hidden;padding:1.8rem 2rem;border-radius:24px;color:white;background:linear-gradient(115deg,#0F172A 0%,#1D4ED8 58%,#7C3AED 100%);box-shadow:0 18px 42px rgba(37,99,235,.18);margin-bottom:1.35rem}
        .hero:after{content:"";position:absolute;width:240px;height:240px;border-radius:50%;right:-55px;top:-115px;background:rgba(255,255,255,.10);box-shadow:-90px 180px 0 -35px rgba(255,255,255,.07)}
        .hero-kicker{color:#BFDBFE;font-size:.78rem;font-weight:700;letter-spacing:.16em;text-transform:uppercase;margin-bottom:.45rem}
        .hero h1{color:#fff;font-family:'Manrope',sans-serif;font-size:clamp(1.75rem,3vw,2.5rem);line-height:1.15;margin:0;font-weight:800}
        .hero p{color:#E0E7FF;margin:.65rem 0 0;font-size:1rem;max-width:760px}
        .section-heading{font-family:'Manrope',sans-serif;color:#172033;font-size:1.25rem;font-weight:800;margin:1.25rem 0 .15rem}
        .section-subtitle{color:#64748B;font-size:.91rem;margin-bottom:.9rem}
        .metric-card{min-height:132px;padding:1.1rem 1.15rem;border:1px solid #E2E8F0;border-radius:18px;background:rgba(255,255,255,.92);box-shadow:0 8px 24px rgba(15,23,42,.045)}
        .metric-top{display:flex;align-items:center;justify-content:space-between;gap:.5rem;color:#64748B;font-size:.82rem;font-weight:700}
        .metric-icon{display:inline-flex;align-items:center;justify-content:center;width:34px;height:34px;border-radius:11px;background:#EFF6FF;font-size:1.1rem}
        .metric-value{color:#0F172A;font-family:'Manrope',sans-serif;font-size:2rem;line-height:1.25;font-weight:800;margin-top:.5rem}
        .metric-foot{color:#94A3B8;font-size:.76rem;margin-top:.15rem}
        .performance{padding:1.2rem 1.4rem;border-radius:18px;border:1px solid;margin:1.1rem 0 1.5rem}
        .performance-title{font-family:'Manrope',sans-serif;font-size:1.12rem;font-weight:800;margin-bottom:.2rem}
        .performance-average{font-size:.92rem;font-weight:600}
        .performance-green{background:#ECFDF3;border-color:#86EFAC;color:#166534}
        .performance-orange{background:#FFF7ED;border-color:#FDBA74;color:#9A3412}
        .performance-yellow{background:#FEFCE8;border-color:#FDE047;color:#854D0E}
        .performance-red{background:#FEF2F2;border-color:#FCA5A5;color:#991B1B}
        div[data-testid="stForm"]{border:1px solid #E2E8F0;border-radius:18px;padding:1.2rem 1.3rem;background:rgba(255,255,255,.92)}
        div[data-testid="stButton"] button,div[data-testid="stFormSubmitButton"] button{border-radius:11px;font-weight:700;min-height:2.75rem;transition:transform 120ms ease,box-shadow 120ms ease}
        div[data-testid="stButton"] button:hover,div[data-testid="stFormSubmitButton"] button:hover{transform:translateY(-1px);box-shadow:0 7px 18px rgba(37,99,235,.16)}
        div[data-testid="stDataFrame"]{border:1px solid #E2E8F0;border-radius:16px;overflow:hidden}
        .sidebar-brand{font-family:'Manrope',sans-serif;font-size:1.05rem;font-weight:800;color:white;margin-bottom:.2rem}
        .sidebar-small{font-size:.78rem;color:#CBD5E1;margin-bottom:1.25rem}
        .empty-state{background:#fff;border:1px dashed #CBD5E1;border-radius:18px;padding:2rem;text-align:center;color:#64748B}
        @media(max-width:700px){.hero{padding:1.35rem;border-radius:18px}.metric-card{min-height:115px}.metric-value{font-size:1.65rem}}
        </style>
        """,
        unsafe_allow_html=True,
    )


# ------------------------- Dashboard UI -------------------------
def display_header() -> None:
    st.markdown(
        """<div class="hero"><div class="hero-kicker">Academic insights • Student records</div>
        <h1>🎓 Student Grade Manager</h1><p>Manage student marks, track class performance,
        and keep every record organized in one simple dashboard.</p></div>""",
        unsafe_allow_html=True,
    )


def display_metric_card(container, label: str, value: str, icon: str, footnote: str) -> None:
    container.markdown(
        f"""<div class="metric-card"><div class="metric-top"><span>{label}</span>
        <span class="metric-icon">{icon}</span></div><div class="metric-value">{value}</div>
        <div class="metric-foot">{footnote}</div></div>""",
        unsafe_allow_html=True,
    )


def display_performance_message(average: float) -> None:
    if average > 80:
        css_class, message = "performance-green", "🟢 Excellent Class Performance!"
    elif average > 60:
        css_class, message = "performance-orange", "🟠 Good Class Performance!"
    elif average > 40:
        css_class, message = "performance-yellow", "🟡 Average Class Performance!"
    else:
        css_class, message = "performance-red", "🔴 Class Performance Needs Improvement!"
    st.markdown(
        f"""<div class="performance {css_class}"><div class="performance-title">{message}</div>
        <div class="performance-average">Class average: {average:.2f} / 100</div></div>""",
        unsafe_allow_html=True,
    )


def display_dashboard(students: Students) -> None:
    st.markdown('<div class="section-heading">Class overview</div>', unsafe_allow_html=True)
    st.markdown('<div class="section-subtitle">Live statistics update after every successful change.</div>', unsafe_allow_html=True)
    stats = calculate_statistics(students)
    if stats is None:
        cards = [
            ("Total Students", "0", "👨‍🎓", "Students currently registered"),
            ("Class Average", "—", "📊", "Average marks out of 100"),
            ("Highest Marks", "—", "🏆", "Top score in the class"),
            ("Lowest Marks", "—", "📉", "Lowest score in the class"),
        ]
    else:
        cards = [
            ("Total Students", str(int(stats["total_students"])), "👨‍🎓", "Students currently registered"),
            ("Class Average", f"{stats['average']:.2f}", "📊", "Average marks out of 100"),
            ("Highest Marks", f"{stats['highest']:.1f}", "🏆", "Top score in the class"),
            ("Lowest Marks", f"{stats['lowest']:.1f}", "📉", "Lowest score in the class"),
        ]
    columns = st.columns(4, gap="medium")
    for column, card in zip(columns, cards):
        display_metric_card(column, *card)
    if stats is None:
        st.info("No student records available.")
    else:
        display_performance_message(stats["average"])


# ------------------------- Download / export helpers -------------------------
def create_csv_download(records: List[Dict[str, object]]) -> bytes:
    """Create UTF-8 CSV bytes for the records currently shown in the table."""
    output = io.StringIO(newline="")
    fieldnames = ["Student ID", "Name", "Marks", "Grade"]
    writer = csv.DictWriter(output, fieldnames=fieldnames)
    writer.writeheader()
    for record in records:
        writer.writerow(record)
    # UTF-8 BOM makes names display correctly when opened in Microsoft Excel.
    return output.getvalue().encode("utf-8-sig")


def create_excel_download(records: List[Dict[str, object]]) -> bytes:
    """Create a formatted Excel workbook with student rows and class summary."""
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Student Records"

    headers = ["Student ID", "Name", "Marks", "Grade"]
    sheet.append(headers)
    for record in records:
        sheet.append([
            str(record["Student ID"]),
            str(record["Name"]),
            float(record["Marks"]),
            str(record["Grade"]),
        ])

    header_fill = PatternFill(fill_type="solid", fgColor="1F4E78")
    header_font = Font(bold=True, color="FFFFFF")
    for cell in sheet[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for row in sheet.iter_rows(min_row=2, min_col=1, max_col=4):
        for cell in row:
            cell.alignment = Alignment(vertical="center")
        row[2].number_format = "0.0"

    widths = [18, 28, 14, 12]
    for column_index, width in enumerate(widths, start=1):
        sheet.column_dimensions[get_column_letter(column_index)].width = width

    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions
    sheet.row_dimensions[1].height = 24

    # Include a summary of the exported (currently visible) records.
    summary = workbook.create_sheet("Class Summary")
    summary.append(["Metric", "Value"])
    marks = [float(record["Marks"]) for record in records]
    summary_rows = [
        ("Total Students", len(marks)),
        ("Class Average", round(sum(marks) / len(marks), 2) if marks else "N/A"),
        ("Highest Marks", max(marks) if marks else "N/A"),
        ("Lowest Marks", min(marks) if marks else "N/A"),
        ("Exported On", datetime.now().strftime("%Y-%m-%d %H:%M:%S")),
    ]
    for row in summary_rows:
        summary.append(list(row))
    for cell in summary[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
    summary.column_dimensions["A"].width = 22
    summary.column_dimensions["B"].width = 24
    summary.freeze_panes = "A2"

    buffer = io.BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


# ------------------------- Table view -------------------------
def sort_key(record: Student, option: str):
    if option == "Student Name":
        return str(record["name"]).casefold()
    if option == "Highest Marks":
        return -float(record["marks"])
    if option == "Lowest Marks":
        return float(record["marks"])
    student_id = str(record["student_id"])
    return (0, int(student_id)) if student_id.isdigit() else (1, student_id.casefold())


def display_students(students: Students) -> None:
    st.markdown('<div class="section-heading">Student records</div>', unsafe_allow_html=True)
    st.markdown('<div class="section-subtitle">Search by student ID or name, then choose how to sort the results.</div>', unsafe_allow_html=True)
    if not students:
        st.markdown(
            '<div class="empty-state"><div style="font-size:2.2rem">📚</div>'
            '<h3 style="color:#172033;margin:.5rem 0">No students yet</h3>'
            '<p style="margin:0">Choose <b>Add Student</b> in the sidebar to create your first record.</p></div>',
            unsafe_allow_html=True,
        )
        return
    sort_col, search_col = st.columns([1, 2], gap="medium")
    with sort_col:
        sort_option = st.selectbox(
            "Sort students by",
            ["Student ID", "Student Name", "Highest Marks", "Lowest Marks"],
            key="students_sort_option",
        )
    with search_col:
        query = st.text_input("Search students", placeholder="Enter a Student ID or name...", key="students_search_query")
    records = list(students.values())
    if query.strip():
        term = query.strip().casefold()
        records = [r for r in records if term in str(r["student_id"]).casefold() or term in str(r["name"]).casefold()]
    records.sort(key=lambda record: sort_key(record, sort_option))
    if not records:
        st.warning("No students match your search.")
        return
    table_data = [
        {"Student ID": str(r["student_id"]), "Name": str(r["name"]), "Marks": float(r["marks"]), "Grade": str(r["grade"])}
        for r in records
    ]
    st.dataframe(
        table_data,
        width="stretch",
        hide_index=True,
        column_config={
            "Student ID": st.column_config.TextColumn("Student ID", width="medium"),
            "Name": st.column_config.TextColumn("Name", width="large"),
            "Marks": st.column_config.NumberColumn("Marks", format="%.1f", width="small"),
            "Grade": st.column_config.TextColumn("Grade", width="small"),
        },
    )
    st.caption(f"Showing {len(records)} of {len(students)} student record(s).")

    st.markdown('<div class="section-heading">⬇️ Download student records</div>', unsafe_allow_html=True)
    st.markdown(
        '<div class="section-subtitle">Downloads include the records currently displayed, respecting your search and sort selection.</div>',
        unsafe_allow_html=True,
    )
    csv_data = create_csv_download(table_data)
    excel_data = create_excel_download(table_data)
    download_col1, download_col2 = st.columns(2, gap="medium")
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    with download_col1:
        st.download_button(
            "⬇️ Download CSV",
            data=csv_data,
            file_name=f"student_grade_records_{timestamp}.csv",
            mime="text/csv",
            width="stretch",
            key="download_students_csv",
            help="Download the visible student list as a CSV file.",
        )
    with download_col2:
        st.download_button(
            "📊 Download Excel",
            data=excel_data,
            file_name=f"student_grade_records_{timestamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            width="stretch",
            key="download_students_excel",
            help="Download a formatted Excel workbook with student records and a class summary.",
        )


# ------------------------- Add / edit / delete views -------------------------
def render_add_student(students: Students) -> None:
    st.markdown('<div class="section-heading">➕ Add a student</div>', unsafe_allow_html=True)
    st.markdown('<div class="section-subtitle">Enter the student details. The grade is calculated automatically from marks.</div>', unsafe_allow_html=True)
    with st.form("add_student_form", clear_on_submit=False):
        id_col, name_col = st.columns(2)
        with id_col:
            student_id = st.text_input("Student ID", placeholder="e.g. 101", help="IDs are unique; matching is case-insensitive.")
        with name_col:
            name = st.text_input("Student Name", placeholder="e.g. Priya")
        marks = st.number_input("Student Marks", min_value=0.0, max_value=100.0, value=0.0, step=0.5, format="%.1f")
        submitted = st.form_submit_button("➕ Add Student", type="primary", width="stretch")
    if submitted:
        success, message = add_student(students, student_id, name, marks)
        if success:
            st.session_state.flash_message = message
            st.session_state.flash_type = "success"
            print_terminal_report(f"[ADD] Student {student_id.strip()} added successfully.", students)
            st.rerun()
        else:
            st.error(message)


def render_edit_student(students: Students) -> None:
    st.markdown('<div class="section-heading">✏️ Edit student marks</div>', unsafe_allow_html=True)
    st.markdown('<div class="section-subtitle">Update marks; the grade and class statistics recalculate automatically.</div>', unsafe_allow_html=True)
    if not students:
        st.warning("No students available to edit. Add a student first.")
        return
    records = sorted(students.values(), key=lambda r: str(r["student_id"]).casefold())
    ids = [str(r["student_id"]) for r in records]
    selected_id = st.selectbox("Select Student ID", ids, key="edit_student_select")
    record = students[normalize_student_id(selected_id)]
    c1, c2, c3 = st.columns(3)
    c1.metric("Student Name", str(record["name"]))
    c2.metric("Current Marks", f"{float(record['marks']):.1f}")
    c3.metric("Current Grade", str(record["grade"]))
    with st.form("edit_student_form"):
        new_marks = st.number_input(
            "Updated Marks", min_value=0.0, max_value=100.0,
            value=float(record["marks"]), step=0.5, format="%.1f",
            key=f"edit_marks_{normalize_student_id(selected_id)}",
        )
        submitted = st.form_submit_button("💾 Update Marks", type="primary", width="stretch")
    if submitted:
        old_marks = float(record["marks"])
        success, message = edit_student(students, selected_id, new_marks)
        if success:
            st.session_state.flash_message = message
            st.session_state.flash_type = "success"
            print_terminal_report(
                f"[EDIT] Student {selected_id} marks updated from {old_marks:g} to {float(new_marks):g}.",
                students,
            )
            st.rerun()
        else:
            st.error(message)


def render_delete_student(students: Students) -> None:
    st.markdown('<div class="section-heading">🗑️ Delete a student</div>', unsafe_allow_html=True)
    st.markdown('<div class="section-subtitle">Review the selected record and confirm before deleting it.</div>', unsafe_allow_html=True)
    if not students:
        st.warning("⚠️ No students available to delete.")
        return
    records = sorted(students.values(), key=lambda r: str(r["student_id"]).casefold())
    ids = [str(r["student_id"]) for r in records]
    selected_id = st.selectbox("Select Student ID to delete", ids, key="delete_student_select")
    record = students[normalize_student_id(selected_id)]
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("Student ID", str(record["student_id"]))
    c2.metric("Name", str(record["name"]))
    c3.metric("Marks", f"{float(record['marks']):.1f}")
    c4.metric("Grade", str(record["grade"]))
    confirm_key = f"delete_confirm_{normalize_student_id(selected_id)}_{st.session_state.delete_widget_version}"
    confirmed = st.checkbox("I confirm that I want to delete this student.", key=confirm_key)
    if st.button("🗑️ Delete Student", type="primary", disabled=not confirmed, width="stretch", key="delete_student_button"):
        deleted_name, deleted_marks = str(record["name"]), float(record["marks"])
        success, message, removed = delete_student(students, selected_id)
        if success and removed is not None:
            st.session_state.delete_widget_version += 1
            st.session_state.flash_message = message
            st.session_state.flash_type = "success"
            print_terminal_report(
                f"[DELETE] Student {selected_id} ({deleted_name}, {deleted_marks:g} marks) deleted successfully.",
                students,
            )
            st.rerun()
        else:
            st.error(message)


# ------------------------- Quit view -------------------------
def render_quit_application() -> None:
    if st.session_state.exit_confirmed:
        st.markdown(
            '<div class="hero"><div class="hero-kicker">Session paused</div>'
            '<h1>👋 Thanks for using Student Grade Manager!</h1>'
            '<p>Your student records remain available in this browser session. '
            'The Streamlit server has not been stopped.</p></div>',
            unsafe_allow_html=True,
        )
        st.button("↩️ Return to Application", type="primary", on_click=return_to_application, width="stretch")
        return
    st.markdown('<div class="section-heading">🚪 Quit application</div>', unsafe_allow_html=True)
    st.warning("You are about to leave the Student Grade Manager interface. Your records will remain in this browser session.")
    st.write("Select **Exit Application** to show the goodbye screen.")
    st.button("Exit Application", type="primary", on_click=confirm_exit, width="stretch")


# ------------------------- Main -------------------------
def main() -> None:
    initialize_session_state()
    inject_custom_css()

    with st.sidebar:
        st.markdown('<div class="sidebar-brand">🎓 Student Grade Manager</div>', unsafe_allow_html=True)
        st.markdown('<div class="sidebar-small">STUDENT ANALYTICS WORKSPACE</div>', unsafe_allow_html=True)
        st.markdown("---")
        st.markdown("**NAVIGATION**")
        for operation, widget_key in OPERATIONS.items():
            st.checkbox(operation, key=widget_key, on_change=activate_operation, args=(operation,))
        st.markdown("---")
        st.caption(f"Student records in this session: {len(st.session_state.students)}")
        st.caption("Choose one operation at a time.")

    if st.session_state.exit_confirmed:
        render_quit_application()
        return

    selected = [op for op, key in OPERATIONS.items() if st.session_state.get(key, False)]
    if len(selected) > 1:
        st.warning("Please select only one operation from the sidebar.")
        return

    display_header()

    # A successful add/edit/delete stores a one-time message and triggers a rerun.
    # Display it now, before drawing the dashboard with the updated records.
    flash_message = st.session_state.pop("flash_message", None)
    flash_type = st.session_state.get("flash_type", "success")
    if flash_message:
        getattr(st, flash_type)(flash_message)

    students: Students = st.session_state.students
    if selected != ["Quit Application"]:
        display_dashboard(students)
    if not selected:
        st.info("Select an operation from the sidebar to get started.")
    elif selected[0] == "Add Student":
        render_add_student(students)
    elif selected[0] == "Edit Student Marks":
        render_edit_student(students)
    elif selected[0] == "Delete Student":
        render_delete_student(students)
    elif selected[0] == "Show Students":
        display_students(students)
    elif selected[0] == "Quit Application":
        render_quit_application()


if __name__ == "__main__":
    main()
