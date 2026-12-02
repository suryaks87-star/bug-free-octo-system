import io
import re
import os
from datetime import date

import pandas as pd
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle,
    Image as RLImage, PageBreak, KeepTogether
)

# ------------------------------------------------------------
# Future Gate - Student Report Card Generator
#
# Excel format expected:
#   - Student workbook: one worksheet per class (3A, 4A, ...)
#   - Student data starts on Excel row 3 (row index 3)
#   - Student details: A = SI No, B = Admission No,
#                      C = Student Name, D = Second Language
#   - Grade 3 totals: M:P (English, Second Language, Mathematics, Science)
#   - Grades 4-8 totals: O:S (English, Second Language, Mathematics,
#                          Science, Indian Social Studies)
#   - Teacher.xlsx: first column = class, second column = teacher name.
#     It may have no header row (as in the supplied Teacher.xlsx).
# ------------------------------------------------------------

st.set_page_config(
    page_title="Future Gate - Student Report Card Generator",
    page_icon="📘",
    layout="wide"
)

SUBJECTS_G3 = [
    ("English", 12),             # Excel column M
    ("Second Language", 13),     # Excel column N
    ("Mathematics", 14),         # Excel column O
    ("Science", 15),             # Excel column P
]
SUBJECTS_G4_8 = [
    ("English", 14),                 # Excel column O
    ("Second Language", 15),         # Excel column P
    ("Mathematics", 16),             # Excel column Q
    ("Science", 17),                 # Excel column R
    ("Indian Social Studies", 18),   # Excel column S
]

PASS_MARK = 17
MAX_MARK = 50


def clean_text(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def class_grade(class_name):
    match = re.match(r"\s*(\d+)", str(class_name))
    return int(match.group(1)) if match else None


def normalise_class(value):
    return clean_text(value).replace(" ", "").upper()


def load_teacher_map(uploaded_file):
    """Read Teacher.xlsx. Supports the supplied two-column, no-header format."""
    teacher_map = {}
    if uploaded_file is None:
        return teacher_map

    uploaded_file.seek(0)
    raw = pd.read_excel(uploaded_file, header=None, dtype=object)

    for _, row in raw.iterrows():
        if len(row) < 2:
            continue
        class_name = normalise_class(row.iloc[0])
        teacher_name = clean_text(row.iloc[1])
        if not class_name or not teacher_name:
            continue
        # Ignore a possible header row.
        if class_name in {"CLASS", "SECTION"} and teacher_name.upper() in {
            "TEACHER", "TEACHER NAME", "CLASS TEACHER"
        }:
            continue
        teacher_map[class_name] = teacher_name

    return teacher_map


def cell_value(row, zero_based_col):
    try:
        return row.iloc[zero_based_col]
    except Exception:
        return None


def numeric_mark(value):
    """Return a numeric mark, or None for AB/blank/non-numeric entries."""
    if value is None:
        return None
    if isinstance(value, str):
        value = value.strip()
        if not value or value.upper() in {"AB", "A", "-", "NA", "N/A"}:
            return None
        value = value.replace(",", "")
    try:
        number = float(value)
        return int(number) if number.is_integer() else number
    except (TypeError, ValueError):
        return None


def display_mark(value):
    if value is None or (isinstance(value, str) and not value.strip()):
        return "—"
    if isinstance(value, str) and value.strip().upper() in {"AB", "A"}:
        return value.strip().upper()
    mark = numeric_mark(value)
    if mark is not None:
        return str(mark)
    return clean_text(value) or "—"


def read_class_students(excel_bytes, sheet_name):
    """Read a class sheet. Data begins on Excel row 3."""
    df = pd.read_excel(
        io.BytesIO(excel_bytes),
        sheet_name=sheet_name,
        header=None,
        skiprows=2,
        dtype=object
    )

    grade = class_grade(sheet_name)
    subject_columns = SUBJECTS_G3 if grade == 3 else SUBJECTS_G4_8

    students = []
    for _, row in df.iterrows():
        si_no = clean_text(cell_value(row, 0))
        admission_no = clean_text(cell_value(row, 1))
        student_name = clean_text(cell_value(row, 2))
        second_language = clean_text(cell_value(row, 3))

        # Ignore blank rows and repeated headings.
        if not student_name or student_name.lower() in {"student name", "name of student"}:
            continue

        marks = []
        for subject, col in subject_columns:
            raw_mark = cell_value(row, col)
            marks.append((subject, raw_mark))

        students.append({
            "si_no": si_no,
            "admission_no": admission_no,
            "student_name": student_name,
            "second_language": second_language,
            "marks": marks,
        })

    return students, subject_columns


def make_logo(uploaded_logo):
    if uploaded_logo is None:
        return None
    try:
        uploaded_logo.seek(0)
        return RLImage(uploaded_logo, width=27 * mm, height=20 * mm, kind="proportional")
    except Exception:
        return None


def create_student_pdf_page(story, student, class_name, teacher_name,
                            principal_name, exam_title, logo_bytes=None):
    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "ReportTitle", parent=styles["Title"], fontName="Helvetica-Bold",
        fontSize=15, leading=18, alignment=TA_CENTER, spaceAfter=3
    )
    school_style = ParagraphStyle(
        "SchoolName", parent=styles["Normal"], fontName="Helvetica-Bold",
        fontSize=12, leading=15, alignment=TA_CENTER
    )
    normal = ParagraphStyle(
        "SmallNormal", parent=styles["Normal"], fontName="Helvetica",
        fontSize=9, leading=12
    )
    table_header = ParagraphStyle(
        "TableHeader", parent=normal, fontName="Helvetica-Bold",
        alignment=TA_CENTER
    )
    footer_style = ParagraphStyle(
        "Footer", parent=normal, alignment=TA_CENTER,
        textColor=colors.black, fontSize=8
    )

    # Keep the school logo at the top-left and the examination heading centred.
    logo = ""
    if logo_bytes:
        try:
            logo = RLImage(
                io.BytesIO(logo_bytes), width=35 * mm,
                height=28 * mm, kind="proportional"
            )
        except Exception:
            logo = ""

    heading = [
        Paragraph("FUTURE GATE INDIAN SCHOOL", school_style),
        Paragraph(
            "PERIODIC TEST 2 (2026-2027)<br/>STATEMENT OF MARKS",
            title_style
        ),
    ]
    header = Table([[logo, heading]], colWidths=[40 * mm, 136 * mm])
    header.setStyle(TableStyle([
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (1, 0), (1, 0), "CENTER"),
        ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ("RIGHTPADDING", (0, 0), (-1, -1), 2),
        ("TOPPADDING", (0, 0), (-1, -1), 2),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 5),
    ]))
    story.append(header)
    story.append(Spacer(1, 7 * mm))

    # Student details: no SI No. and no class-teacher name in this section.
    # Admission Number is displayed as FGS ID, matching the earlier format.
    student_info = [
        [
            Paragraph("<b>Student Name</b>", normal),
            Paragraph(student["student_name"], normal),
        ],
        [
            Paragraph("<b>FGS ID</b>", normal),
            Paragraph(student["admission_no"], normal),
        ],
        [
            Paragraph("<b>Grade &amp; Division</b>", normal),
            Paragraph(clean_text(class_name), normal),
        ],
    ]
    info_table = Table(student_info, colWidths=[43 * mm, 133 * mm])
    info_table.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#EAF0F7")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
        ("TOPPADDING", (0, 0), (-1, -1), 7),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),
    ]))
    story.append(info_table)
    story.append(Spacer(1, 8 * mm))

    # Use each student's actual second-language name as the subject heading.
    marks_data = [[
        Paragraph("<b>SUBJECT</b>", table_header),
        Paragraph("<b>MARKS OBTAINED</b>", table_header),
        Paragraph("<b>MAXIMUM MARKS</b>", table_header),
        Paragraph("<b>MINIMUM PASS MARK</b>", table_header),
    ]]

    total_obtained = 0.0
    all_numeric = True
    any_numeric = False

    for subject, raw_mark in student["marks"]:
        shown_subject = (
            student["second_language"]
            if subject.strip().lower() == "second language"
               and student["second_language"]
            else subject
        )
        # Display every subject name in CAPITAL LETTERS.
        shown_subject = str(shown_subject).strip().upper()
        mark = numeric_mark(raw_mark)
        shown_mark = display_mark(raw_mark)

        if mark is None:
            all_numeric = False
        else:
            any_numeric = True
            total_obtained += float(mark)

        marks_data.append([
            Paragraph(shown_subject, normal),
            Paragraph(shown_mark, normal),
            Paragraph(str(MAX_MARK), normal),
            Paragraph(str(PASS_MARK), normal),
        ])

    marks_table = Table(
        marks_data,
        colWidths=[66 * mm, 34 * mm, 38 * mm, 38 * mm]
    )
    marks_table.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DCE6F1")),
        ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (1, 0), (-1, -1), "CENTER"),
        ("LEFTPADDING", (0, 0), (-1, -1), 7),
        ("RIGHTPADDING", (0, 0), (-1, -1), 7),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
    ]))
    story.append(marks_table)
    story.append(Spacer(1, 5 * mm))

    subject_count = len(student["marks"])
    total_max = subject_count * MAX_MARK
    total_display = display_mark(total_obtained) if any_numeric else "—"
    percentage = (total_obtained / total_max * 100) if total_max else 0

    summary_data = [[
        Paragraph("<b>TOTAL MARKS</b>", normal),
        Paragraph(f"{total_display} / {total_max}", normal),
        Paragraph("<b>PERCENTAGE</b>", normal),
        Paragraph(f"{percentage:.1f}%" if any_numeric else "—", normal),
    ]]
    summary = Table(
        summary_data,
        colWidths=[34 * mm, 54 * mm, 34 * mm, 54 * mm]
    )
    summary.setStyle(TableStyle([
        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),
        ("BACKGROUND", (0, 0), (0, 0), colors.HexColor("#EAF0F7")),
        ("BACKGROUND", (2, 0), (2, 0), colors.HexColor("#EAF0F7")),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
        ("ALIGN", (1, 0), (-1, -1), "CENTER"),
        ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ("TOPPADDING", (0, 0), (-1, -1), 8),
        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ]))
    story.append(summary)

    # Signature names appear only at the bottom of the report card.
    story.append(Spacer(1, 30 * mm))
    signature_data = [
        ["", ""],
        [
            Paragraph("<b>CLASS TEACHER</b>", normal),
            Paragraph("<b>PRINCIPAL</b>", normal),
        ],
        [
            Paragraph(teacher_name or "", normal),
            Paragraph("MOHAMMED AMEEN", normal),
        ],
    ]
    signatures = Table(
        signature_data,
        colWidths=[88 * mm, 88 * mm],
        rowHeights=[8 * mm, 7 * mm, 7 * mm]
    )
    signatures.setStyle(TableStyle([
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "BOTTOM"),
        ("LINEABOVE", (0, 1), (0, 1), 0.7, colors.black),
        ("LINEABOVE", (1, 1), (1, 1), 0.7, colors.black),
    ]))
    story.append(signatures)
    story.append(Spacer(1, 7 * mm))
    story.append(Paragraph(
        "FUTURE GATE INDIAN SCHOOL | PERIODIC TEST 2 (2026-2027) | STATEMENT OF MARKS",
        footer_style
    ))


def generate_class_pdf(class_name, students, teacher_name, principal_name,
                       exam_title, logo_bytes):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=A4,
        rightMargin=17*mm, leftMargin=17*mm,
        topMargin=14*mm, bottomMargin=14*mm,
        title=f"{class_name} Report Cards"
    )
    story = []
    for index, student in enumerate(students):
        create_student_pdf_page(
            story, student, class_name, teacher_name,
            principal_name, exam_title, logo_bytes
        )
        if index != len(students) - 1:
            story.append(PageBreak())
    doc.build(story)
    buffer.seek(0)
    return buffer.getvalue()


# --------------------------- UI ----------------------------

st.title("Future Gate – Student Report Card Generator")
st.caption("Upload the student marks workbook and Teacher.xlsx. The app creates one PDF per class.")

with st.sidebar:
    st.header("Report Card Settings")
    exam_title = "PERIODIC TEST 2 (2026-2027) STATEMENT OF MARKS"
    principal_name = "MOHAMMED AMEEN"
    st.write("**Heading:** PERIODIC TEST 2 (2026-2027) STATEMENT OF MARKS")
    st.write("**Principal:** MOHAMMED AMEEN")

left, right = st.columns(2)
with left:
    marks_file = st.file_uploader(
        "1. Upload Student Marks Excel",
        type=["xlsx", "xls"],
        key="marks_upload"
    )
with right:
    teacher_file = st.file_uploader(
        "2. Upload Teacher.xlsx",
        type=["xlsx", "xls"],
        key="teacher_upload"
    )

st.info(
    "Expected format: student data starts on row 3. Grade 3 totals are in M:P; "
    "Grades 4–8 totals are in O:S. Teacher.xlsx uses column 1 for class and "
    "column 2 for teacher name."
)

if marks_file is not None and teacher_file is not None:
    try:
        marks_bytes = marks_file.getvalue()
        teacher_map = load_teacher_map(teacher_file)

        excel = pd.ExcelFile(io.BytesIO(marks_bytes))
        class_sheets = [
            sheet for sheet in excel.sheet_names
            if class_grade(sheet) in range(3, 9)
        ]

        if not class_sheets:
            st.error("No class worksheets named like 3A, 4A, 5B, etc. were found.")
        else:
            # Load the logo already stored in the GitHub repository beside app.py.
            # Match the filename without being sensitive to PNG/JPG extension case.
            app_folder = os.path.dirname(os.path.abspath(__file__))
            logo_candidates = {
                "future_gate_logo.png",
                "future_gate_logo.jpg",
                "future_gate_logo.jpeg",
            }
            logo_path = None
            try:
                for folder, subfolders, filenames in os.walk(app_folder):
                    # Skip repository/system folders that cannot contain the app asset.
                    subfolders[:] = [
                        name for name in subfolders
                        if name not in {".git", "__pycache__", ".streamlit"}
                    ]
                    for filename in filenames:
                        if filename.strip().lower() in logo_candidates:
                            logo_path = os.path.join(folder, filename)
                            break
                    if logo_path:
                        break
            except OSError:
                logo_path = None

            if logo_path and os.path.isfile(logo_path):
                with open(logo_path, "rb") as logo_image:
                    logo_bytes = logo_image.read()
                st.success(f"School logo loaded: {os.path.basename(logo_path)}")
            else:
                logo_bytes = None
                st.error(
                    "Logo not found. Please check that future_gate_logo.PNG "
                    "is uploaded in the GitHub repository, preferably beside app.py."
                )

            st.success(
                f"Found {len(class_sheets)} class sheet(s): "
                + ", ".join(class_sheets)
            )

            if st.button("Generate All Class Report Cards", type="primary",
                         use_container_width=True):
                generated = {}
                errors = []

                progress = st.progress(0)
                status = st.empty()

                for index, class_name in enumerate(class_sheets):
                    try:
                        students, _ = read_class_students(marks_bytes, class_name)
                        if not students:
                            errors.append(f"{class_name}: no student records found")
                            continue

                        teacher_name = teacher_map.get(normalise_class(class_name), "")
                        if not teacher_name:
                            errors.append(
                                f"{class_name}: teacher name not found in Teacher.xlsx"
                            )

                        pdf_bytes = generate_class_pdf(
                            class_name=class_name,
                            students=students,
                            teacher_name=teacher_name,
                            principal_name=principal_name,
                            exam_title=exam_title,
                            logo_bytes=logo_bytes
                        )
                        generated[f"{class_name}.pdf"] = pdf_bytes
                        status.write(
                            f"Generated {class_name}.pdf ({len(students)} student report(s))"
                        )
                    except Exception as exc:
                        errors.append(f"{class_name}: {exc}")

                    progress.progress((index + 1) / len(class_sheets))

                st.session_state["generated_class_pdfs"] = generated
                st.session_state["generation_errors"] = errors

            generated = st.session_state.get("generated_class_pdfs", {})
            errors = st.session_state.get("generation_errors", [])

            if generated:
                st.subheader("Download Individual Class PDFs")
                st.write("Click a class PDF to download only that class.")
                for filename, pdf_bytes in generated.items():
                    col1, col2 = st.columns([4, 1])
                    with col1:
                        st.write(f"📄 **{filename}**")
                    with col2:
                        st.download_button(
                            label="Download",
                            data=pdf_bytes,
                            file_name=filename,
                            mime="application/pdf",
                            key=f"download_{filename}",
                            use_container_width=True
                        )

            if errors:
                st.warning("Please review these items:")
                for error in errors:
                    st.write(f"- {error}")

    except Exception as exc:
        st.error(f"Could not read the uploaded Excel files: {exc}")

elif marks_file is not None or teacher_file is not None:
    st.warning("Please upload both the Student Marks Excel workbook and Teacher.xlsx.")

st.divider()
st.caption("Logo is loaded automatically from future_gate_logo.PNG in the app folder.")
