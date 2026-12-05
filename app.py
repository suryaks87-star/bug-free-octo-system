import io
import re
from pathlib import Path

import pandas as pd
import streamlit as st

from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate,
    Paragraph,
    Spacer,
    Table,
    TableStyle,
    Image as RLImage,
    PageBreak
)

# ============================================================
# FUTURE GATE - STUDENT REPORT CARD GENERATOR
# ============================================================

st.set_page_config(
    page_title="Future Gate - Student Report Card Generator",
    page_icon="📘",
    layout="wide"
)

PASS_MARK = 17
MAX_MARK = 50

EXAM_TITLE = "PERIODIC TEST 2 (2026-2027) STATEMENT OF MARKS"
PRINCIPAL_NAME = "MOHAMMED AMEEN"

# Grade 3: English, Second Language, Mathematics, Science
# Excel columns M, N, O, P

SUBJECTS_G3 = [
    ("English", 12),
    ("Second Language", 13),
    ("Mathematics", 14),
    ("EVS", 15),
]

# Grades 4-8: Five subjects
# Excel columns O, P, Q, R, S

SUBJECTS_G4_8 = [
    ("English", 14),
    ("Second Language", 15),
    ("Mathematics", 16),
    ("Science", 17),
    ("Indian Social Studies", 18),
]


# ============================================================
# LOGO LOADING FROM GITHUB
# ============================================================

BASE_DIR = Path(__file__).resolve().parent
LOGO_PATH = BASE_DIR / "future_gate_logo.png"

logo_bytes = None

if LOGO_PATH.is_file():
    try:
        logo_bytes = LOGO_PATH.read_bytes()
    except Exception:
        logo_bytes = None


# ============================================================
# GENERAL FUNCTIONS
# ============================================================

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


def numeric_mark(value):

    if value is None:
        return None

    if isinstance(value, str):

        value = value.strip()

        if not value or value.upper() in {
            "AB", "A", "-", "NA", "N/A"
        }:
            return None

        value = value.replace(",", "")

    try:

        number = float(value)

        return int(number) if number.is_integer() else number

    except (TypeError, ValueError):

        return None


def display_mark(value):

    if value is None:
        return "—"

    if isinstance(value, str):

        if not value.strip():
            return "—"

        if value.strip().upper() in {"AB", "A"}:
            return value.strip().upper()

    mark = numeric_mark(value)

    if mark is not None:
        return str(mark)

    return clean_text(value) or "—"


def cell_value(row, column):

    try:
        return row.iloc[column]
    except Exception:
        return None


# ============================================================
# READ TEACHER NAMES
# ============================================================

def load_teacher_map(uploaded_file):

    teacher_map = {}

    if uploaded_file is None:
        return teacher_map

    uploaded_file.seek(0)

    raw = pd.read_excel(
        uploaded_file,
        header=None,
        dtype=object
    )

    for _, row in raw.iterrows():

        if len(row) < 2:
            continue

        class_name = normalise_class(row.iloc[0])
        teacher_name = clean_text(row.iloc[1])

        if not class_name or not teacher_name:
            continue

        if class_name in {"CLASS", "SECTION"}:
            continue

        teacher_map[class_name] = teacher_name

    return teacher_map


# ============================================================
# READ STUDENT DATA
# ============================================================

def read_class_students(excel_bytes, sheet_name):

    df = pd.read_excel(
        io.BytesIO(excel_bytes),
        sheet_name=sheet_name,
        header=None,
        skiprows=2,
        dtype=object
    )

    grade = class_grade(sheet_name)

    subject_columns = (
        SUBJECTS_G3 if grade == 3 else SUBJECTS_G4_8
    )

    students = []

    for _, row in df.iterrows():

        si_no = clean_text(cell_value(row, 0))
        admission_no = clean_text(cell_value(row, 1))
        student_name = clean_text(cell_value(row, 2))
        second_language = clean_text(cell_value(row, 3))

        if not student_name:
            continue

        if student_name.lower() in {
            "student name",
            "name of student"
        }:
            continue

        marks = []

        for subject, column in subject_columns:

            raw_mark = cell_value(row, column)

            marks.append((subject, raw_mark))

        students.append({

            "si_no": si_no,

            "admission_no": admission_no,

            "student_name": student_name,

            "second_language": second_language,

            "marks": marks,

        })

    return students, subject_columns


# ============================================================
# CREATE ONE STUDENT REPORT CARD
# ============================================================

def create_student_pdf_page(
    story,
    student,
    class_name,
    teacher_name,
    logo_bytes=None
):

    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "ReportTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=14,
        leading=18,
        alignment=TA_CENTER,
        spaceAfter=3
    )

    school_style = ParagraphStyle(
        "SchoolName",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=16,
        leading=15,
        alignment=TA_CENTER
    )

    normal = ParagraphStyle(
        "SmallNormal",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=9,
        leading=12
    )

    table_header = ParagraphStyle(
        "TableHeader",
        parent=normal,
        fontName="Helvetica-Bold",
        alignment=TA_CENTER
    )

    # Centre-align marks and serial numbers; left-align subject names.
    marks_cell_style = ParagraphStyle(
        "MarksCell",
        parent=normal,
        alignment=TA_CENTER
    )

    subject_cell_style = ParagraphStyle(
        "SubjectCell",
        parent=normal,
        alignment=0  # TA_LEFT
    )

    footer_style = ParagraphStyle(
        "Footer",
        parent=normal,
        alignment=TA_CENTER,
        textColor=colors.black,
        fontSize=8
    )

    # --------------------------------------------------------
    # PRINCIPAL STYLE
    # Both PRINCIPAL and MOHAMMED AMEEN move right together.
    # --------------------------------------------------------

    principal_style = ParagraphStyle(
        "PrincipalStyle",
        parent=normal,
        alignment=TA_CENTER,
        leftIndent=10 * mm
    )

    # --------------------------------------------------------
    # LOGO - LARGER SIZE
    # Original proportions are maintained.
    # --------------------------------------------------------

    logo = ""

    if logo_bytes:

        try:

            logo = RLImage(
                io.BytesIO(logo_bytes),
                width=38 * mm,
                height=32 * mm,
                kind="proportional"
            )

        except Exception:

            logo = ""

    heading = [

        Paragraph(
            "FUTURE GATE INDIAN PRIVATE SCHOOL",
            school_style
        ),

        Paragraph(
            "PERIODIC TEST 2 (2026-2027)<br/>STATEMENT OF MARKS",
            title_style
        ),

    ]

    header = Table(
        [[logo, heading]],
        colWidths=[43 * mm, 133 * mm]
    )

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

    # --------------------------------------------------------
    # STUDENT DETAILS
    # --------------------------------------------------------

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

    info_table = Table(
        student_info,
        colWidths=[43 * mm, 133 * mm]
    )

    info_table.setStyle(TableStyle([

        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),

        ("BACKGROUND", (0, 0), (0, -1),
         colors.HexColor("#EAF0F7")),
        ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),

        ("LEFTPADDING", (0, 0), (-1, -1), 7),

        ("RIGHTPADDING", (0, 0), (-1, -1), 7),

        ("TOPPADDING", (0, 0), (-1, -1), 7),

        ("BOTTOMPADDING", (0, 0), (-1, -1), 7),

    ]))

    story.append(info_table)

    story.append(Spacer(1, 8 * mm))

    # --------------------------------------------------------
    # SUBJECT MARKS TABLE
    # --------------------------------------------------------

    marks_data = [[

        Paragraph("<b>SL. NO.</b>", table_header),

        Paragraph("<b>SUBJECT</b>", table_header),

        Paragraph("<b>MARKS OBTAINED</b>", table_header),

        Paragraph("<b>MAXIMUM MARKS</b>", table_header),

        Paragraph("<b>MINIMUM PASS MARK</b>", table_header),

    ]]

    total_obtained = 0.0

    any_numeric = False

    for serial_no, (subject, raw_mark) in enumerate(
        student["marks"],
        start=1
    ):

        shown_subject = (

            student["second_language"]

            if subject.strip().lower() == "second language"
            and student["second_language"]

            else subject

        )

        # Display every subject name in CAPITAL LETTERS,
        # including the student's selected Second Language.
        shown_subject = str(shown_subject).strip().upper()

        mark = numeric_mark(raw_mark)

        shown_mark = display_mark(raw_mark)

        if mark is not None:

            any_numeric = True

            total_obtained += float(mark)

        marks_data.append([

            Paragraph(str(serial_no), marks_cell_style),

            Paragraph(shown_subject, subject_cell_style),

            Paragraph(shown_mark, marks_cell_style),

            Paragraph(str(MAX_MARK), marks_cell_style),

            Paragraph(str(PASS_MARK), marks_cell_style),

        ])

    marks_table = Table(
        marks_data,
        colWidths=[
            15 * mm,
            51 * mm,
            32 * mm,
            38 * mm,
            40 * mm
        ]
    )

    marks_table.setStyle(TableStyle([

        ("BACKGROUND", (0, 0), (-1, 0),
         colors.HexColor("#DCE6F1")),

        ("GRID", (0, 0), (-1, -1), 0.6, colors.black),

        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),

        ("ALIGN", (0, 0), (-1, -1), "CENTER"),

        ("LEFTPADDING", (0, 0), (-1, -1), 5),

        ("RIGHTPADDING", (0, 0), (-1, -1), 5),

        ("TOPPADDING", (0, 0), (-1, -1), 8),

        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),

        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),

    ]))

    story.append(marks_table)

    story.append(Spacer(1, 5 * mm))

    # --------------------------------------------------------
    # TOTAL MARKS AND PERCENTAGE
    # --------------------------------------------------------

    subject_count = len(student["marks"])

    total_max = subject_count * MAX_MARK

    total_display = (
        display_mark(total_obtained)
        if any_numeric
        else "—"
    )

    percentage = (
        total_obtained / total_max * 100
        if total_max
        else 0
    )

    summary_data = [[

        Paragraph("<b>TOTAL MARKS</b>", normal),

        Paragraph(
            f"{total_display} / {total_max}",
            normal
        ),

        Paragraph("<b>PERCENTAGE</b>", normal),

        Paragraph(
            f"{percentage:.1f}%" if any_numeric else "—",
            normal
        ),

    ]]

    summary = Table(
        summary_data,
        colWidths=[
            34 * mm,
            54 * mm,
            34 * mm,
            54 * mm
        ]
    )

    summary.setStyle(TableStyle([

        ("GRID", (0, 0), (-1, -1), 0.5, colors.black),

        ("BACKGROUND", (0, 0), (0, 0),
         colors.HexColor("#EAF0F7")),

        ("BACKGROUND", (2, 0), (2, 0),
         colors.HexColor("#EAF0F7")),

        ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),

        ("ALIGN", (1, 0), (-1, -1), "CENTER"),

        ("LEFTPADDING", (0, 0), (-1, -1), 6),

        ("TOPPADDING", (0, 0), (-1, -1), 8),

        ("BOTTOMPADDING", (0, 0), (-1, -1), 8),

    ]))

    story.append(summary)

    # --------------------------------------------------------
    # SIGNATURE SECTION
    # --------------------------------------------------------

    story.append(Spacer(1, 30 * mm))

    signature_data = [

        ["", ""],

        [
            Paragraph("<b>CLASS TEACHER</b>", normal),

            Paragraph("<b>PRINCIPAL</b>", principal_style),
        ],

        [
            Paragraph(teacher_name or "", normal),

            Paragraph(PRINCIPAL_NAME, principal_style),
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

        ("LINEABOVE", (0, 1), (0, 1),
         0.7, colors.black),

        ("LINEABOVE", (1, 1), (1, 1),
         0.7, colors.black),

    ]))

    story.append(signatures)

    story.append(Spacer(1, 35 * mm))

    # --------------------------------------------------------
    # FOOTER
    # --------------------------------------------------------

    story.append(Paragraph(

        "FUTURE GATE INDIAN SCHOOL | PERIODIC TEST 2 (2026-2027) | STATEMENT OF MARKS",

        footer_style

    ))


# ============================================================
# GENERATE CLASS PDF
# ============================================================

def generate_class_pdf(
    class_name,
    students,
    teacher_name,
    logo_bytes
):

    buffer = io.BytesIO()

    doc = SimpleDocTemplate(

        buffer,

        pagesize=A4,

        rightMargin=17 * mm,

        leftMargin=17 * mm,

        topMargin=14 * mm,

        bottomMargin=14 * mm,

        title=f"{class_name} Report Cards"

    )

    story = []

    for index, student in enumerate(students):

        create_student_pdf_page(

            story=story,

            student=student,

            class_name=class_name,

            teacher_name=teacher_name,

            logo_bytes=logo_bytes

        )

        if index != len(students) - 1:

            story.append(PageBreak())

    doc.build(story)

    buffer.seek(0)

    return buffer.getvalue()


# ============================================================
# STREAMLIT INTERFACE
# ============================================================

st.title("Future Gate – Student Report Card Generator")

st.caption(
    "Upload the student marks workbook and Teacher.xlsx "
    "to generate class-wise report cards."
)

with st.sidebar:

    st.header("Report Card Settings")

    st.write(
        "**Heading:** PERIODIC TEST 2 (2026-2027)"
    )

    st.write(
        "**Principal:** MOHAMMED AMEEN"
    )

    st.write(
        "**Maximum Marks:** 50"
    )

    st.write(
        "**Pass Mark:** 17"
    )


# ============================================================
# FILE UPLOADS
# ============================================================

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

    "Student data should start from row 3. "
    "Grade 3 marks are read from columns M:P. "
    "Grades 4–8 marks are read from columns O:S."

)


# ============================================================
# PROCESS FILES
# ============================================================

if marks_file is not None and teacher_file is not None:

    try:

        marks_bytes = marks_file.getvalue()

        teacher_map = load_teacher_map(teacher_file)

        excel = pd.ExcelFile(
            io.BytesIO(marks_bytes)
        )

        class_sheets = [

            sheet for sheet in excel.sheet_names

            if class_grade(sheet) in range(3, 9)

        ]

        if not class_sheets:

            st.error(
                "No class worksheets named like 3A, 4A, 5B, etc. were found."
            )

        else:

            if logo_bytes is not None:

                st.success(
                    "Logo loaded successfully: future_gate_logo.png"
                )

            else:

                st.error(
                    "Logo not found. Please check that "
                    "future_gate_logo.png is in the same GitHub folder as app.py."
                )

            st.success(

                f"Found {len(class_sheets)} class sheet(s): "

                + ", ".join(class_sheets)

            )

            if st.button(

                "Generate All Class Report Cards",

                type="primary",

                use_container_width=True

            ):

                generated = {}

                errors = []

                progress = st.progress(0)

                status = st.empty()

                for index, class_name in enumerate(class_sheets):

                    try:

                        students, _ = read_class_students(
                            marks_bytes,
                            class_name
                        )

                        if not students:

                            errors.append(
                                f"{class_name}: no student records found"
                            )

                            continue

                        teacher_name = teacher_map.get(
                            normalise_class(class_name),
                            ""
                        )

                        if not teacher_name:

                            errors.append(
                                f"{class_name}: teacher name not found in Teacher.xlsx"
                            )

                        pdf_bytes = generate_class_pdf(

                            class_name=class_name,

                            students=students,

                            teacher_name=teacher_name,

                            logo_bytes=logo_bytes

                        )

                        generated[f"{class_name}.pdf"] = pdf_bytes

                        status.write(

                            f"Generated {class_name}.pdf "
                            f"({len(students)} student report(s))"

                        )

                    except Exception as exc:

                        errors.append(
                            f"{class_name}: {exc}"
                        )

                    progress.progress(
                        (index + 1) / len(class_sheets)
                    )

                st.session_state["generated_class_pdfs"] = generated

                st.session_state["generation_errors"] = errors


            # ------------------------------------------------
            # DOWNLOAD GENERATED REPORTS
            # ------------------------------------------------

            generated = st.session_state.get(
                "generated_class_pdfs",
                {}
            )

            errors = st.session_state.get(
                "generation_errors",
                []
            )

            if generated:

                st.subheader(
                    "Download Individual Class PDFs"
                )

                st.write(
                    "Click a class PDF to download that class."
                )

                for filename, pdf_bytes in generated.items():

                    col1, col2 = st.columns([4, 1])

                    with col1:

                        st.write(
                            f"📄 **{filename}**"
                        )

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

                st.warning(
                    "Please review these items:"
                )

                for error in errors:

                    st.write(f"- {error}")


    except Exception as exc:

        st.error(
            f"Could not read the uploaded Excel files: {exc}"
        )


elif marks_file is not None or teacher_file is not None:

    st.warning(
        "Please upload both the Student Marks Excel workbook and Teacher.xlsx."
    )


# ============================================================
# LOGO REMINDER
# ============================================================

st.divider()

st.caption(
    "Logo file required in the same GitHub folder: future_gate_logo.png"
)
