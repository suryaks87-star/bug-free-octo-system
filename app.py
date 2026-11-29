
import io
import os
import re

import pandas as pd
import streamlit as st

from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table,
    TableStyle, PageBreak, Image
)

st.set_page_config(
    page_title="Future Gate Report Card Generator",
    page_icon="📄",
    layout="wide"
)

st.title("Future Gate – Student Report Card Generator")

st.info(
    "Grades 3–5: Maximum 30 | Pass Mark 10\n\n"
    "Grades 6–8: Maximum 25 | Pass Mark 8.5"
)


def clean_name(value):
    if pd.isna(value):
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


uploaded = st.file_uploader(
    "Upload Class Excel File",
    type=["xlsx", "xls"]
)


def make_pdf(
    df, mapping, class_label, max_mark, pass_mark,
    exam_title, school_name, teacher_name, principal_name,
    selected_grade
):

    buffer = io.BytesIO()

    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        rightMargin=18 * mm,
        leftMargin=18 * mm,
        topMargin=15 * mm,
        bottomMargin=17 * mm
    )

    styles = getSampleStyleSheet()

    title_style = ParagraphStyle(
        "ReportTitle",
        parent=styles["Title"],
        fontName="Helvetica-Bold",
        fontSize=14,
        leading=18,
        alignment=1
    )

    subtitle_style = ParagraphStyle(
        "SubTitle",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=12,
        leading=16,
        alignment=1
    )

    normal = ParagraphStyle(
        "Info",
        parent=styles["Normal"],
        fontSize=9,
        leading=13
    )

    small = ParagraphStyle(
        "Small",
        parent=styles["Normal"],
        fontSize=8,
        leading=11
    )

    story = []

    # SUBJECTS ACCORDING TO GRADE

    subjects = [
        ("English", mapping["english"]),
        ("Second Language", mapping["language_marks"]),
        ("Mathematics", mapping["mathematics"]),
        ("Science", mapping["science"])
    ]

    # Grade 3 does not have Indian Social Studies
    if selected_grade != 3:
        subjects.append(
            ("Indian Social Studies", mapping["social_studies"])
        )

    logo_file = os.path.join(
        os.path.dirname(__file__),
        "future_gate_logo.png"
    )

    for row_num, (_, row) in enumerate(df.iterrows()):

        if row_num > 0:
            story.append(PageBreak())

        student = clean_name(
            row.iloc[mapping["student_name"]]
        )

        admission = clean_name(
            row.iloc[mapping["admission"]]
        )

        language = clean_name(
            row.iloc[mapping["language_name"]]
        )

        # Logo and examination heading

        logo_cell = ""

        if os.path.exists(logo_file):
            logo_cell = Image(
                logo_file,
                width=42 * mm,
                height=28 * mm,
                kind="proportional"
            )

        heading = Paragraph(
            f"{exam_title.upper()}<br/>STATEMENT OF MARKS",
            subtitle_style
        )

        header_table = Table(
            [[logo_cell, heading]],
            colWidths=[52 * mm, 122 * mm],
            rowHeights=[30 * mm]
        )

        header_table.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("ALIGN", (0, 0), (0, 0), "LEFT"),
            ("ALIGN", (1, 0), (1, 0), "CENTER"),
            ("LEFTPADDING", (0, 0), (-1, -1), 0),
            ("RIGHTPADDING", (0, 0), (-1, -1), 0),
        ]))

        story.append(header_table)
        story.append(Spacer(1, 12 * mm))

        # Student details

        info_data = [
            [
                Paragraph("<b>STUDENT NAME</b>", normal),
                ":",
                Paragraph(student, normal)
            ],
            [
                Paragraph("<b>FGS ID</b>", normal),
                ":",
                Paragraph(admission, normal)
            ],
            [
                Paragraph("<b>GRADE &amp; DIVISION</b>", normal),
                ":",
                Paragraph(class_label, normal)
            ]
        ]

        info_table = Table(
            info_data,
            colWidths=[53 * mm, 5 * mm, 105 * mm],
            rowHeights=[8 * mm] * 3
        )

        info_table.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 2),
        ]))

        story.append(info_table)
        story.append(Spacer(1, 10 * mm))

        # Marks table

        table_data = [[
            "SL.\nNO.",
            "SUBJECT",
            "MARKS\nOBTAINED",
            "MAXIMUM\nMARKS",
            "MINIMUM\nPASS MARK"
        ]]

        obtained_values = []

        for i, (subject, col_idx) in enumerate(subjects, start=1):

            if subject == "Second Language":
                display_subject = (
                    language.upper()
                    if language else "SECOND LANGUAGE"
                )
            else:
                display_subject = subject.upper()

            raw_mark = row.iloc[col_idx]

            if pd.isna(raw_mark) or clean_name(raw_mark) == "":
                mark_text = ""
                obtained_values.append(None)

            else:
                try:
                    mark = float(raw_mark)

                    mark_text = (
                        str(int(mark))
                        if mark.is_integer()
                        else str(mark)
                    )

                    obtained_values.append(mark)

                except (ValueError, TypeError):
                    mark_text = clean_name(raw_mark)
                    obtained_values.append(None)

            table_data.append([
                str(i),
                display_subject,
                mark_text,
                str(max_mark),
                str(pass_mark)
            ])

        marks_table = Table(
            table_data,
            colWidths=[
                16 * mm,
                69 * mm,
                29 * mm,
                29 * mm,
                31 * mm
            ],
            rowHeights=[13 * mm] * len(table_data)
        )

        marks_table.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0),
             colors.HexColor("#E8EDF3")),

            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTNAME", (0, 1), (-1, -1), "Helvetica"),

            ("FONTSIZE", (0, 0), (-1, -1), 8.5),

            ("ALIGN", (0, 0), (0, -1), "CENTER"),
            ("ALIGN", (2, 0), (-1, -1), "CENTER"),

            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),

            ("GRID", (0, 0), (-1, -1),
             0.7, colors.HexColor("#596579")),

            ("LEFTPADDING", (1, 0), (1, -1), 7),
        ]))

        story.append(marks_table)
        story.append(Spacer(1, 8 * mm))

        # Result calculation

        valid_marks = [
            mark for mark in obtained_values
            if mark is not None
        ]

        total_obtained = sum(valid_marks)
        total_max = len(subjects) * max_mark

        percentage = (
            total_obtained / total_max * 100
            if total_max else 0
        )

        all_subjects_present = (
            len(valid_marks) == len(subjects)
        )

        all_passed = (
            all(mark >= pass_mark for mark in valid_marks)
            if valid_marks else False
        )

        if not all_subjects_present:
            result = "INCOMPLETE - MARKS NOT ENTERED"
        else:
            result = "PASS" if all_passed else "FAIL"

        summary_data = [
            [
                "TOTAL MARKS",
                f"{total_obtained:g} / {total_max:g}",
                "PERCENTAGE",
                f"{percentage:.2f}%"
            ],
            [
                "OVERALL RESULT",
                result,
                "",
                ""
            ]
        ]

        summary = Table(
            summary_data,
            colWidths=[35 * mm, 45 * mm, 35 * mm, 59 * mm],
            rowHeights=[10 * mm, 10 * mm]
        )

        summary.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1),
             0.6, colors.HexColor("#596579")),

            ("BACKGROUND", (0, 0), (0, -1),
             colors.HexColor("#F1F3F5")),

            ("BACKGROUND", (2, 0), (2, 0),
             colors.HexColor("#F1F3F5")),

            ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
            ("FONTNAME", (2, 0), (2, 0), "Helvetica-Bold"),
            ("FONTNAME", (1, 1), (1, 1), "Helvetica-Bold"),

            ("FONTSIZE", (0, 0), (-1, -1), 8.5),

            ("SPAN", (1, 1), (3, 1)),

            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),

            ("LEFTPADDING", (0, 0), (-1, -1), 6),
        ]))

        story.append(summary)
        story.append(Spacer(1, 25 * mm))

        # SIGNATURE SECTION

        sign_data = [[
            Paragraph("CLASS TEACHER", small),
            Paragraph("PRINCIPAL", small)
        ], [
            Paragraph(
                teacher_name if teacher_name else "",
                small
            ),
            Paragraph(
                principal_name if principal_name else "PRINCIPAL",
                small
            )
        ]]

        sign_table = Table(
            sign_data,
            colWidths=[87 * mm, 87 * mm],
            rowHeights=[8 * mm, 7 * mm]
        )

        sign_table.setStyle(TableStyle([
            ("LINEABOVE", (0, 0), (0, 0), 0.6, colors.black),
            ("LINEABOVE", (1, 0), (1, 0), 0.6, colors.black),

            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "BOTTOM"),

            ("FONTSIZE", (0, 0), (-1, -1), 8),
        ]))

        story.append(sign_table)

    # Footer

    def footer(canvas, doc):
        canvas.saveState()

        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(colors.HexColor("#555555"))

        canvas.drawCentredString(
            A4[0] / 2,
            8 * mm,
            f"{school_name} | {exam_title} | STATEMENT OF MARKS"
        )

        canvas.restoreState()

    doc.build(
        story,
        onFirstPage=footer,
        onLaterPages=footer
    )

    buffer.seek(0)

    return buffer.getvalue()


# EXCEL UPLOAD AND ANALYSIS

if uploaded:

    try:

        xls = pd.ExcelFile(uploaded)

        sheet = st.selectbox(
            "Select Worksheet",
            xls.sheet_names
        )

        raw_df = pd.read_excel(
            xls,
            sheet_name=sheet
        )

        st.subheader("Excel Preview")

        st.dataframe(
            raw_df.head(10),
            use_container_width=True
        )

        columns = list(raw_df.columns)

        col_labels = [
            f"{i + 1}. {clean_name(c)}"
            for i, c in enumerate(columns)
        ]

        # CLASS SELECTION FIRST

        st.subheader("Class Selection")

        selected_grade = st.selectbox(
            "Select Class",
            [3, 4, 5, 6, 7, 8],
            index=1
        )

        division = st.text_input(
            "Division",
            placeholder="A"
        )

        class_label = (
            f"{selected_grade}{division.strip().upper()}"
            if division.strip()
            else str(selected_grade)
        )

        # GRADE-WISE MAXIMUM AND PASSING MARKS

        if selected_grade in [3, 4, 5]:
            max_mark = 30
            pass_mark = 10
        else:
            max_mark = 25
            pass_mark = 8.5

        st.subheader("Select Excel Columns")

        def default_idx(terms, excluded=None):

            excluded = excluded or []

            for i, col in enumerate(columns):

                name = clean_name(col).lower()

                if i in excluded:
                    continue

                if any(term in name for term in terms):
                    return i

            return 0

        student_default = default_idx(
            ["student name", "name"]
        )

        admission_default = default_idx(
            ["admission no", "admission", "fgs id"]
        )

        lang_candidates = [
            i for i, c in enumerate(columns)
            if "second language" in clean_name(c).lower()
        ]

        lang_name_default = (
            lang_candidates[0]
            if len(lang_candidates) >= 2
            else default_idx(["second language", "language"])
        )

        lang_marks_default = (
            lang_candidates[1]
            if len(lang_candidates) >= 2
            else default_idx(
                ["language marks", "second language"],
                [lang_name_default]
            )
        )

        english_default = default_idx(["english"])
        maths_default = default_idx(["mathematics", "maths"])
        science_default = default_idx(["science"])

        # Grade 3 does not need Social Studies column selection

        if selected_grade != 3:
            social_default = default_idx(
                ["indian social", "social studies"]
            )

        c1, c2, c3 = st.columns(3)

        with c1:

            student_col = st.selectbox(
                "Student Name",
                range(len(columns)),
                index=student_default,
                format_func=lambda i: col_labels[i]
            )

            admission_col = st.selectbox(
                "Admission No.",
                range(len(columns)),
                index=admission_default,
                format_func=lambda i: col_labels[i]
            )

        with c2:

            language_col = st.selectbox(
                "Second Language NAME",
                range(len(columns)),
                index=lang_name_default,
                format_func=lambda i: col_labels[i]
            )

            language_marks_col = st.selectbox(
                "Second Language MARKS",
                range(len(columns)),
                index=lang_marks_default,
                format_func=lambda i: col_labels[i]
            )

        with c3:

            english_col = st.selectbox(
                "English Marks",
                range(len(columns)),
                index=english_default,
                format_func=lambda i: col_labels[i]
            )

            maths_col = st.selectbox(
                "Mathematics Marks",
                range(len(columns)),
                index=maths_default,
                format_func=lambda i: col_labels[i]
            )

            science_col = st.selectbox(
                "Science Marks",
                range(len(columns)),
                index=science_default,
                format_func=lambda i: col_labels[i]
            )

            if selected_grade != 3:

                social_col = st.selectbox(
                    "Indian Social Studies Marks",
                    range(len(columns)),
                    index=social_default,
                    format_func=lambda i: col_labels[i]
                )

        # EXAMINATION DETAILS

        st.subheader("Examination Details")

        exam_title = st.text_input(
            "Examination Title",
            value="PERIODIC TEST 2 (2026-2027)"
        )

        school_name = st.text_input(
            "School Name",
            value="FUTURE GATE INDIAN PRIVATE SCHOOL"
        )

        teacher_name = st.text_input(
            "Class Teacher Name",
            value=""
        )

        principal_name = st.text_input(
            "Principal Name",
            value="MOHAMMED AMEEN"
        )

        # COLUMN MAPPING

        mapping = {
            "student_name": student_col,
            "admission": admission_col,
            "language_name": language_col,
            "language_marks": language_marks_col,
            "english": english_col,
            "mathematics": maths_col,
            "science": science_col
        }

        if selected_grade != 3:
            mapping["social_studies"] = social_col

        valid_df = raw_df[
            raw_df.iloc[:, student_col].notna()
        ].copy()

        # CLASS ANALYSIS

        st.subheader("Automatic Class Analysis")

        a, b, c = st.columns(3)

        a.metric(
            "Total Students",
            len(valid_df)
        )

        b.metric(
            "Maximum Mark",
            max_mark
        )

        c.metric(
            "Minimum Pass Mark",
            pass_mark
        )

        st.write(f"**Selected Class:** {class_label}")

        st.write(f"**Examination:** {exam_title}")

        st.caption(
            "Blank marks will remain blank. "
            "Students with missing marks will be labelled INCOMPLETE."
        )

        # MARKS COLUMN VALIDATION

        marks_cols = [
            english_col,
            language_marks_col,
            maths_col,
            science_col
        ]

        if selected_grade != 3:
            marks_cols.append(social_col)

        issues = []

        for col_idx in marks_cols:

            numeric = pd.to_numeric(
                valid_df.iloc[:, col_idx],
                errors="coerce"
            )

            if (numeric.dropna() > max_mark).any():

                issues.append(
                    f"Marks in {columns[col_idx]} exceed {max_mark}."
                )

            if (numeric.dropna() < 0).any():

                issues.append(
                    f"Negative marks found in {columns[col_idx]}."
                )

        for issue in issues:
            st.warning(issue)

        # GENERATE REPORT CARDS

        if st.button(
            "GENERATE ALL STUDENT REPORT CARDS",
            type="primary",
            disabled=bool(issues)
        ):

            required_columns = [
                mapping["student_name"],
                mapping["admission"],
                mapping["language_name"],
                mapping["language_marks"],
                mapping["english"],
                mapping["mathematics"],
                mapping["science"]
            ]

            if selected_grade != 3:
                required_columns.append(
                    mapping["social_studies"]
                )

            if len(set(required_columns)) != len(required_columns):

                st.error(
                    "Please select the correct separate Excel columns."
                )

            else:

                pdf_bytes = make_pdf(
                    valid_df,
                    mapping,
                    class_label,
                    max_mark,
                    pass_mark,
                    exam_title,
                    school_name,
                    teacher_name,
                    principal_name,
                    selected_grade
                )

                filename = re.sub(
                    r"[^A-Za-z0-9_-]+",
                    "_",
                    class_label
                )

                st.success(
                    f"Successfully generated report cards "
                    f"for {len(valid_df)} students."
                )

                st.download_button(
                    "DOWNLOAD ALL REPORT CARDS PDF",
                    data=pdf_bytes,
                    file_name=f"Report_Cards_{filename}.pdf",
                    mime="application/pdf"
                )

    except Exception as e:

        st.error(
            f"Unable to process Excel file: {e}"
        )

else:

    st.markdown("### Upload Instructions")

    st.write("1. Upload the class Excel file.")
    st.write("2. Select the worksheet.")
    st.write("3. Select the class and division.")
    st.write("4. Confirm the Excel columns.")
    st.write("5. Enter examination and signature details.")
    st.write("6. Generate and download all report cards.")
