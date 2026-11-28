import io
import re
from datetime import datetime

import pandas as pd
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, PageBreak,
    KeepTogether
)

st.set_page_config(page_title="Student Report Card Generator", page_icon="📄", layout="wide")

st.title("Periodic Test 2 – Student Report Card Generator")
st.caption("Upload the class marks Excel file and generate one PDF containing individual student report cards.")

st.info(
    "Marking rules: Grades 3–5 → Maximum 30, Pass mark 12 | "
    "Grades 6–8 → Maximum 25, Pass mark 10"
)

uploaded = st.file_uploader("Upload class marks Excel file", type=["xlsx", "xls"])

def clean_name(value):
    return re.sub(r"\s+", " ", str(value)).strip()

def find_col(columns, terms, exclude=None):
    exclude = set(exclude or [])
    for idx, col in enumerate(columns):
        norm = clean_name(col).lower()
        if idx not in exclude and any(term in norm for term in terms):
            return idx
    return None

def make_pdf(df, mapping, class_label, max_mark, pass_mark, exam_title, school_name,
             teacher_name, principal_name):
    buffer = io.BytesIO()
    doc = SimpleDocTemplate(
        buffer, pagesize=A4,
        rightMargin=18*mm, leftMargin=18*mm,
        topMargin=15*mm, bottomMargin=17*mm
    )
    styles = getSampleStyleSheet()
    title_style = ParagraphStyle(
        "ReportTitle", parent=styles["Title"], fontName="Helvetica-Bold",
        fontSize=15, leading=19, alignment=TA_CENTER, spaceAfter=4
    )
    subtitle_style = ParagraphStyle(
        "SubTitle", parent=styles["Normal"], fontName="Helvetica-Bold",
        fontSize=12, leading=15, alignment=TA_CENTER, spaceAfter=15
    )
    normal = ParagraphStyle(
        "Info", parent=styles["Normal"], fontName="Helvetica",
        fontSize=9.5, leading=13
    )
    small = ParagraphStyle(
        "Small", parent=styles["Normal"], fontName="Helvetica",
        fontSize=8, leading=10
    )

    story = []
    subjects = [
        ("English", mapping["english"]),
        ("Second Language", mapping["language_marks"]),
        ("Mathematics", mapping["mathematics"]),
        ("Science", mapping["science"]),
        ("Indian Social Studies", mapping["social_studies"]),
    ]

    for row_num, (_, row) in enumerate(df.iterrows()):
        if row_num:
            story.append(PageBreak())

        student = clean_name(row.iloc[mapping["student_name"]])
        admission = clean_name(row.iloc[mapping["admission"]])
        lang = clean_name(row.iloc[mapping["language_name"]])
        lang = "" if lang.lower() in ("nan", "none", "") else lang.upper()

        story.append(Paragraph(school_name.upper(), title_style))
        story.append(Paragraph(f"{exam_title.upper()}<br/>STATEMENT OF MARKS", subtitle_style))

        info_data = [
            [Paragraph("<b>STUDENT NAME</b>", normal), ":", Paragraph(student, normal)],
            [Paragraph("<b>FGS ID / ADMISSION NO.</b>", normal), ":", Paragraph(admission, normal)],
            [Paragraph("<b>GRADE &amp; DIVISION</b>", normal), ":", Paragraph(class_label, normal)],
        ]
        info_table = Table(info_data, colWidths=[53*mm, 5*mm, 105*mm], rowHeights=[8*mm]*3)
        info_table.setStyle(TableStyle([
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("LEFTPADDING", (0,0), (-1,-1), 2),
            ("RIGHTPADDING", (0,0), (-1,-1), 3),
        ]))
        story.append(info_table)
        story.append(Spacer(1, 10*mm))

        header = ["SL. NO.", "SUBJECT", "MARKS\nOBTAINED", "MAXIMUM\nMARKS", "MINIMUM\nPASS MARK"]
        table_data = [header]
        obtained_values = []
        missing = False

        for i, (subject, col_idx) in enumerate(subjects, start=1):
            display_subject = lang if subject == "Second Language" and lang else subject
            raw = row.iloc[col_idx]
            if pd.isna(raw) or clean_name(raw) == "":
                mark_text = ""
                missing = True
                obtained_values.append(None)
            else:
                try:
                    mark = float(raw)
                    mark_text = str(int(mark)) if mark.is_integer() else str(mark)
                    obtained_values.append(mark)
                except (ValueError, TypeError):
                    mark_text = clean_name(raw)
                    missing = True
                    obtained_values.append(None)
            table_data.append([str(i), display_subject, mark_text, str(max_mark), str(pass_mark)])

        marks_table = Table(
            table_data,
            colWidths=[16*mm, 69*mm, 29*mm, 29*mm, 31*mm],
            rowHeights=[13*mm] + [13*mm]*5,
            repeatRows=1
        )
        marks_table.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#E8EDF3")),
            ("TEXTCOLOR", (0,0), (-1,0), colors.HexColor("#172B4D")),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
            ("FONTNAME", (0,1), (-1,-1), "Helvetica"),
            ("FONTSIZE", (0,0), (-1,-1), 8.5),
            ("ALIGN", (0,0), (0,-1), "CENTER"),
            ("ALIGN", (2,0), (-1,-1), "CENTER"),
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("GRID", (0,0), (-1,-1), 0.7, colors.HexColor("#596579")),
            ("LEFTPADDING", (1,0), (1,-1), 7),
        ]))
        story.append(marks_table)
        story.append(Spacer(1, 8*mm))

        valid_marks = [m for m in obtained_values if m is not None]
        total_obtained = sum(valid_marks)
        total_max = len(valid_marks) * max_mark
        percentage = (total_obtained / total_max * 100) if total_max else 0
        all_subjects_present = len(valid_marks) == len(subjects)
        all_passed = all(m >= pass_mark for m in valid_marks) if valid_marks else False
        if not all_subjects_present:
            result = "INCOMPLETE – MARKS NOT ENTERED"
        else:
            result = "PASS" if all_passed else "FAIL"

        summary_data = [
            ["TOTAL MARKS", f"{total_obtained:g} / {total_max:g}", "PERCENTAGE", f"{percentage:.2f}%"],
            ["OVERALL RESULT", result, "", ""],
        ]
        summary = Table(summary_data, colWidths=[35*mm, 45*mm, 35*mm, 59*mm], rowHeights=[10*mm, 10*mm])
        summary.setStyle(TableStyle([
            ("GRID", (0,0), (-1,-1), 0.6, colors.HexColor("#596579")),
            ("BACKGROUND", (0,0), (0,-1), colors.HexColor("#F1F3F5")),
            ("BACKGROUND", (2,0), (2,0), colors.HexColor("#F1F3F5")),
            ("FONTNAME", (0,0), (0,-1), "Helvetica-Bold"),
            ("FONTNAME", (2,0), (2,0), "Helvetica-Bold"),
            ("FONTNAME", (1,1), (1,1), "Helvetica-Bold"),
            ("FONTSIZE", (0,0), (-1,-1), 8.5),
            ("SPAN", (1,1), (3,1)),
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("LEFTPADDING", (0,0), (-1,-1), 6),
        ]))
        story.append(summary)
        story.append(Spacer(1, 25*mm))

        sign_data = [[
            Paragraph("CLASS TEACHER", small),
            Paragraph("PRINCIPAL", small)
        ], [
            Paragraph(teacher_name if teacher_name else "", small),
            Paragraph(principal_name if principal_name else "PRINCIPAL", small)
        ]]
        sign_table = Table(sign_data, colWidths=[87*mm, 87*mm], rowHeights=[8*mm, 7*mm])
        sign_table.setStyle(TableStyle([
            ("LINEABOVE", (0,0), (0,0), 0.6, colors.black),
            ("LINEABOVE", (1,0), (1,0), 0.6, colors.black),
            ("ALIGN", (0,0), (-1,-1), "CENTER"),
            ("VALIGN", (0,0), (-1,-1), "BOTTOM"),
            ("FONTSIZE", (0,0), (-1,-1), 8),
        ]))
        story.append(sign_table)

    def footer(canvas, doc):
        canvas.saveState()
        canvas.setFont("Helvetica", 7)
        canvas.setFillColor(colors.HexColor("#555555"))
        canvas.drawCentredString(A4[0]/2, 8*mm,
            f"{school_name} | {exam_title} | STATEMENT OF MARKS")
        canvas.restoreState()

    doc.build(story, onFirstPage=footer, onLaterPages=footer)
    buffer.seek(0)
    return buffer.getvalue()

if uploaded:
    try:
        xls = pd.ExcelFile(uploaded)
        sheet = st.selectbox("Select worksheet", xls.sheet_names)
        raw_df = pd.read_excel(xls, sheet_name=sheet, header=0)
        st.subheader("Preview")
        st.dataframe(raw_df.head(8), use_container_width=True)

        columns = list(raw_df.columns)
        st.markdown("### Confirm the Excel columns")
        st.caption("If your file has duplicate column headings, choose the correct column by its position in the list.")
        col_labels = [f"{i+1}. {clean_name(c)}" for i, c in enumerate(columns)]

        def default_idx(terms, excluded=None):
            found = find_col(columns, terms, excluded)
            return found if found is not None else 0

        student_default = default_idx(["student name", "name"])
        admission_default = default_idx(["admission no", "admission", "fgs id"])
        lang_name_default = default_idx(["second language", "language"])
        # Prefer the second occurrence of a Second Language column for marks.
        lang_candidates = [i for i,c in enumerate(columns) if "second language" in clean_name(c).lower()]
        lang_marks_default = lang_candidates[1] if len(lang_candidates) > 1 else default_idx(["language marks", "second language"], [lang_name_default])
        english_default = default_idx(["english"])
        maths_default = default_idx(["mathematics", "maths"])
        science_default = default_idx(["science"])
        social_default = default_idx(["indian social", "social studies"])

        c1, c2, c3 = st.columns(3)
        with c1:
            student_col = st.selectbox("Student Name column", range(len(columns)), index=student_default, format_func=lambda i: col_labels[i])
            admission_col = st.selectbox("Admission No. column", range(len(columns)), index=admission_default, format_func=lambda i: col_labels[i])
        with c2:
            language_col = st.selectbox("Second Language NAME column", range(len(columns)), index=lang_name_default, format_func=lambda i: col_labels[i])
            language_marks_col = st.selectbox("Second Language MARKS column", range(len(columns)), index=lang_marks_default, format_func=lambda i: col_labels[i])
        with c3:
            english_col = st.selectbox("English marks column", range(len(columns)), index=english_default, format_func=lambda i: col_labels[i])
            maths_col = st.selectbox("Mathematics marks column", range(len(columns)), index=maths_default, format_func=lambda i: col_labels[i])
            science_col = st.selectbox("Science marks column", range(len(columns)), index=science_default, format_func=lambda i: col_labels[i])
            social_col = st.selectbox("Indian Social Studies marks column", range(len(columns)), index=social_default, format_func=lambda i: col_labels[i])

        selected_grade = st.selectbox("Select the class whose Excel file you are uploading", [3, 4, 5, 6, 7, 8], index=1)
        division = st.text_input("Division", placeholder="e.g. A")
        class_label = f"{selected_grade}{division.strip().upper()}" if division.strip() else str(selected_grade)
        st.caption(f"Selected class: {class_label}")
        exam_title = st.text_input("Examination title", value="PERIODIC TEST 2 (2026-2027)")
        school_name = st.text_input("School name", value="FUTURE GATE INDIAN PRIVATE SCHOOL")
        teacher_name = st.text_input("Class teacher name (optional)", value="")
        principal_name = st.text_input("Principal name (optional)", value="MOHAMMED AMEEN")

        max_mark, pass_mark = (30, 12) if selected_grade in [3, 4, 5] else (25, 10)

        mapping = {
            "student_name": student_col, "admission": admission_col,
            "language_name": language_col, "language_marks": language_marks_col,
            "english": english_col, "mathematics": maths_col,
            "science": science_col, "social_studies": social_col
        }

        valid_df = raw_df.copy()
        # Drop rows with no student name; retain students even when some marks are blank.
        valid_df = valid_df[valid_df.iloc[:, student_col].notna()].copy()

        st.markdown("### Automatic class summary")
        a, b, c = st.columns(3)
        a.metric("Students found", len(valid_df))
        b.metric("Maximum mark per subject", max_mark)
        c.metric("Minimum pass mark", pass_mark)
        st.caption("Blank marks remain blank. A student with one or more blank subject marks is shown as INCOMPLETE, not automatically failed.")

        if len(valid_df):
            marks_cols = [english_col, language_marks_col, maths_col, science_col, social_col]
            issues = []
            for col_idx in marks_cols:
                numeric = pd.to_numeric(valid_df.iloc[:, col_idx], errors="coerce")
                if (numeric.dropna() > max_mark).any():
                    issues.append(f"Some marks in '{columns[col_idx]}' exceed the selected maximum of {max_mark}.")
                if (numeric.dropna() < 0).any():
                    issues.append(f"Some marks in '{columns[col_idx]}' are negative.")
            for issue in issues:
                st.warning(issue)

            if st.button("Generate all student report cards", type="primary", disabled=bool(issues)):
                if len(set(mapping.values())) != len(mapping):
                    st.error("Each field must use the correct separate Excel column. Please check the column selections.")
                else:
                    pdf_bytes = make_pdf(
                        valid_df, mapping, class_label.strip(), max_mark, pass_mark,
                        exam_title.strip(), school_name.strip(),
                        teacher_name.strip(), principal_name.strip()
                    )
                    filename = re.sub(r"[^A-Za-z0-9_-]+", "_", class_label.strip())
                    st.success(f"Created report cards for {len(valid_df)} students.")
                    st.download_button(
                        "Download combined PDF",
                        data=pdf_bytes,
                        file_name=f"Report_Cards_{filename}.pdf",
                        mime="application/pdf"
                    )
        else:
            st.warning("No student names were found. Check the selected worksheet and header row.")
    except Exception as e:
        st.error(f"Could not read this workbook: {e}")
else:
    st.markdown("### Excel format expected")
    st.write("Include one row per student with columns for Admission No., Student Name, Second Language name, English, Second Language marks, Mathematics, Science and Indian Social Studies.")
    st.write("If your workbook uses different or duplicate column headings, you can select the correct columns after uploading.")
