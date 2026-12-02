marks_data = [[
    Paragraph("<b>SL. NO.</b>", table_header),
    Paragraph("<b>SUBJECT</b>", table_header),
    Paragraph("<b>MARKS OBTAINED</b>", table_header),
    Paragraph("<b>MAXIMUM MARKS</b>", table_header),
    Paragraph("<b>MINIMUM PASS MARK</b>", table_header),
]]

total_obtained = 0.0
all_numeric = True
any_numeric = False

for serial_no, (subject, raw_mark) in enumerate(student["marks"], start=1):
    shown_subject = (
        student["second_language"]
        if subject.strip().lower() == "second language"
        and student["second_language"]
        else subject
    )

    mark = numeric_mark(raw_mark)
    shown_mark = display_mark(raw_mark)

    if mark is None:
        all_numeric = False
    else:
        any_numeric = True
        total_obtained += float(mark)

    marks_data.append([
        Paragraph(str(serial_no), normal),
        Paragraph(shown_subject, normal),
        Paragraph(shown_mark, normal),
        Paragraph(str(MAX_MARK), normal),
        Paragraph(str(PASS_MARK), normal),
    ])

marks_table = Table(
    marks_data,
    colWidths=[15*mm, 51*mm, 32*mm, 38*mm, 40*mm]
)

marks_table.setStyle(TableStyle([
    ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#DCE6F1")),
    ("GRID", (0, 0), (-1, -1), 0.6, colors.black),
    ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
    ("ALIGN", (0, 0), (0, -1), "CENTER"),
    ("ALIGN", (2, 0), (-1, -1), "CENTER"),
    ("LEFTPADDING", (0, 0), (-1, -1), 5),
    ("RIGHTPADDING", (0, 0), (-1, -1), 5),
    ("TOPPADDING", (0, 0), (-1, -1), 8),
    ("BOTTOMPADDING", (0, 0), (-1, -1), 8),
    ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
]))
story.append(marks_table)
