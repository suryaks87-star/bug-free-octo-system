# Student Report Card Generator

A Streamlit app that reads a class marks Excel workbook and creates one combined PDF containing an individual report card for every student.

## Features
- Upload `.xlsx` or `.xls` files.
- Select the worksheet.
- Map Excel columns, including duplicate `Second Language` headings:
  - Second Language name (e.g. ARABIC, MALAYALAM, HINDI, FRENCH)
  - Second Language marks
- Automatically counts students with a student name.
- Select the class from Grade 3, 4, 5, 6, 7 or 8, and optionally enter its division (A, B, etc.). The selected grade determines marks:
  - Grades 3–5: maximum 30, pass mark 12
  - Grades 6–8: maximum 25, pass mark 10
- Blank marks stay blank. A report with missing subject marks is labelled `INCOMPLETE – MARKS NOT ENTERED`.
- Generates one combined PDF with one student per page.

## Excel columns
Your workbook should contain one student per row and columns for:
- SI No. (optional)
- Admission No. / FGS ID
- Student Name
- Second Language (language name)
- English (marks)
- Second Language (marks)
- Mathematics
- Science
- Indian Social Studies

The app lets you select the correct columns manually, so duplicate column headings are supported.

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy on Streamlit Community Cloud
1. Create a GitHub repository.
2. Upload `app.py`, `requirements.txt`, and `README.md`.
3. Open Streamlit Community Cloud and connect your GitHub account.
4. Choose the repository, branch, and `app.py` as the main file.
5. Deploy.
