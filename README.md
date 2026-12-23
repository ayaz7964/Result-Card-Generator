# School Result Card Generator

A Streamlit application that reads a school's Excel marks sheet and generates:
1. One combined PDF (one student per A4 page).
2. A ZIP containing an individual PDF for every student.

## Install

Install Python 3.10 or newer. Open a terminal in this folder and run:

```bash
python -m venv venv
```

Activate the environment:

**Windows**
```bash
venv\Scripts\activate
```

**Linux / Kali / macOS**
```bash
source venv/bin/activate
```

Install dependencies:

```bash
pip install -r requirements.txt
```

Run:

```bash
streamlit run app.py
```

A browser tab will open. Upload your `.xlsx` workbook.

## Settings for the screenshot layout

The screenshot appears to use:
- Main subject headings on Excel row 4
- Subheadings (Theory) on row 5
- Maximum marks on row 6
- First student record on row 7

Use these defaults in the app, then verify the detected student preview and subject columns before generating.

## Important notes

- The app does not modify your original Excel file.
- Use one workbook per class, or one workbook with a separate worksheet for each class.
- For each class/section, upload the workbook or select its worksheet, set the class and section labels, and generate the PDFs.
- Review the detected student list and column mapping before printing.
- If your marks sheet has different row positions, change the row settings in the app.
- The current template prints one student per A4 page and includes school name, exam title, session, class, section, student details, subject marks, total, percentage, grade, attendance, and signature lines.
- The app reads the total, percentage, grade, and attendance values from Excel rather than recalculating them. This preserves the school's existing grading policy.
