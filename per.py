import io
import re
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image,
    PageBreak, KeepTogether
)

st.set_page_config(page_title="School Result Card Generator", page_icon="🎓", layout="wide")

st.title("🎓 School Result Card Generator")
st.caption("Upload an Excel result sheet, configure its rows and columns, then generate printable PDF result cards.")

def clean_text(value):
    if pd.isna(value):
        return ""
    return str(value).strip()

def norm(value):
    return re.sub(r"[^a-z0-9]+", " ", clean_text(value).lower()).strip()

def excel_cell(df, excel_row, col):
    """Read a cell using 1-based Excel row and 0-based column."""
    r = excel_row - 1
    if r < 0 or r >= len(df) or col < 0 or col >= df.shape[1]:
        return None
    return df.iat[r, col]

def build_headers(raw, primary_row, secondary_row=None):
    headers = []
    for c in range(raw.shape[1]):
        a = clean_text(raw.iat[primary_row - 1, c]) if 0 <= primary_row - 1 < len(raw) else ""
        b = ""
        if secondary_row and 0 <= secondary_row - 1 < len(raw):
            b = clean_text(raw.iat[secondary_row - 1, c])
        # Avoid duplicate labels when merged cells or repeated text are present.
        if a and b and norm(a) != norm(b):
            label = f"{a} - {b}"
        else:
            label = a or b or f"Column {c + 1}"
        headers.append(label)
    return headers

def guess_column(headers, keywords, default=None):
    for i, h in enumerate(headers):
        nh = norm(h)
        if any(k in nh for k in keywords):
            return i
    return default if default is not None else 0

def format_number(value):
    if value is None or pd.isna(value):
        return ""
    try:
        x = float(value)
        if x.is_integer():
            return f"{int(x):,}"
        return f"{x:,.2f}".rstrip("0").rstrip(".")
    except (ValueError, TypeError):
        return clean_text(value)

def safe_filename(value):
    value = re.sub(r'[\\/*?:"<>|]+', "_", clean_text(value))
    value = re.sub(r"\s+", "_", value).strip("_")
    return value[:80] or "student"

def make_pdf(records, subjects, max_marks, school_name, exam_title, session,
             class_name, section, logo_bytes, header_lines, footer_text,
             output_bytes, include_signatures=True):
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name="SchoolTitle", parent=styles["Title"], fontName="Helvetica-Bold",
        fontSize=17, leading=20, alignment=TA_CENTER, textColor=colors.HexColor("#17365D"),
        spaceAfter=3
    ))
    styles.add(ParagraphStyle(
        name="ExamTitle", parent=styles["Normal"], fontName="Helvetica-Bold",
        fontSize=11, leading=14, alignment=TA_CENTER, textColor=colors.HexColor("#315A85")
    ))
    styles.add(ParagraphStyle(
        name="SmallCenter", parent=styles["Normal"], fontSize=8, leading=10,
        alignment=TA_CENTER, textColor=colors.HexColor("#555555")
    ))
    styles.add(ParagraphStyle(
        name="Section", parent=styles["Heading2"], fontSize=10, leading=12,
        textColor=colors.HexColor("#17365D"), spaceBefore=5, spaceAfter=5
    ))

    doc = SimpleDocTemplate(
        output_bytes, pagesize=A4,
        rightMargin=15*mm, leftMargin=15*mm,
        topMargin=12*mm, bottomMargin=13*mm
    )
    story = []

    for index, rec in enumerate(records):
        top_cells = []
        if logo_bytes:
            try:
                logo = Image(io.BytesIO(logo_bytes), width=23*mm, height=23*mm)
                logo.hAlign = "CENTER"
                top_cells.append(logo)
            except Exception:
                top_cells.append(Paragraph("", styles["Normal"]))
        else:
            top_cells.append(Paragraph("", styles["Normal"]))

        heading_parts = [Paragraph(school_name, styles["SchoolTitle"])]
        if exam_title:
            heading_parts.append(Paragraph(exam_title, styles["ExamTitle"]))
        if session:
            heading_parts.append(Paragraph(f"Academic Session: {session}", styles["SmallCenter"]))
        for line in header_lines:
            if line.strip():
                heading_parts.append(Paragraph(line.strip(), styles["SmallCenter"]))
        heading_table = Table([[heading_parts[0]], [heading_parts[1] if len(heading_parts) > 1 else ""]], colWidths=[145*mm])
        heading_table.setStyle(TableStyle([
            ("ALIGN", (0,0), (-1,-1), "CENTER"),
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("LEFTPADDING", (0,0), (-1,-1), 0),
            ("RIGHTPADDING", (0,0), (-1,-1), 0),
            ("TOPPADDING", (0,0), (-1,-1), 0),
            ("BOTTOMPADDING", (0,0), (-1,-1), 1),
        ]))
        header = Table([[top_cells[0], heading_table]], colWidths=[27*mm, 145*mm])
        header.setStyle(TableStyle([
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("ALIGN", (0,0), (0,0), "CENTER"),
            ("LEFTPADDING", (0,0), (-1,-1), 0),
            ("RIGHTPADDING", (0,0), (-1,-1), 2),
            ("TOPPADDING", (0,0), (-1,-1), 0),
            ("BOTTOMPADDING", (0,0), (-1,-1), 4),
        ]))
        story.append(header)
        # Additional configurable header lines
        for line in header_lines:
            if line.strip():
                story.append(Paragraph(line.strip(), styles["SmallCenter"]))
        story.append(Spacer(1, 5*mm))

        student_info = [
            ["Student Name", clean_text(rec.get("student_name")), "Student Code / Roll No.", clean_text(rec.get("student_code"))],
            ["Class", class_name, "Section", section],
        ]
        info_table = Table(student_info, colWidths=[31*mm, 55*mm, 36*mm, 50*mm], rowHeights=[9*mm, 9*mm])
        info_table.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (0,-1), colors.HexColor("#E8EEF5")),
            ("BACKGROUND", (2,0), (2,-1), colors.HexColor("#E8EEF5")),
            ("TEXTCOLOR", (0,0), (0,-1), colors.HexColor("#17365D")),
            ("TEXTCOLOR", (2,0), (2,-1), colors.HexColor("#17365D")),
            ("FONTNAME", (0,0), (-1,-1), "Helvetica"),
            ("FONTNAME", (0,0), (0,-1), "Helvetica-Bold"),
            ("FONTNAME", (2,0), (2,-1), "Helvetica-Bold"),
            ("FONTSIZE", (0,0), (-1,-1), 8.5),
            ("GRID", (0,0), (-1,-1), 0.5, colors.HexColor("#AAB7C4")),
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("LEFTPADDING", (0,0), (-1,-1), 6),
        ]))
        story.append(info_table)
        story.append(Paragraph("Subject-wise Performance", styles["Section"]))

        marks_data = [["Subject", "Maximum Marks", "Obtained Marks", "Status"]]
        for subject in subjects:
            obtained = rec.get(subject)
            status = "Absent" if norm(obtained) in ("absent", "abs", "a") else ""
            marks_data.append([
                subject,
                format_number(max_marks.get(subject)),
                format_number(obtained) if not status else "—",
                status
            ])
        marks_table = Table(marks_data, colWidths=[76*mm, 31*mm, 34*mm, 31*mm], repeatRows=1)
        marks_table.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (-1,0), colors.HexColor("#315A85")),
            ("TEXTCOLOR", (0,0), (-1,0), colors.white),
            ("FONTNAME", (0,0), (-1,0), "Helvetica-Bold"),
            ("FONTNAME", (0,1), (-1,-1), "Helvetica"),
            ("FONTSIZE", (0,0), (-1,-1), 8.5),
            ("ALIGN", (1,0), (-1,-1), "CENTER"),
            ("GRID", (0,0), (-1,-1), 0.45, colors.HexColor("#AAB7C4")),
            ("ROWBACKGROUNDS", (0,1), (-1,-1), [colors.white, colors.HexColor("#F4F7FA")]),
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("TOPPADDING", (0,0), (-1,-1), 5),
            ("BOTTOMPADDING", (0,0), (-1,-1), 5),
        ]))
        story.append(marks_table)
        story.append(Spacer(1, 5*mm))

        summary_data = [
            ["Total Marks", format_number(rec.get("total_marks")), "Percentage", format_number(rec.get("percentage")) + ("%" if clean_text(rec.get("percentage")) else "")],
            ["Grade", clean_text(rec.get("grade")), "Attendance", format_number(rec.get("attendance"))],
        ]
        summary = Table(summary_data, colWidths=[31*mm, 55*mm, 36*mm, 50*mm], rowHeights=[10*mm, 10*mm])
        summary.setStyle(TableStyle([
            ("BACKGROUND", (0,0), (0,-1), colors.HexColor("#E8EEF5")),
            ("BACKGROUND", (2,0), (2,-1), colors.HexColor("#E8EEF5")),
            ("TEXTCOLOR", (0,0), (0,-1), colors.HexColor("#17365D")),
            ("TEXTCOLOR", (2,0), (2,-1), colors.HexColor("#17365D")),
            ("FONTNAME", (0,0), (0,-1), "Helvetica-Bold"),
            ("FONTNAME", (2,0), (2,-1), "Helvetica-Bold"),
            ("FONTNAME", (1,0), (1,-1), "Helvetica-Bold"),
            ("FONTNAME", (3,0), (3,-1), "Helvetica-Bold"),
            ("FONTSIZE", (0,0), (-1,-1), 9),
            ("GRID", (0,0), (-1,-1), 0.5, colors.HexColor("#AAB7C4")),
            ("VALIGN", (0,0), (-1,-1), "MIDDLE"),
            ("LEFTPADDING", (0,0), (-1,-1), 6),
        ]))
        story.append(summary)
        story.append(Spacer(1, 14*mm))

        if include_signatures:
            sig = Table(
                [["________________________", "________________________", "________________________"],
                 ["Class Teacher", "Parent / Guardian", "Principal"]],
                colWidths=[57*mm, 57*mm, 57*mm],
            )
            sig.setStyle(TableStyle([
                ("ALIGN", (0,0), (-1,-1), "CENTER"),
                ("FONTNAME", (0,0), (-1,-1), "Helvetica"),
                ("FONTSIZE", (0,0), (-1,-1), 8),
                ("TEXTCOLOR", (0,0), (-1,-1), colors.HexColor("#444444")),
                ("TOPPADDING", (0,0), (-1,-1), 3),
            ]))
            story.append(sig)

        if footer_text.strip():
            story.append(Spacer(1, 7*mm))
            story.append(Paragraph(footer_text.strip(), styles["SmallCenter"]))

        if index < len(records) - 1:
            story.append(PageBreak())

    doc.build(story)
    return output_bytes

uploaded = st.file_uploader("Upload Excel workbook (.xlsx or .xls)", type=["xlsx", "xls"])
if uploaded:
    try:
        xls = pd.ExcelFile(uploaded)
        sheet = st.selectbox("Choose worksheet", xls.sheet_names)
        raw = pd.read_excel(uploaded, sheet_name=sheet, header=None, dtype=object)
        st.subheader("Excel layout")
        st.caption("Your screenshot appears to use a two-row heading (subject name + Theory) and student records beginning below a Max Marks row. The defaults below match that layout; adjust them for other classes.")
        c1, c2, c3 = st.columns(3)
        with c1:
            header_row = st.number_input("Main header row (Excel row)", min_value=1, max_value=max(1, len(raw)), value=min(4, len(raw)), step=1)
        with c2:
            sub_header = st.number_input("Sub-header row (0 = none)", min_value=0, max_value=max(0, len(raw)), value=min(5, len(raw)), step=1)
        with c3:
            data_start = st.number_input("First student row (Excel row)", min_value=1, max_value=max(1, len(raw)), value=min(7, len(raw)), step=1)

        max_row = st.number_input("Maximum-marks row (0 = none)", min_value=0, max_value=max(0, len(raw)), value=min(6, len(raw)), step=1)
        headers = build_headers(raw, int(header_row), int(sub_header) if sub_header else None)
        st.dataframe(raw.head(min(12, len(raw))), use_container_width=True, hide_index=True)

        # Guess important columns and allow manual correction.
        name_guess = guess_column(headers, ["student name", "name"], 2)
        code_guess = guess_column(headers, ["st code", "student code", "roll no", "roll number"], 1)
        total_guess = guess_column(headers, ["total"], max(0, len(headers)-4))
        pct_guess = guess_column(headers, ["percentage", "percent"], max(0, len(headers)-3))
        grade_guess = guess_column(headers, ["grade"], max(0, len(headers)-2))
        attendance_guess = guess_column(headers, ["attendance", "attend"], max(0, len(headers)-1))

        st.subheader("Map your columns")
        opts = {f"{i+1}: {h}": i for i, h in enumerate(headers)}
        labels = list(opts.keys())
        def select_col(label, guess):
            default_label = labels[min(max(guess, 0), len(labels)-1)]
            chosen = st.selectbox(label, labels, index=labels.index(default_label), key=label)
            return opts[chosen]

        m1, m2, m3 = st.columns(3)
        with m1:
            name_col = select_col("Student name column", name_guess)
            code_col = select_col("Student code / roll number column", code_guess)
        with m2:
            total_col = select_col("Total marks column", total_guess)
            pct_col = select_col("Percentage column", pct_guess)
        with m3:
            grade_col = select_col("Grade column", grade_guess)
            attendance_col = select_col("Attendance column", attendance_guess)

        identity_cols = {name_col, code_col, total_col, pct_col, grade_col, attendance_col}
        # Subject columns are columns between student name and total by default.
        auto_subjects = [i for i in range(min(name_col, total_col)+1, max(name_col, total_col)) if i not in identity_cols]
        subject_candidates = [f"{i+1}: {headers[i]}" for i in auto_subjects]
        subject_choices = st.multiselect(
            "Subject mark columns (select all subjects; deselect non-subject columns)",
            [f"{i+1}: {headers[i]}" for i in range(len(headers)) if i not in {name_col, code_col, total_col, pct_col, grade_col, attendance_col}],
            default=subject_candidates
        )
        subject_cols = [int(x.split(":", 1)[0]) - 1 for x in subject_choices]
        subjects = [headers[i] for i in subject_cols]

        logo = st.file_uploader("Upload school logo (optional)", type=["png", "jpg", "jpeg"])
        logo_bytes = logo.getvalue() if logo else None

        st.subheader("Result card customization")
        a, b = st.columns(2)
        with a:
            school_name = st.text_input("School name", "YOUR SCHOOL NAME")
            exam_title = st.text_input("Examination title", "HALF YEARLY EXAMINATION 2026–2027")
            session = st.text_input("Academic session", "2026–2027")
            class_name = st.text_input("Class", "10")
            section = st.text_input("Section / Gender", "Girls")
        with b:
            header_text = st.text_area("Additional header lines (one per line)", "Master Sheet | Class: 10-Red | Teacher: Sir Ayaz Hussain")
            footer_text = st.text_input("Footer message (optional)", "Work hard, stay focused and keep learning.")
            include_signatures = st.checkbox("Include signature lines", value=True)

        max_marks = {}
        if max_row:
            for col, subject in zip(subject_cols, subjects):
                val = excel_cell(raw, int(max_row), col)
                max_marks[subject] = val

        # Create records from data_start through end, ignoring summary rows.
        records = []
        for r in range(int(data_start)-1, len(raw)):
            name = clean_text(raw.iat[r, name_col]) if name_col < raw.shape[1] else ""
            if not name:
                continue
            if norm(name) in {"max marks", "total marks", "average mark", "average marks", "grades", "summary"}:
                continue
            rec = {
                "student_name": name,
                "student_code": clean_text(raw.iat[r, code_col]) if code_col < raw.shape[1] else "",
                "total_marks": raw.iat[r, total_col] if total_col < raw.shape[1] else "",
                "percentage": raw.iat[r, pct_col] if pct_col < raw.shape[1] else "",
                "grade": raw.iat[r, grade_col] if grade_col < raw.shape[1] else "",
                "attendance": raw.iat[r, attendance_col] if attendance_col < raw.shape[1] else "",
            }
            for col, subject in zip(subject_cols, subjects):
                rec[subject] = raw.iat[r, col] if col < raw.shape[1] else ""
            # Reject obvious non-student summary lines.
            if any(term in norm(name) for term in ["average", "summary", "no of students"]):
                continue
            records.append(rec)

        st.subheader("Detected students")
        st.write(f"**{len(records)} student record(s)** detected.")
        if records:
            preview = pd.DataFrame([{
                "Student": x["student_name"],
                "Code": x["student_code"],
                "Total": format_number(x["total_marks"]),
                "Percentage": format_number(x["percentage"]),
                "Grade": clean_text(x["grade"])
            } for x in records])
            st.dataframe(preview, use_container_width=True, hide_index=True)
        else:
            st.warning("No student rows detected. Check the first student row and student-name column.")

        if st.button("Generate PDF result cards", type="primary", disabled=not records or not subjects):
            combined = io.BytesIO()
            make_pdf(
                records, subjects, max_marks, school_name, exam_title, session,
                class_name, section, logo_bytes,
                [x for x in header_text.splitlines() if x.strip()],
                footer_text, combined, include_signatures
            )
            st.success(f"Generated {len(records)} result card(s).")
            st.download_button(
                "⬇️ Download combined PDF",
                data=combined.getvalue(),
                file_name=f"{safe_filename(class_name)}_{safe_filename(section)}_all_result_cards.pdf",
                mime="application/pdf"
            )

            zip_buffer = io.BytesIO()
            with zipfile.ZipFile(zip_buffer, "w", zipfile.ZIP_DEFLATED) as zf:
                for i, rec in enumerate(records, start=1):
                    one = io.BytesIO()
                    make_pdf(
                        [rec], subjects, max_marks, school_name, exam_title, session,
                        class_name, section, logo_bytes,
                        [x for x in header_text.splitlines() if x.strip()],
                        footer_text, one, include_signatures
                    )
                    filename = f"{i:03d}_{safe_filename(rec['student_name'])}_{safe_filename(rec['student_code'])}.pdf"
                    zf.writestr(filename, one.getvalue())
            st.download_button(
                "⬇️ Download individual student PDFs (ZIP)",
                data=zip_buffer.getvalue(),
                file_name=f"{safe_filename(class_name)}_{safe_filename(section)}_individual_cards.zip",
                mime="application/zip"
            )
    except Exception as e:
        st.error(f"Could not read or process this workbook: {e}")
        st.exception(e)
else:
    st.info("Start by uploading an Excel workbook. You can use a separate workbook for each class or select different worksheets from one workbook.")
    st.markdown("""
    **Quick start for the sample layout in your screenshot**
    - Main header row: `4`
    - Sub-header row: `5`
    - Maximum-marks row: `6`
    - First student row: `7`
    - Subject columns: English through Science
    """)
