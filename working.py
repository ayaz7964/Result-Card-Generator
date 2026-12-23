import io
import re
import pandas as pd
import streamlit as st
from reportlab.lib import colors
from reportlab.lib.enums import TA_CENTER, TA_LEFT
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm
from reportlab.platypus import (
    SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle, Image, PageBreak
)

st.set_page_config(page_title="School Result Card Generator", page_icon="🎓", layout="wide")

st.title("🎓 School Result Card Generator")
st.caption("Upload an Excel result sheet, configure its layout, and generate a combined PDF with one result card per page.")


def clean_text(value):
    if value is None or pd.isna(value):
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
        if a and b and norm(a) != norm(b):
            label = f"{a} {b}"
        else:
            label = a or b or f"Column {c + 1}"
        headers.append(label)
    return headers


def format_subject_title(raw_header, suffix="II"):
    """Format Excel subject headers like 'English Theory' -> 'English Theory II'."""
    h = clean_text(raw_header)
    nh = norm(h)
    if nh == "studies theory" or nh == "pak studies theory":
        h = "Pakistan Studies Theory"
    if suffix and not h.endswith(suffix):
        return f"{h} {suffix}".strip()
    return h


def guess_column(headers, keywords, default=None):
    for i, h in enumerate(headers):
        nh = norm(h)
        if any(k in nh for k in keywords):
            return i
    return default if default is not None else 0


def format_marks_2dec(value):
    """Format marks with 2 decimal places (e.g., 75.00, 61.00) or preserve 'Absent'."""
    if value is None or pd.isna(value):
        return ""
    text = clean_text(value)
    if not text:
        return ""
    if norm(text) in ("absent", "abs", "a", "-"):
        return "Absent"
    try:
        x = float(text.replace("%", "").replace(",", ""))
        return f"{x:.2f}"
    except (ValueError, TypeError):
        return text


def format_percentage_2dec(value):
    """Format percentage like '78.24 %'."""
    if value is None or pd.isna(value):
        return ""
    text = clean_text(value)
    if not text:
        return ""
    try:
        # Handle Excel decimal percentages (e.g. 0.7824 -> 78.24) if <= 1 and no '%' sign
        has_pct = "%" in text
        x = float(text.replace("%", "").replace(",", ""))
        if not has_pct and 0 < x <= 1.0:
            x *= 100.0
        return f"{x:.2f} %"
    except (ValueError, TypeError):
        return text


def format_attendance(value):
    """Format attendance like '88 %'."""
    if value is None or pd.isna(value):
        return ""
    text = clean_text(value)
    if not text:
        return ""
    try:
        has_pct = "%" in text
        x = float(text.replace("%", "").replace(",", ""))
        if not has_pct and 0 < x <= 1.0:
            x *= 100.0
        if x.is_integer():
            return f"{int(x)} %"
        return f"{x:.2f} %"
    except (ValueError, TypeError):
        return text


def is_zero_or_empty(val):
    if val is None or pd.isna(val):
        return True
    s = clean_text(val)
    if not s:
        return True
    if norm(s) in ("absent", "abs", "a"):
        return False
    try:
        return float(s.replace(",", "")) == 0.0
    except ValueError:
        return False


def filter_student_subjects(rec, all_subjects):
    """
    Preserve exact Excel subject order.
    If both Biology and Computer Science exist in the sheet, include only the one
    the student is enrolled in (i.e. non-zero or 'Absent').
    """
    bio_subs = [s for s in all_subjects if "biology" in norm(s)]
    comp_subs = [s for s in all_subjects if "computer" in norm(s)]

    if not bio_subs or not comp_subs:
        return all_subjects

    has_bio = any(not is_zero_or_empty(rec.get(s)) for s in bio_subs)
    has_comp = any(not is_zero_or_empty(rec.get(s)) for s in comp_subs)

    if has_bio and not has_comp:
        return [s for s in all_subjects if s not in comp_subs]
    if has_comp and not has_bio:
        return [s for s in all_subjects if s not in bio_subs]
    # Fallback if both are 0 (e.g. absent in everything): default to Biology
    return [s for s in all_subjects if s not in comp_subs]


def extract_sheet_metadata(raw):
    """Try to auto-detect Campus, Class, Exam Title, and Class Average from the Excel sheet."""
    campus = "Thokar Niaz Baig"
    class_name = "10-Red"
    exam_title = "First Half Book Examination 2026-2027"
    class_avg = ""

    # Row 1: School & Campus
    row1 = " ".join(clean_text(x) for x in raw.iloc[0].tolist() if clean_text(x)) if len(raw) > 0 else ""
    if "thokar" in norm(row1):
        campus = "Thokar Niaz Baig"

    # Row 2: Master Sheet | Class: 10-Red | Half Book Test 1 (2026-2027) ...
    row2 = " ".join(clean_text(x) for x in raw.iloc[1].tolist() if clean_text(x)) if len(raw) > 1 else ""
    m_cls = re.search(r"Class:\s*([^|]+)", row2, re.IGNORECASE)
    if m_cls:
        class_name = m_cls.group(1).strip()

    # Look for Class Average (%) near bottom summary rows (row labeled 'Average Mark' with %)
    for r in range(len(raw) - 1, -1, -1):
        row_vals = [clean_text(x) for x in raw.iloc[r].tolist() if clean_text(x)]
        row_str = " ".join(row_vals).lower()
        if "average mark" in row_str and "%" in row_str:
            # Usually the overall percentage or average of percentages; check Total/Percentage column if present
            pcts = [v for v in row_vals if "%" in v]
            if pcts:
                # Calculate mean of subject average percentages if overall isn't in Total col
                nums = []
                for p in pcts:
                    try:
                        nums.append(float(p.replace("%", "").strip()))
                    except ValueError:
                        pass
                if nums:
                    class_avg = f"{sum(nums)/len(nums):.2f} %"
            break

    return campus, class_name, exam_title, class_avg


def make_pdf(
    records,
    subjects,
    subject_display_map,
    max_marks,
    school_name,
    exam_title,
    class_name,
    campus,
    class_average,
    logo_bytes,
    output_bytes,
):
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name="SchoolHeader",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=16,
        leading=20,
        alignment=TA_CENTER,
        textColor=colors.black,
    ))
    styles.add(ParagraphStyle(
        name="ExamSubHeader",
        parent=styles["Normal"],
        fontName="Helvetica",
        fontSize=11,
        leading=14,
        alignment=TA_CENTER,
        textColor=colors.black,
    ))
    styles.add(ParagraphStyle(
        name="MetaLeft",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=10,
        leading=13,
        alignment=TA_LEFT,
        textColor=colors.black,
    ))
    styles.add(ParagraphStyle(
        name="RemarksLabel",
        parent=styles["Normal"],
        fontName="Helvetica-Bold",
        fontSize=9.5,
        leading=12,
        alignment=TA_LEFT,
        textColor=colors.black,
    ))

    doc = SimpleDocTemplate(
        output_bytes,
        pagesize=A4,
        rightMargin=15 * mm,
        leftMargin=15 * mm,
        topMargin=14 * mm,
        bottomMargin=14 * mm,
    )
    story = []
    usable_width = 180 * mm  # A4 width (210mm) - 30mm margins

    for index, rec in enumerate(records):
        # 1. Top Header: Left Logo + Centered School Name & Exam Subtitle
        if logo_bytes:
            try:
                logo_cell = Image(io.BytesIO(logo_bytes), width=24 * mm, height=24 * mm)
                logo_cell.hAlign = "LEFT"
            except Exception:
                logo_cell = Paragraph("Logo", styles["Normal"])
        else:
            logo_cell = Paragraph("Logo", styles["Normal"])

        title_block = Table(
            [
                [Paragraph(school_name, styles["SchoolHeader"])],
                [Spacer(1, 2 * mm)],
                [Paragraph(exam_title, styles["ExamSubHeader"])],
            ],
            colWidths=[132 * mm],
        )
        title_block.setStyle(TableStyle([
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 0),
            ("RIGHTPADDING", (0, 0), (-1, -1), 0),
            ("TOPPADDING", (0, 0), (-1, -1), 0),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ]))

        header_table = Table(
            [[logo_cell, title_block, ""]],
            colWidths=[24 * mm, 132 * mm, 24 * mm],
        )
        header_table.setStyle(TableStyle([
            ("VALIGN", (0, 0), (0, 0), "TOP"),
            ("VALIGN", (1, 0), (1, 0), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 0),
            ("RIGHTPADDING", (0, 0), (-1, -1), 0),
            ("TOPPADDING", (0, 0), (-1, -1), 0),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 0),
        ]))
        story.append(header_table)
        story.append(Spacer(1, 8 * mm))

        # 2. Student Information Block (2x2 borderless layout matching reference)
        st_code = clean_text(rec.get("student_code"))
        st_name = clean_text(rec.get("student_name"))

        info_data = [
            [
                Paragraph(f"Student Number: {st_code}", styles["MetaLeft"]),
                Paragraph(f"Class: {class_name}", styles["MetaLeft"]),
            ],
            [
                Paragraph(f"Student Name: {st_name}", styles["MetaLeft"]),
                Paragraph(f"Campus: {campus}", styles["MetaLeft"]),
            ],
        ]
        info_table = Table(info_data, colWidths=[120 * mm, 60 * mm], rowHeights=[7 * mm, 7 * mm])
        info_table.setStyle(TableStyle([
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            ("LEFTPADDING", (0, 0), (-1, -1), 1),
            ("RIGHTPADDING", (0, 0), (-1, -1), 1),
            ("TOPPADDING", (0, 0), (-1, -1), 1),
            ("BOTTOMPADDING", (0, 0), (-1, -1), 1),
        ]))
        story.append(info_table)
        story.append(Spacer(1, 3 * mm))

        # 3. Main Subject & Summary Table (3 columns: 76mm, 44mm, 60mm = 180mm)
        student_subjects = filter_student_subjects(rec, subjects)

        table_rows = [["Subject Title", "Total Marks", "Marks Obtained"]]
        computed_max_total = 0.0
        for subj in student_subjects:
            disp_name = subject_display_map.get(subj, subj)
            m_max = max_marks.get(subj)
            try:
                computed_max_total += float(clean_text(m_max).replace(",", ""))
            except (ValueError, TypeError):
                pass
            table_rows.append([
                disp_name,
                format_marks_2dec(m_max),
                format_marks_2dec(rec.get(subj)),
            ])

        # Total Marks row (use computed sum of student's subjects if sheet total includes both Bio & Comp)
        sheet_total_max = rec.get("total_max_marks")
        final_max_total = format_marks_2dec(computed_max_total) if computed_max_total > 0 else format_marks_2dec(sheet_total_max)
        final_obt_total = format_marks_2dec(rec.get("total_marks"))

        total_row_idx = len(table_rows)
        table_rows.append(["Total Marks", final_max_total, final_obt_total])

        # Merged Summary Rows (col 1 and col 2 spanned)
        pct_row_idx = len(table_rows)
        table_rows.append(["Percentage", format_percentage_2dec(rec.get("percentage")), ""])

        grade_row_idx = len(table_rows)
        table_rows.append(["Grade", clean_text(rec.get("grade")), ""])

        avg_row_idx = len(table_rows)
        table_rows.append(["Class Average (%)", format_percentage_2dec(class_average), ""])

        att_row_idx = len(table_rows)
        table_rows.append(["Attendance Percentage", format_attendance(rec.get("attendance")), ""])

        row_heights = [8 * mm] + [6.8 * mm] * len(student_subjects) + [7.5 * mm] * 5

        marks_table = Table(
            table_rows,
            colWidths=[76 * mm, 44 * mm, 60 * mm],
            rowHeights=row_heights,
        )
        marks_table.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.75, colors.black),
            ("ALIGN", (0, 0), (-1, -1), "CENTER"),
            ("VALIGN", (0, 0), (-1, -1), "MIDDLE"),
            # Header row
            ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (-1, 0), 10),
            # Subject rows
            ("FONTNAME", (0, 1), (-1, total_row_idx - 1), "Helvetica"),
            ("FONTSIZE", (0, 1), (-1, total_row_idx - 1), 9.5),
            # Total Marks row
            ("FONTNAME", (0, total_row_idx), (-1, total_row_idx), "Helvetica-Bold"),
            ("FONTSIZE", (0, total_row_idx), (-1, total_row_idx), 10),
            # Summary rows (bold labels & values, spanned value cells)
            ("FONTNAME", (0, pct_row_idx), (-1, att_row_idx), "Helvetica-Bold"),
            ("FONTSIZE", (0, pct_row_idx), (-1, att_row_idx), 10),
            ("SPAN", (1, pct_row_idx), (2, pct_row_idx)),
            ("SPAN", (1, grade_row_idx), (2, grade_row_idx)),
            ("SPAN", (1, avg_row_idx), (2, avg_row_idx)),
            ("SPAN", (1, att_row_idx), (2, att_row_idx)),
        ]))
        story.append(marks_table)
        story.append(Spacer(1, 4 * mm))

        # 4. Remarks Box (Remarks header + Class Teacher box + Principal box)
        remarks_data = [
            ["Remarks"],
            [Paragraph("Class Teacher:", styles["RemarksLabel"])],
            [Paragraph("Principal:", styles["RemarksLabel"])],
        ]
        remarks_table = Table(
            remarks_data,
            colWidths=[usable_width],
            rowHeights=[6.5 * mm, 16 * mm, 18 * mm],
        )
        remarks_table.setStyle(TableStyle([
            ("GRID", (0, 0), (-1, -1), 0.75, colors.black),
            ("FONTNAME", (0, 0), (0, 0), "Helvetica-Bold"),
            ("FONTSIZE", (0, 0), (0, 0), 9.5),
            ("ALIGN", (0, 0), (0, 0), "CENTER"),
            ("VALIGN", (0, 0), (0, 0), "MIDDLE"),
            ("VALIGN", (0, 1), (0, -1), "TOP"),
            ("LEFTPADDING", (0, 1), (0, -1), 3),
            ("TOPPADDING", (0, 1), (0, -1), 3),
        ]))
        story.append(remarks_table)

        # Page break after each student so every card is on its own page
        if index < len(records) - 1:
            story.append(PageBreak())

    doc.build(story)
    return output_bytes


# --- Streamlit UI ---
uploaded = st.file_uploader("Upload Excel workbook (.xlsx or .xls)", type=["xlsx", "xls"])

if uploaded:
    try:
        xls = pd.ExcelFile(uploaded)
        sheet = st.selectbox("Choose worksheet", xls.sheet_names)
        raw = pd.read_excel(uploaded, sheet_name=sheet, header=None, dtype=object)

        st.subheader("1. Excel Row & Column Mapping")
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            header_row = st.number_input("Main header row", min_value=1, max_value=max(1, len(raw)), value=min(4, len(raw)), step=1)
        with c2:
            sub_header = st.number_input("Sub-header row (0 = none)", min_value=0, max_value=max(0, len(raw)), value=min(5, len(raw)), step=1)
        with c3:
            max_row = st.number_input("Max marks row (0 = none)", min_value=0, max_value=max(0, len(raw)), value=min(6, len(raw)), step=1)
        with c4:
            data_start = st.number_input("First student row", min_value=1, max_value=max(1, len(raw)), value=min(7, len(raw)), step=1)

        headers = build_headers(raw, int(header_row), int(sub_header) if sub_header else None)

        name_guess = guess_column(headers, ["student name", "name"], 2)
        code_guess = guess_column(headers, ["st code", "student code", "roll no", "student number"], 1)
        total_guess = guess_column(headers, ["total"], max(0, len(headers) - 4))
        pct_guess = guess_column(headers, ["%", "percentage", "percent"], max(0, len(headers) - 3))
        grade_guess = guess_column(headers, ["grade"], max(0, len(headers) - 2))
        attendance_guess = guess_column(headers, ["attendance", "attend"], max(0, len(headers) - 1))

        opts = {f"{i+1}: {h}": i for i, h in enumerate(headers)}
        labels = list(opts.keys())

        def select_col(label, guess):
            default_label = labels[min(max(guess, 0), len(labels) - 1)]
            chosen = st.selectbox(label, labels, index=labels.index(default_label), key=label)
            return opts[chosen]

        m1, m2, m3 = st.columns(3)
        with m1:
            code_col = select_col("Student Number / Code column", code_guess)
            name_col = select_col("Student Name column", name_guess)
        with m2:
            total_col = select_col("Total Marks column", total_guess)
            pct_col = select_col("Percentage (%) column", pct_guess)
        with m3:
            grade_col = select_col("Grade column", grade_guess)
            attendance_col = select_col("Attendance column", attendance_guess)

        identity_cols = {name_col, code_col, total_col, pct_col, grade_col, attendance_col}
        auto_subjects = [i for i in range(min(name_col, total_col) + 1, max(name_col, total_col)) if i not in identity_cols]
        subject_candidates = [f"{i+1}: {headers[i]}" for i in auto_subjects]

        subject_choices = st.multiselect(
            "Subject columns (kept in exact Excel order; Biology/Computer Science are automatically filtered per student)",
            [f"{i+1}: {headers[i]}" for i in range(len(headers)) if i not in identity_cols],
            default=subject_candidates,
        )
        # Preserve exact Excel column order regardless of selection order
        subject_cols = sorted([int(x.split(":", 1)[0]) - 1 for x in subject_choices])
        subjects = [headers[i] for i in subject_cols]

        st.subheader("2. School Logo & Card Details")
        detected_campus, detected_class, detected_exam, detected_avg = extract_sheet_metadata(raw)

        a, b = st.columns(2)
        with a:
            logo = st.file_uploader("Upload School Logo (PNG / JPG)", type=["png", "jpg", "jpeg"])
            logo_bytes = logo.getvalue() if logo else None
            school_name = st.text_input("School Name", "THE PUNJAB SCHOOL")
            exam_title = st.text_input("Exam Title", detected_exam)
        with b:
            class_name = st.text_input("Class", detected_class)
            campus = st.text_input("Campus", detected_campus)
            class_average = st.text_input("Class Average (%)", detected_avg or "71.20 %")
            title_suffix = st.text_input("Subject Title Suffix (e.g., II or leave blank)", "II")

        subject_display_map = {s: format_subject_title(s, title_suffix) for s in subjects}

        max_marks = {}
        if max_row:
            for col, subject in zip(subject_cols, subjects):
                max_marks[subject] = excel_cell(raw, int(max_row), col)
        sheet_total_max = excel_cell(raw, int(max_row), total_col) if max_row else ""

        # Parse student records
        records = []
        for r in range(int(data_start) - 1, len(raw)):
            name = clean_text(raw.iat[r, name_col]) if name_col < raw.shape[1] else ""
            if not name:
                continue
            if norm(name) in {"max marks", "total marks", "average mark", "average marks", "grades", "summary"}:
                continue
            if any(term in norm(name) for term in ["average", "summary", "no of students"]):
                continue

            rec = {
                "student_code": clean_text(raw.iat[r, code_col]) if code_col < raw.shape[1] else "",
                "student_name": name,
                "total_max_marks": sheet_total_max,
                "total_marks": raw.iat[r, total_col] if total_col < raw.shape[1] else "",
                "percentage": raw.iat[r, pct_col] if pct_col < raw.shape[1] else "",
                "grade": raw.iat[r, grade_col] if grade_col < raw.shape[1] else "",
                "attendance": raw.iat[r, attendance_col] if attendance_col < raw.shape[1] else "",
            }
            for col, subject in zip(subject_cols, subjects):
                rec[subject] = raw.iat[r, col] if col < raw.shape[1] else ""
            records.append(rec)

        st.subheader("3. Preview & Generate")
        st.write(f"**{len(records)} student record(s)** detected.")
        if records:
            preview_rows = []
            for x in records:
                stu_subs = filter_student_subjects(x, subjects)
                elective = "Biology" if any("biology" in norm(s) for s in stu_subs) else (
                    "Computer Science" if any("computer" in norm(s) for s in stu_subs) else "Standard"
                )
                preview_rows.append({
                    "Student Number": x["student_code"],
                    "Student Name": x["student_name"],
                    "Elective Group": elective,
                    "Total Marks": format_marks_2dec(x["total_marks"]),
                    "Percentage": format_percentage_2dec(x["percentage"]),
                    "Grade": clean_text(x["grade"]),
                    "Attendance": format_attendance(x["attendance"]),
                })
            st.dataframe(pd.DataFrame(preview_rows), use_container_width=True, hide_index=True)

        if st.button("Generate Combined PDF Result Cards", type="primary", disabled=not records or not subjects):
            combined_pdf = io.BytesIO()
            make_pdf(
                records=records,
                subjects=subjects,
                subject_display_map=subject_display_map,
                max_marks=max_marks,
                school_name=school_name,
                exam_title=exam_title,
                class_name=class_name,
                campus=campus,
                class_average=class_average,
                logo_bytes=logo_bytes,
                output_bytes=combined_pdf,
            )
            safe_cls = re.sub(r"[^A-Za-z0-9_-]+", "_", class_name).strip("_") or "Class"
            st.success(f"Generated {len(records)} result cards in a single PDF (1 student per page).")
            st.download_button(
                "⬇️ Download All Result Cards (Single PDF)",
                data=combined_pdf.getvalue(),
                file_name=f"{safe_cls}_Result_Cards.pdf",
                mime="application/pdf",
            )

    except Exception as e:
        st.error(f"Could not process workbook: {e}")
        st.exception(e)
else:
    st.info("Upload your Excel master sheet (.xlsx or .xls) to generate the result cards.")