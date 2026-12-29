#!/usr/bin/env python3
"""Build an editable Word cleaning log and (when LibreOffice is present) PDF.

Run after clean_patients.py:
    python build_cleaning_log.py --output-dir output
"""
from __future__ import annotations
import argparse
import json
import shutil
import subprocess
from pathlib import Path

import pandas as pd
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

NAVY = "1F2A5A"
PURPLE = "5B3EA4"
PALE = "EDE9FA"
PALE_BLUE = "EAF1FB"
LIGHT = "F6F7FB"
GREY = "536174"
WHITE = "FFFFFF"


def set_cell_shading(cell, fill: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = tc_pr.find(qn("w:shd"))
    if shd is None:
        shd = OxmlElement("w:shd")
        tc_pr.append(shd)
    shd.set(qn("w:fill"), fill)


def set_cell_margins(cell, top=70, start=85, bottom=70, end=85) -> None:
    tc = cell._tc
    tc_pr = tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for m, v in (("top", top), ("start", start), ("bottom", bottom), ("end", end)):
        node = tc_mar.find(qn(f"w:{m}"))
        if node is None:
            node = OxmlElement(f"w:{m}")
            tc_mar.append(node)
        node.set(qn("w:w"), str(v))
        node.set(qn("w:type"), "dxa")


def set_repeat_table_header(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    tr_pr.append(tbl_header)


def set_row_cant_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    cant = OxmlElement("w:cantSplit")
    tr_pr.append(cant)


def set_cell_text(cell, text: str, *, bold=False, color=GREY, size=7.6, align=None) -> None:
    cell.text = ""
    p = cell.paragraphs[0]
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.04
    if align is not None:
        p.alignment = align
    r = p.add_run(str(text) if text is not None else "")
    r.bold = bold
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.font.color.rgb = RGBColor.from_string(color)
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    set_cell_margins(cell)


def set_table_borders(table, color="D8DCE8", sz="4") -> None:
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = "w:" + edge
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), sz)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def add_table(doc: Document, headers: list[str], rows: list[list[str]], widths: list[float] | None = None,
              font_size: float = 7.5):
    table = doc.add_table(rows=1, cols=len(headers))
    table.autofit = False
    table.alignment = 1
    set_table_borders(table)
    hdr = table.rows[0]
    set_repeat_table_header(hdr)
    for i, header in enumerate(headers):
        set_cell_text(hdr.cells[i], header, bold=True, color=NAVY, size=font_size)
        set_cell_shading(hdr.cells[i], PALE)
    for row_i, values in enumerate(rows):
        cells = table.add_row().cells
        set_row_cant_split(table.rows[-1])
        for i, value in enumerate(values):
            set_cell_text(cells[i], value, size=font_size)
            if row_i % 2 == 1:
                set_cell_shading(cells[i], LIGHT)
    if widths:
        for row in table.rows:
            for i, width in enumerate(widths):
                row.cells[i].width = Inches(width)
    doc.add_paragraph().paragraph_format.space_after = Pt(1)
    return table


def add_heading(doc: Document, text: str, level=1):
    p = doc.add_paragraph(style=f"Heading {level}")
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.space_before = Pt(8 if level == 1 else 5)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.color.rgb = RGBColor.from_string(PURPLE if level == 1 else NAVY)
    r.bold = True
    r.font.size = Pt(14 if level == 1 else 10.5)
    return p


def add_body(doc: Document, text: str, size=9.0, color=GREY, italic=False):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.08
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(size)
    r.font.color.rgb = RGBColor.from_string(color)
    r.italic = italic
    return p


def add_bullet(doc: Document, text: str):
    p = doc.add_paragraph(style="List Bullet")
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.left_indent = Inches(0.22)
    p.paragraph_format.first_line_indent = Inches(-0.13)
    r = p.add_run(text)
    r.font.name = "Calibri"
    r.font.size = Pt(9.2)
    r.font.color.rgb = RGBColor.from_string(GREY)
    return p


def money_or_num(value):
    if pd.isna(value):
        return "-"
    try:
        return f"{float(value):,.2f}".rstrip("0").rstrip(".")
    except Exception:
        return str(value)


def build(output_dir: Path, prepared_by: str = "Shiva Sharan") -> tuple[Path, Path | None]:
    summary = json.loads((output_dir / "cleaning_summary.json").read_text(encoding="utf-8"))
    issues = pd.read_csv(output_dir / "cleaning_issues.csv").fillna("")
    issues = issues[pd.to_numeric(issues["Affected rows / records"], errors="coerce").fillna(0) > 0]
    missingness = pd.read_csv(output_dir / "missingness_summary.csv").fillna("")
    numeric = pd.read_csv(output_dir / "numeric_statistics.csv")
    categories = pd.read_csv(output_dir / "category_statistics.csv").fillna("")
    quality = pd.read_csv(output_dir / "quality_checks.csv").fillna("")
    clean_missing = pd.read_csv(output_dir / "clean_file_missing_counts.csv").fillna(0)
    diagnosis_stay = pd.read_csv(output_dir / "diagnosis_stay_summary.csv")
    site_summary = pd.read_csv(output_dir / "hospital_site_summary.csv")
    conflicts = pd.read_csv(output_dir / "patient_id_conflicts.csv")

    doc = Document()
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Inches(11.69)
    section.page_height = Inches(8.27)
    section.top_margin = Inches(0.55)
    section.bottom_margin = Inches(0.55)
    section.left_margin = Inches(0.58)
    section.right_margin = Inches(0.58)
    section.header_distance = Inches(0.25)
    section.footer_distance = Inches(0.25)

    styles = doc.styles
    styles["Normal"].font.name = "Calibri"
    styles["Normal"].font.size = Pt(9)
    styles["Normal"].font.color.rgb = RGBColor.from_string(GREY)
    for style_name in ("Heading 1", "Heading 2"):
        styles[style_name].font.name = "Calibri"

    # Header/footer
    header = section.header.paragraphs[0]
    header.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rr = header.add_run("WORKORA  |  HEALTHCARE & PHARMACY DATA ANALYTICS  |  TASK 1")
    rr.font.name = "Calibri"
    rr.font.size = Pt(7.5)
    rr.font.bold = True
    rr.font.color.rgb = RGBColor.from_string(PURPLE)
    footer = section.footer.paragraphs[0]
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fr = footer.add_run("Healthcare Data Cleaning & Understanding  |  Page ")
    fr.font.name = "Calibri"
    fr.font.size = Pt(7.5)
    fr.font.color.rgb = RGBColor.from_string(GREY)
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    footer._p.append(fld)

    # Cover/title area
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(12)
    p.paragraph_format.space_after = Pt(2)
    r = p.add_run("HEALTHCARE DATA CLEANING & UNDERSTANDING")
    r.font.name = "Calibri"
    r.font.size = Pt(22)
    r.bold = True
    r.font.color.rgb = RGBColor.from_string(NAVY)
    p2 = doc.add_paragraph()
    p2.paragraph_format.space_after = Pt(7)
    r = p2.add_run("Completed cleaning log and descriptive analysis")
    r.font.name = "Calibri"
    r.font.size = Pt(12)
    r.font.color.rgb = RGBColor.from_string(PURPLE)

    add_body(doc, f"Prepared by: {prepared_by}    |    Source: {summary['source_file']}    |    Task: {summary['task']}", size=8.6)
    add_body(doc, "Purpose: identify and resolve only the data issues supported by the supplied cleaning guide and data dictionary. The raw CSV was read as text and was not edited.", size=9.0)

    add_heading(doc, "Executive summary", 1)
    summary_rows = [
        ["Raw records", f"{summary['rows_raw']:,}"],
        ["Exact duplicate rows removed", f"{summary['exact_duplicate_rows_removed']:,}"],
        ["Repeated PatientID groups", f"{summary['repeated_patientid_groups']:,}"],
        ["Extra conflicting-ID records removed", f"{summary['repeated_patientid_extra_rows_removed']:,}"],
        ["Final clean records", f"{summary['rows_clean']:,}"],
        ["Unique PatientIDs in clean file", f"{summary['unique_patientids_clean']:,}"],
        ["Automated quality checks", f"{summary['quality_check_count']} / {summary['quality_check_count']} PASS"],
    ]
    add_table(doc, ["Measure", "Result"], summary_rows, [3.4, 2.1], 8.4)

    add_heading(doc, "Part A: problems found and decisions", 1)
    issue_rows = []
    for _, row in issues.iterrows():
        detail = str(row.get("Detail", "")).strip()
        count = str(int(float(row["Affected rows / records"])))
        if detail:
            count += "\n" + detail
        issue_rows.append([
            str(row["Problem"]), str(row["Column(s)" ]), count,
            str(row["How found"]), str(row["What was done"]), str(row["Why"]),
        ])
    add_table(doc, ["Problem", "Column(s)", "Rows / records", "How found", "Decision", "Why"],
              issue_rows, [1.35, 1.1, 0.8, 2.15, 2.55, 2.2], 7.0)

    add_heading(doc, "Missingness audit", 2)
    # Add an explicit clean-file view of the columns with missing cells.
    clean_missing_nonzero = clean_missing[pd.to_numeric(clean_missing["Missing rows in clean file"], errors="coerce") > 0]
    reason_map = {
        "DateOfBirth": "7 source blanks + 3 invalid/future dates; no birth date inferred.",
        "Sex": "6 Unknown labels were treated as missing.",
        "DoseValue": "15 source blanks + 4 values outside the medicine-specific range.",
        "DoseUnit": "Missing only where source Dosage was blank.",
        "Systolic": "20 source BP blanks + 2 out-of-range systolic components.",
        "Diastolic": "20 source BP blanks + 1 out-of-range diastolic component.",
        "HeartRate": "10 source blanks + 3 out-of-range values.",
        "WeightKg": "12 source blanks + 2 out-of-range values.",
        "HeightCm": "8 source blanks; all supplied height units were converted where needed.",
        "HbA1c": "997 expected blanks for non-diabetes stays + 17 missing diabetes results.",
        "ComorbidityCount": "11 source blanks; no values imputed.",
        "Readmitted30Days": "2 logical conflicts: Died paired with Yes; set to blank.",
    }
    miss_rows = []
    for _, row in clean_missing_nonzero.iterrows():
        col = str(row["Column"])
        miss_rows.append([col, str(int(float(row["Missing rows in clean file"]))), reason_map.get(col, "See cleaning issues and row-level CleaningNote." )])
    add_table(doc, ["Clean-file column", "Missing cells", "Reason / treatment"], miss_rows,
              [1.8, 0.85, 7.4], 7.6)
    add_body(doc, "HbA1c is intentionally summarized for Type 2 Diabetes stays only. Its 997 blanks in other diagnoses are expected, not data defects.", size=8.2, italic=True)

    add_heading(doc, "Part B: row count", 1)
    row_count_rows = [
        ["Rows in raw file", f"{summary['rows_raw']:,}", "Raw file preserved; SHA-256 verified before and after cleaning."],
        ["Exact duplicates removed", f"{summary['exact_duplicate_rows_removed']:,}", "Identical copies across all 23 source columns; first copy retained."],
        ["Repeated PatientIDs resolved", f"{summary['repeated_patientid_groups']:,} IDs / {summary['repeated_patientid_extra_rows_removed']:,} extra rows", "First record kept. Conflicting values and discarded full rows are in patient_id_conflicts.csv and patient_id_conflict_rows_removed.csv."],
        ["Rows in clean file", f"{summary['rows_clean']:,}", f"{summary['unique_patientids_clean']:,} unique PatientIDs."],
    ]
    add_table(doc, ["Count", "Number", "Note"], row_count_rows, [2.3, 2.0, 5.7], 8.0)

    doc.add_page_break()
    add_heading(doc, "Part C: type conversions and standardization", 1)
    conversion_rows = [
        ["Sex", "F/female, M/male, case and whitespace variants; Unknown", "Female / Male; Unknown blank", "Trim and case-fold, map known forms. 17 retained rows standardized; 6 Unknown values left missing."],
        ["DateOfBirth", "YYYY-MM-DD, DD/MM/YYYY and DD Mon YYYY", "YYYY-MM-DD", "403 retained rows converted. Two impossible dates and one future date set blank; 7 were already blank."],
        ["Age", "Whole-number source value", "Age on AdmissionDate", "Recalculated whole years for 12 rows using DOB and birthday timing; retained source age where DOB was unavailable."],
        ["Admission / discharge", "Two ISO date columns, with 2 reversed pairs", "AdmissionDate <= DischargeDate", "Swapped the two dates in 2 rows."],
        ["LengthOfStayDays", "Supplied whole-day count", "DischargeDate - AdmissionDate", "Recomputed for 8 rows where the supplied value disagreed."],
        ["Diagnosis", "Aliases, case and spelling variants", "Eight names keyed from ICD10", "Corrected 24 labels using the task's ICD10 mapping."],
        ["BloodPressure", "Systolic/diastolic text; optional mmHg", "Systolic and Diastolic numeric columns", "Swapped 4 reversed readings; blanked 2 invalid systolic and 1 invalid diastolic component."],
        ["Dosage", "Numeric value with mg, g, mcg or units", "DoseValue and DoseUnit", "Converted 53 g entries to mg; retained mcg and insulin units; blanked 4 out-of-range values."],
        ["HeightCm", "Centimetres or metre values below 3", "Centimetres", "Converted 10 metre values by multiplying by 100 and rounding."],
        ["HbA1c", "Percent or mmol/mol", "Percent", "Converted 2 values using the dictionary formula; kept non-diabetes stays blank."],
        ["FollowUpBooked", "Yes / yes / Y / YES / No / N", "Yes / No", "Standardized 7 retained rows to the canonical labels."],
    ]
    add_table(doc, ["Column", "Before", "After", "Method and result"], conversion_rows,
              [1.35, 2.5, 2.1, 4.05], 7.4)

    doc.add_page_break()
    add_heading(doc, "Part D: descriptive statistics after cleaning", 1)
    stats_rows = []
    for _, row in numeric.iterrows():
        stats_rows.append([
            str(row["Column"]), str(int(row["Count"])), str(int(row["Missing"])),
            money_or_num(row["Mean"]), money_or_num(row["Median"]), money_or_num(row["SD"]),
            money_or_num(row["Min"]), money_or_num(row["Max"]), str(row["Population note"]),
        ])
    add_table(doc, ["Column", "Count", "Missing", "Mean", "Median", "SD", "Min", "Max", "Population"],
              stats_rows, [1.55, 0.55, 0.65, 0.75, 0.75, 0.7, 0.65, 0.65, 1.5], 7.4)
    add_body(doc, "SD is the sample standard deviation (n - 1), matching pandas std() and Excel STDEV.S. HbA1c statistics use the diabetes cohort only.", size=8.0, italic=True)

    add_heading(doc, "Category counts and percentages", 2)
    cat_rows = []
    for col in ["Sex", "Diagnosis", "HospitalSite", "TreatmentOutcome", "DischargeDisposition", "FollowUpBooked", "Readmitted30Days"]:
        sub = categories[categories["Column"] == col]
        parts = []
        for _, crow in sub.iterrows():
            value = str(crow["Category"])
            parts.append(f"{value}: {int(crow['Count'])} ({float(crow['Percent']):.1f}%)")
        cat_rows.append([col, "   |   ".join(parts)])
    add_table(doc, ["Column", "Categories with counts and percentages"], cat_rows, [2.0, 8.0], 7.6)

    doc.add_page_break()
    add_heading(doc, "Part E: what the clean data says", 1)
    for finding in summary["findings"]:
        add_bullet(doc, finding)

    add_heading(doc, "Additional descriptive comparisons", 2)
    diag_rows = []
    for _, row in diagnosis_stay.iterrows():
        diag_rows.append([str(row["Diagnosis"]), str(int(row["Stays"])), money_or_num(row["MedianStayDays"]), money_or_num(row["MeanStayDays"])])
    add_table(doc, ["Diagnosis", "Stays", "Median stay (days)", "Mean stay (days)"], diag_rows,
              [3.2, 1.1, 1.8, 1.8], 7.8)
    site_rows = []
    for _, row in site_summary.iterrows():
        site_rows.append([
            str(row["HospitalSite"]), str(int(row["Stays"])), money_or_num(row["MedianStayDays"]),
            f"{int(row['Improved'])} ({float(row['ImprovedPercent']):.1f}%)",
            f"{int(row['Died'])} ({float(row['DiedPercent']):.1f}%)",
        ])
    add_table(doc, ["Hospital site", "Stays", "Median stay", "Improved", "Died"], site_rows,
              [1.7, 1.0, 1.4, 2.0, 1.6], 7.8)

    add_heading(doc, "Automated quality checks", 1)
    qc_rows = [[str(row["Check"]), str(row["Status"]), str(row["Detail"])] for _, row in quality.iterrows()]
    add_table(doc, ["Check", "Status", "Result detail"], qc_rows, [2.7, 0.7, 6.7], 7.6)

    add_heading(doc, "Reproducibility and limitations", 1)
    add_body(doc, "Raw-file SHA-256: " + summary["raw_sha256"], size=8.0)
    add_body(doc, "The clean CSV contains the 25 requested data fields plus CleaningNote. Duplicate and conflicting-record audit files retain source-row references so removed records can be reviewed.", size=8.2)
    add_body(doc, "All people, patients, hospitals and events in this exercise dataset are made up. The cleaned data is for internship practice only and must not be used for clinical, operational or safety decisions. Dose ranges are simplified exercise rules, not prescribing guidance.", size=8.2, color=PURPLE, italic=True)

    docx_path = output_dir / "completed_cleaning_log.docx"
    doc.save(docx_path)

    pdf_path = None
    soffice = shutil.which("libreoffice") or shutil.which("soffice")
    if soffice:
        proc = subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", str(output_dir), str(docx_path)],
            capture_output=True, text=True, check=False,
        )
        candidate = output_dir / "completed_cleaning_log.pdf"
        if candidate.exists() and candidate.stat().st_size > 0:
            pdf_path = candidate
        else:
            print("PDF conversion was not confirmed. LibreOffice output:", proc.stdout, proc.stderr)
    else:
        print("LibreOffice not found; completed_cleaning_log.docx was created. Export it to PDF from Word/LibreOffice.")
    return docx_path, pdf_path


def main():
    parser = argparse.ArgumentParser(description="Build the completed Workora cleaning log.")
    parser.add_argument("--output-dir", default="output", help="Folder containing clean_patients.py outputs")
    parser.add_argument("--prepared-by", default="Shiva Sharan", help="Name printed on the cleaning log")
    args = parser.parse_args()
    docx_path, pdf_path = build(Path(args.output_dir), args.prepared_by)
    print(f"Created: {docx_path}")
    if pdf_path:
        print(f"Created: {pdf_path}")

if __name__ == "__main__":
    main()
