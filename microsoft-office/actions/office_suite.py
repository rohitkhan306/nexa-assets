"""
office_suite.py — Complete Microsoft Office Suite Automation & Generator Engine for Nexa.

Supports full Student, Office, and Legal/Court workflows:
1. Microsoft Word (.docx): Create from scratch or templates (leave application, official notice,
   legal/court petition, assignment cover, CV/resume, invoice letter), A4/Legal/Letter sizing,
   Bengali/English font styling (e.g. Nikosh, Kalpurush, Times New Roman), headers/footers/page
   numbers, bullet lists, tables, images, reading, appending, and placeholder find-and-replace.
2. Microsoft Excel (.xlsx): Create single/multi-sheet workbooks or templates (student marksheet,
   expense budget, invoice, attendance), formulas, currency & conditional cell highlighting,
   bar/column/line/pie charts, reading existing sheets, updating cells/rows, and CSV <-> Excel.
3. Microsoft PowerPoint (.pptx): Multi-slide decks from topic or slide list with visual themes,
   speaker notes, tables, images, reading existing decks, and adding/editing slides.
4. Live Active Office & COM: Insert directly into currently open Word/Excel windows, export any
   Office file to PDF, and print via Windows COM.
"""
from __future__ import annotations

import ast
import csv
import io
import json
import os
import platform
import re
import subprocess
import sys
import textwrap
import time
from contextlib import contextmanager
from pathlib import Path
from typing import Any, Dict, List, Optional

_OS = platform.system()
_IS_WIN = _OS == "Windows"


def _get_base_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).parent
    return Path(__file__).resolve().parent.parent


_BASE_DIR = _get_base_dir()
_DESKTOP = Path.home() / "Desktop"
_DOCUMENTS = Path.home() / "Documents"


def _resolve_file_path(filename: Optional[str], default_stem: str, ext: str) -> Path:
    if not filename or not str(filename).strip():
        return _DESKTOP / f"{default_stem}_{int(time.time())}{ext}"
    p = Path(str(filename).strip()).expanduser()
    if not p.is_absolute():
        p = _DESKTOP / p
    if ext and p.suffix.lower() != ext.lower():
        p = p.with_suffix(ext)
    p.parent.mkdir(parents=True, exist_ok=True)
    return p


def _resolve_existing_path(filename: Optional[str]) -> Optional[Path]:
    if not filename or not str(filename).strip():
        return None
    raw = Path(str(filename).strip()).expanduser()
    candidates = [raw] if raw.is_absolute() else [_DESKTOP / raw, _DOCUMENTS / raw, Path.cwd() / raw]
    for cand in candidates:
        if cand.exists():
            return cand.resolve()
    return None


def _launch_file(path: Path) -> None:
    """Launch file natively on the user's screen in Microsoft Office."""
    try:
        if _IS_WIN:
            os.startfile(str(path))
        elif _OS == "Darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception as e:
        print(f"[OfficeSuite] Could not open file natively: {e}")


# ── 1. MICROSOFT WORD AUTOMATION ─────────────────────────────────────────────

_PAGE_SIZES = {
    "a4": (8.27, 11.69),
    "legal": (8.5, 14.0),
    "letter": (8.5, 11.0),
}

_WORD_TEMPLATES: Dict[str, Dict[str, Any]] = {
    "leave_application": {
        "page_size": "a4",
        "title": "Application for Leave",
        "headings": [
            {"heading": "To", "content": "The Manager / Head of Department,\n[Organization / Institution Name]\n[Address]", "level": 2},
            {"heading": "Subject: Prayer for Leave of Absence", "content": "Respected Sir/Madam,\n\nI beg to state that due to urgent personal/medical reasons, I am unable to attend from [Start Date] to [End Date]. Kindly grant me leave for those days.\n\nI shall remain obliged.", "level": 2},
            {"heading": "Sincerely", "content": "[Your Name]\n[Designation / Roll No.]\nDate: [Date]", "level": 2},
        ],
    },
    "official_notice": {
        "page_size": "a4",
        "align": "center",
        "title": "OFFICIAL NOTICE / MEMORANDUM",
        "header_text": "[Organization / Office Name] — Official Circular",
        "page_numbers": True,
        "headings": [
            {"heading": "Ref No: [Reference Number]    |    Date: [Date]", "content": "", "level": 2},
            {"heading": "Subject: [Notice Subject]", "content": "This is hereby notified to all concerned that [Details of Notice]. All members are requested to comply accordingly.", "level": 2},
            {"heading": "By Order", "content": "[Authorized Signatory]\n[Designation]", "level": 2},
        ],
    },
    "legal_notice": {
        "page_size": "legal",
        "font_name": "Times New Roman",
        "font_size": 12,
        "align": "justify",
        "page_numbers": True,
        "title": "IN THE COURT / LEGAL DRAFT",
        "headings": [
            {"heading": "Case / Reference No.: [Case Number]", "content": "Between:\n[Petitioner / Plaintiff Name] ... Petitioner\nVs.\n[Respondent / Defendant Name] ... Respondent", "level": 2},
            {"heading": "Facts & Grounds", "content": "1. That the petitioner respectfully submits that [Fact 1].\n\n2. That [Fact 2].", "level": 2},
            {"heading": "Prayer", "content": "Wherefore, it is most humbly prayed that your Honour may graciously pass an order in favour of the petitioner.\n\nSignature of Advocate / Petitioner: ____________________\nDate: [Date]", "level": 2},
        ],
    },
    "court_petition": {
        "page_size": "legal",
        "font_name": "Times New Roman",
        "font_size": 12,
        "align": "justify",
        "page_numbers": True,
        "title": "PETITION BEFORE THE HONOURABLE COURT",
        "headings": [
            {"heading": "Case No.: [Case Number]", "content": "[Petitioner Name] vs. [Opposite Party Name]", "level": 2},
            {"heading": "Statement of Facts", "content": "1. [Statement 1]\n\n2. [Statement 2]", "level": 2},
            {"heading": "Verification", "content": "I, [Deponent Name], do hereby verify that the statements above are true to the best of my knowledge.\n\nDeponent Signature: ____________________", "level": 2},
        ],
    },
    "assignment_cover": {
        "page_size": "a4",
        "align": "center",
        "title": "[University / College Name]",
        "headings": [
            {"heading": "Assignment / Lab Report", "content": "Course Code & Title: [Course Name]\nTopic: [Assignment Topic]", "level": 1},
            {"heading": "Submission Details", "content": "Submitted By: [Student Name] (ID: [Student ID])\nSubmitted To: [Instructor Name]\nSubmission Date: [Date]", "level": 2},
        ],
    },
    "cv_resume": {
        "page_size": "a4",
        "title": "[Full Name]",
        "headings": [
            {"heading": "Contact", "content": "Phone: [Phone] | Email: [Email] | Address: [City]", "level": 2},
            {"heading": "Career Objective", "content": "[Brief 2-3 sentence summary of strengths and target role.]", "level": 2},
            {"heading": "Education & Skills", "content": "- Degree: [Degree, Institution, Year]\n- Key Skills: [Skill 1, Skill 2, Skill 3]", "level": 2},
            {"heading": "Experience", "content": "- [Role, Organization, Duration]", "level": 2},
        ],
    },
    "invoice_letter": {
        "page_size": "a4",
        "title": "QUOTATION / BILLING STATEMENT",
        "headings": [
            {"heading": "Bill To", "content": "[Client Name & Address]\nDate: [Date] | Invoice #: [Invoice No]", "level": 2},
        ],
        "table_data": [
            ["Sl", "Description", "Qty", "Unit Price", "Total"],
            ["1", "[Item / Service]", "1", "0.00", "0.00"],
        ],
    },
}


def _apply_run_font(run, font_name: Optional[str], font_size: Optional[int]) -> None:
    from docx.shared import Pt
    from docx.oxml.ns import qn

    if font_size:
        run.font.size = Pt(int(font_size))
    if font_name:
        run.font.name = font_name
        r_pr = run._element.get_or_add_rPr()
        r_fonts = r_pr.find(qn("w:rFonts"))
        if r_fonts is None:
            from docx.oxml import OxmlElement
            r_fonts = OxmlElement("w:rFonts")
            r_pr.insert(0, r_fonts)
        r_fonts.set(qn("w:ascii"), font_name)
        r_fonts.set(qn("w:hAnsi"), font_name)
        r_fonts.set(qn("w:cs"), font_name)


def _add_page_number_field(paragraph) -> None:
    from docx.oxml import OxmlElement
    from docx.oxml.ns import qn

    run = paragraph.add_run("Page ")
    fld1 = OxmlElement("w:fldChar")
    fld1.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = "PAGE"
    fld2 = OxmlElement("w:fldChar")
    fld2.set(qn("w:fldCharType"), "separate")
    fld3 = OxmlElement("w:fldChar")
    fld3.set(qn("w:fldCharType"), "end")
    r_el = run._element
    r_el.append(fld1)
    r_el.append(instr)
    r_el.append(fld2)
    r_el.append(fld3)


def _populate_word_body(
    doc,
    title: str = "",
    content: Optional[str] = None,
    headings: Optional[List[Dict[str, Any]]] = None,
    bullets: Optional[List[str]] = None,
    table_data: Optional[List[List[Any]]] = None,
    image_path: Optional[str] = None,
    image_width_inches: float = 4.5,
    font_name: Optional[str] = None,
    font_size: Optional[int] = None,
    align: Optional[str] = None,
) -> None:
    from docx.shared import Inches, Pt
    from docx.enum.text import WD_ALIGN_PARAGRAPH

    align_map = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }
    wd_align = align_map.get(str(align or "").lower())

    if title:
        h0 = doc.add_heading(title, level=0)
        h0.alignment = wd_align if wd_align is not None else WD_ALIGN_PARAGRAPH.LEFT
        for r in h0.runs:
            _apply_run_font(r, font_name, None)

    if content:
        for para in str(content).strip().split("\n\n"):
            if para.strip():
                p = doc.add_paragraph(para.strip())
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.space_after = Pt(8)
                if wd_align is not None:
                    p.alignment = wd_align
                for r in p.runs:
                    _apply_run_font(r, font_name, font_size)

    if headings:
        for item in headings:
            sec_title = item.get("heading") or item.get("title", "")
            sec_text = item.get("content") or item.get("text", "")
            level = int(item.get("level", 1))
            if sec_title:
                h = doc.add_heading(sec_title, level=min(3, max(1, level)))
                for r in h.runs:
                    _apply_run_font(r, font_name, None)
            if sec_text:
                p = doc.add_paragraph(sec_text)
                p.paragraph_format.line_spacing = 1.15
                p.paragraph_format.space_after = Pt(8)
                if wd_align is not None:
                    p.alignment = wd_align
                for r in p.runs:
                    _apply_run_font(r, font_name, font_size)

    if bullets and isinstance(bullets, list):
        for b_item in bullets:
            p = doc.add_paragraph(str(b_item), style="List Bullet")
            p.paragraph_format.space_after = Pt(4)
            for r in p.runs:
                _apply_run_font(r, font_name, font_size)

    if table_data and len(table_data) > 0:
        num_rows = len(table_data)
        num_cols = max(len(row) for row in table_data)
        table = doc.add_table(rows=num_rows, cols=num_cols)
        table.style = "Table Grid"
        for r_idx, row in enumerate(table_data):
            cells = table.rows[r_idx].cells
            for c_idx, val in enumerate(row):
                if c_idx < len(cells):
                    cells[c_idx].text = str(val)
                    for p in cells[c_idx].paragraphs:
                        for run in p.runs:
                            if r_idx == 0:
                                run.font.bold = True
                            _apply_run_font(run, font_name, font_size)

    if image_path:
        img_p = _resolve_existing_path(image_path)
        if img_p and img_p.exists():
            doc.add_picture(str(img_p), width=Inches(float(image_width_inches or 4.5)))


def create_word_document(
    title: str = "",
    content: Optional[str] = None,
    headings: Optional[List[Dict[str, Any]]] = None,
    table_data: Optional[List[List[Any]]] = None,
    bullets: Optional[List[str]] = None,
    template: Optional[str] = None,
    page_size: Optional[str] = None,
    margin_inches: Optional[float] = None,
    font_name: Optional[str] = None,
    font_size: Optional[int] = None,
    align: Optional[str] = None,
    header_text: Optional[str] = None,
    footer_text: Optional[str] = None,
    page_numbers: bool = False,
    image_path: Optional[str] = None,
    filename: Optional[str] = None,
    open_after: bool = True,
) -> str:
    """Create a styled Microsoft Word document (with optional student/office/legal templates)."""
    try:
        import docx
        from docx.shared import Inches, Pt
        from docx.enum.text import WD_ALIGN_PARAGRAPH

        tpl = _WORD_TEMPLATES.get(str(template or "").lower().strip(), {})
        eff_title = title or tpl.get("title", "")
        eff_headings = headings if headings is not None else tpl.get("headings")
        eff_table = table_data if table_data is not None else tpl.get("table_data")
        eff_page = str(page_size or tpl.get("page_size", "a4")).lower().strip()
        eff_font = font_name or tpl.get("font_name")
        eff_fsize = font_size or tpl.get("font_size")
        eff_align = align or tpl.get("align")
        eff_hdr = header_text or tpl.get("header_text")
        eff_pnums = bool(page_numbers or tpl.get("page_numbers", False))

        doc = docx.Document()

        # Page setup (A4, Legal, Letter) & margins
        sec = doc.sections[0]
        w_in, h_in = _PAGE_SIZES.get(eff_page, _PAGE_SIZES["a4"])
        sec.page_width = Inches(w_in)
        sec.page_height = Inches(h_in)
        if margin_inches is not None:
            m = Inches(float(margin_inches))
            sec.top_margin = m
            sec.bottom_margin = m
            sec.left_margin = m
            sec.right_margin = m

        if eff_font or eff_fsize:
            normal_style = doc.styles["Normal"]
            if eff_font:
                normal_style.font.name = eff_font
            if eff_fsize:
                normal_style.font.size = Pt(int(eff_fsize))

        if eff_hdr:
            hp = sec.header.paragraphs[0]
            hp.text = eff_hdr
            hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        if footer_text or eff_pnums:
            fp = sec.footer.paragraphs[0]
            fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if footer_text:
                fp.text = footer_text + ("   |   " if eff_pnums else "")
            if eff_pnums:
                _add_page_number_field(fp)

        _populate_word_body(
            doc,
            title=eff_title,
            content=content,
            headings=eff_headings,
            bullets=bullets,
            table_data=eff_table,
            image_path=image_path,
            font_name=eff_font,
            font_size=eff_fsize,
            align=eff_align,
        )

        out_path = _resolve_file_path(filename, "Nexa_Document", ".docx")
        doc.save(str(out_path))
        if open_after:
            _launch_file(out_path)
        return f"Microsoft Word document created successfully!\nSaved to: {out_path}"
    except Exception as e:
        return f"Failed to create Word document: {e}"


def read_word_document(path: str) -> str:
    """Read headers, paragraphs, and tables from an existing Word document."""
    try:
        import docx
        p = _resolve_existing_path(path) or Path(path).expanduser().resolve()
        if not p.exists():
            return f"Error: Document not found at {path}"

        doc = docx.Document(str(p))
        text_lines = [f"=== Word Document: {p.name} ==="]
        for sec in doc.sections:
            for hp in sec.header.paragraphs:
                if hp.text.strip():
                    text_lines.append(f"[Header] {hp.text.strip()}")
        for para in doc.paragraphs:
            if para.text.strip():
                text_lines.append(para.text.strip())
        for t_idx, table in enumerate(doc.tables, 1):
            text_lines.append(f"\n--- Table {t_idx} ---")
            for row in table.rows:
                text_lines.append(" | ".join(cell.text.strip() for cell in row.cells))
        return "\n".join(text_lines[:300])
    except Exception as e:
        return f"Failed to read Word document: {e}"


def append_word_document(
    filename: str,
    title: str = "",
    content: Optional[str] = None,
    headings: Optional[List[Dict[str, Any]]] = None,
    bullets: Optional[List[str]] = None,
    table_data: Optional[List[List[Any]]] = None,
    image_path: Optional[str] = None,
    font_name: Optional[str] = None,
    font_size: Optional[int] = None,
    align: Optional[str] = None,
    open_after: bool = True,
) -> str:
    """Append paragraphs, headings, bullets, tables, or images to an existing .docx file."""
    try:
        import docx
        p = _resolve_existing_path(filename)
        if p is None:
            return f"Error: Word file not found: {filename}"
        doc = docx.Document(str(p))
        _populate_word_body(
            doc,
            title=title,
            content=content,
            headings=headings,
            bullets=bullets,
            table_data=table_data,
            image_path=image_path,
            font_name=font_name,
            font_size=font_size,
            align=align,
        )
        doc.save(str(p))
        if open_after:
            _launch_file(p)
        return f"Updated Word document saved: {p}"
    except Exception as e:
        return f"Failed to append to Word document: {e}"


def replace_word_text(
    filename: str,
    replacements: Dict[str, str],
    output_filename: Optional[str] = None,
    open_after: bool = True,
) -> str:
    """Find and replace placeholders across paragraphs, tables, headers, and footers in .docx."""
    try:
        import docx
        p = _resolve_existing_path(filename)
        if p is None:
            return f"Error: Word file not found: {filename}"
        if not isinstance(replacements, dict) or not replacements:
            return "Error: 'replacements' dictionary is required."

        doc = docx.Document(str(p))
        count = 0

        def _replace_para(para) -> int:
            hits = 0
            full = para.text
            changed = False
            for old, new in replacements.items():
                if old and old in full:
                    hits += full.count(old)
                    full = full.replace(old, str(new))
                    changed = True
            if changed:
                if para.runs:
                    para.runs[0].text = full
                    for r in para.runs[1:]:
                        r.text = ""
                else:
                    para.text = full
            return hits

        for para in doc.paragraphs:
            count += _replace_para(para)
        for table in doc.tables:
            for row in table.rows:
                for cell in row.cells:
                    for para in cell.paragraphs:
                        count += _replace_para(para)
        for sec in doc.sections:
            for hp in sec.header.paragraphs:
                count += _replace_para(hp)
            for fp in sec.footer.paragraphs:
                count += _replace_para(fp)

        out_p = _resolve_file_path(output_filename, p.stem + "_filled", ".docx") if output_filename else p
        doc.save(str(out_p))
        if open_after:
            _launch_file(out_p)
        return f"Replaced {count} occurrence(s) in Word document.\nSaved to: {out_p}"
    except Exception as e:
        return f"Failed to replace text in Word document: {e}"


# ── 2. MICROSOFT EXCEL AUTOMATION ────────────────────────────────────────────

_EXCEL_TEMPLATES: Dict[str, Dict[str, Any]] = {
    "student_marksheet": {
        "sheet_title": "Marksheet",
        "data": [
            ["Subject", "Full Marks", "Obtained", "Status"],
            ["Mathematics", 100, 88, '=IF(C2>=33,"Pass","Fail")'],
            ["English", 100, 76, '=IF(C3>=33,"Pass","Fail")'],
            ["Science", 100, 91, '=IF(C4>=33,"Pass","Fail")'],
            ["Total / Average", "=SUM(B2:B4)", "=SUM(C2:C4)", "=AVERAGE(C2:C4)"],
        ],
        "highlight_rules": [
            {"col": 3, "lt": 33, "color": "FFC7CE"},
            {"col": 3, "gte": 80, "color": "C6EFCE"},
        ],
        "chart_type": "column",
    },
    "expense_budget": {
        "sheet_title": "Monthly Budget",
        "data": [
            ["Date", "Category", "Description", "Amount"],
            ["01-12-2026", "Rent", "House Rent", 12000],
            ["03-12-2026", "Food", "Groceries", 4500],
            ["05-12-2026", "Utilities", "Electricity & Internet", 2200],
            ["Total", "", "", "=SUM(D2:D4)"],
        ],
        "currency_cols": [4],
        "chart_type": "pie",
    },
    "invoice": {
        "sheet_title": "Invoice",
        "data": [
            ["Item", "Qty", "Unit Price", "Line Total"],
            ["Service / Product A", 2, 1500, "=B2*C2"],
            ["Service / Product B", 1, 2500, "=B3*C3"],
            ["Grand Total", "", "", "=SUM(D2:D3)"],
        ],
        "currency_cols": [3, 4],
    },
    "attendance": {
        "sheet_title": "Attendance",
        "data": [
            ["ID", "Name", "Present Days", "Total Days", "Percentage"],
            ["101", "Student A", 22, 25, "=C2/D2*100"],
            ["102", "Student B", 18, 25, "=C3/D3*100"],
        ],
    },
}


def _populate_excel_sheet(
    ws,
    sheet_title: str,
    data: Optional[List[List[Any]]] = None,
    formulas: Optional[List[Dict[str, str]]] = None,
    chart_type: Optional[str] = None,
    currency_cols: Optional[List[int]] = None,
    currency_symbol: str = "৳",
    highlight_rules: Optional[List[Dict[str, Any]]] = None,
) -> None:
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
    from openpyxl.chart import BarChart, LineChart, PieChart, Reference

    ws.title = (sheet_title or "Data")[:31]
    header_font = Font(name="Segoe UI", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E79", end_color="1F4E79", fill_type="solid")
    cell_font = Font(name="Segoe UI", size=10)
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )
    curr_set = set(int(c) for c in (currency_cols or []))

    if data and isinstance(data, list):
        for r_idx, row in enumerate(data, 1):
            for c_idx, val in enumerate(row, 1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.border = thin_border
                if r_idx == 1:
                    cell.font = header_font
                    cell.fill = header_fill
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                else:
                    cell.font = cell_font
                    if c_idx in curr_set and (isinstance(val, (int, float)) or str(val).startswith("=")):
                        cell.number_format = f'"{currency_symbol}"#,##0.00'

    if formulas:
        for f_item in formulas:
            target_cell = f_item.get("cell")
            formula_str = f_item.get("formula")
            if target_cell and formula_str:
                c = ws[target_cell]
                c.value = formula_str
                c.font = Font(name="Segoe UI", size=10, bold=True)

    # Apply conditional highlight rules cleanly in Python
    if highlight_rules and isinstance(highlight_rules, list):
        for rule in highlight_rules:
            col_i = int(rule.get("col", 0))
            fill_hex = str(rule.get("color", "FFF2CC")).lstrip("#")
            fill = PatternFill(start_color=fill_hex, end_color=fill_hex, fill_type="solid")
            if col_i <= 0:
                continue
            for r_idx in range(2, ws.max_row + 1):
                c = ws.cell(row=r_idx, column=col_i)
                if isinstance(c.value, (int, float)):
                    v = float(c.value)
                    hit = True
                    if "lt" in rule and not (v < float(rule["lt"])):
                        hit = False
                    if "lte" in rule and not (v <= float(rule["lte"])):
                        hit = False
                    if "gt" in rule and not (v > float(rule["gt"])):
                        hit = False
                    if "gte" in rule and not (v >= float(rule["gte"])):
                        hit = False
                    if hit:
                        c.fill = fill

    for col in ws.columns:
        max_len = max(len(str(cell.value or "")) for cell in col)
        col_letter = get_column_letter(col[0].column)
        ws.column_dimensions[col_letter].width = max(min(max_len + 4, 48), 12)

    if chart_type and data and len(data) > 1 and len(data[0]) >= 2:
        num_rows = len(data)
        num_cols = len(data[0])
        c_type = chart_type.lower()
        if c_type in ("bar", "column"):
            chart = BarChart()
            chart.type = "col" if c_type == "column" else "bar"
        elif c_type == "line":
            chart = LineChart()
        elif c_type == "pie":
            chart = PieChart()
        else:
            chart = BarChart()
        chart.title = f"{ws.title} Chart"
        chart_data = Reference(ws, min_col=2, min_row=1, max_row=num_rows, max_col=num_cols)
        chart_cats = Reference(ws, min_col=1, min_row=2, max_row=num_rows)
        chart.add_data(chart_data, titles_from_data=True)
        chart.set_categories(chart_cats)
        chart.width = 16
        chart.height = 10
        ws.add_chart(chart, f"{get_column_letter(num_cols + 2)}2")


def create_excel_workbook(
    sheet_title: str = "Sheet1",
    data: Optional[List[List[Any]]] = None,
    formulas: Optional[List[Dict[str, str]]] = None,
    chart_type: Optional[str] = None,
    sheets: Optional[List[Dict[str, Any]]] = None,
    template: Optional[str] = None,
    currency_cols: Optional[List[int]] = None,
    currency_symbol: str = "৳",
    highlight_rules: Optional[List[Dict[str, Any]]] = None,
    filename: Optional[str] = None,
    open_after: bool = True,
) -> str:
    """Create a formatted single- or multi-sheet Microsoft Excel workbook."""
    try:
        import openpyxl

        tpl = _EXCEL_TEMPLATES.get(str(template or "").lower().strip(), {})
        wb = openpyxl.Workbook()

        if sheets and isinstance(sheets, list):
            for idx, s_cfg in enumerate(sheets):
                ws = wb.active if idx == 0 else wb.create_sheet()
                _populate_excel_sheet(
                    ws,
                    sheet_title=s_cfg.get("title", f"Sheet{idx+1}"),
                    data=s_cfg.get("data"),
                    formulas=s_cfg.get("formulas"),
                    chart_type=s_cfg.get("chart_type"),
                    currency_cols=s_cfg.get("currency_cols", currency_cols),
                    currency_symbol=s_cfg.get("currency_symbol", currency_symbol),
                    highlight_rules=s_cfg.get("highlight_rules", highlight_rules),
                )
        else:
            _populate_excel_sheet(
                wb.active,
                sheet_title=sheet_title or tpl.get("sheet_title", "Data"),
                data=data if data is not None else tpl.get("data"),
                formulas=formulas if formulas is not None else tpl.get("formulas"),
                chart_type=chart_type or tpl.get("chart_type"),
                currency_cols=currency_cols if currency_cols is not None else tpl.get("currency_cols"),
                currency_symbol=currency_symbol,
                highlight_rules=highlight_rules if highlight_rules is not None else tpl.get("highlight_rules"),
            )

        out_path = _resolve_file_path(filename, "Nexa_Sheet", ".xlsx")
        wb.save(str(out_path))
        if open_after:
            _launch_file(out_path)
        return f"Microsoft Excel workbook created successfully!\nSaved to: {out_path}"
    except Exception as e:
        return f"Failed to create Excel workbook: {e}"


def read_excel_workbook(filename: str, sheet_name: Optional[str] = None, max_rows: int = 100) -> str:
    """Read sheet names and tabular rows from an existing Excel workbook."""
    try:
        import openpyxl
        p = _resolve_existing_path(filename)
        if p is None:
            return f"Error: Excel file not found: {filename}"

        wb_val = openpyxl.load_workbook(str(p), data_only=True)
        wb_raw = openpyxl.load_workbook(str(p), data_only=False)
        target_sheet = sheet_name if (sheet_name and sheet_name in wb_val.sheetnames) else wb_val.sheetnames[0]
        ws_v = wb_val[target_sheet]
        ws_r = wb_raw[target_sheet]

        lines = [f"=== Excel Workbook: {p.name} | Sheets: {', '.join(wb_val.sheetnames)} | Active: {target_sheet} ==="]
        for r_idx in range(1, min(ws_v.max_row, int(max_rows)) + 1):
            row_vals = []
            for c_idx in range(1, ws_v.max_column + 1):
                v = ws_v.cell(r_idx, c_idx).value
                if v is None:
                    v = ws_r.cell(r_idx, c_idx).value
                row_vals.append("" if v is None else str(v))
            lines.append(" | ".join(row_vals))
        return "\n".join(lines)
    except Exception as e:
        return f"Failed to read Excel workbook: {e}"


def edit_excel_workbook(
    filename: str,
    sheet_name: Optional[str] = None,
    cell_updates: Optional[Dict[str, Any]] = None,
    append_rows: Optional[List[List[Any]]] = None,
    add_sheet: Optional[str] = None,
    open_after: bool = True,
) -> str:
    """Update cells, append rows, or add a new sheet in an existing Excel workbook."""
    try:
        import openpyxl
        from openpyxl.utils import get_column_letter

        p = _resolve_existing_path(filename)
        if p is None:
            return f"Error: Excel file not found: {filename}"

        wb = openpyxl.load_workbook(str(p))
        if add_sheet:
            ws = wb[add_sheet] if add_sheet in wb.sheetnames else wb.create_sheet(title=add_sheet[:31])
        else:
            ws = wb[sheet_name] if (sheet_name and sheet_name in wb.sheetnames) else wb.active

        if cell_updates and isinstance(cell_updates, dict):
            for coord, val in cell_updates.items():
                ws[str(coord).upper()] = val

        if append_rows and isinstance(append_rows, list):
            for row in append_rows:
                ws.append(list(row))

        for col in ws.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            ws.column_dimensions[get_column_letter(col[0].column)].width = max(min(max_len + 4, 48), 12)

        wb.save(str(p))
        if open_after:
            _launch_file(p)
        return f"Updated Excel workbook ({ws.title}): {p}"
    except Exception as e:
        return f"Failed to edit Excel workbook: {e}"


def convert_csv_excel(filename: str, output_filename: Optional[str] = None, to_csv: bool = False, open_after: bool = False) -> str:
    """Convert between CSV and styled Excel (.xlsx)."""
    try:
        p = _resolve_existing_path(filename)
        if p is None:
            return f"Error: File not found: {filename}"

        if to_csv or p.suffix.lower() in (".xlsx", ".xlsm"):
            import openpyxl
            wb = openpyxl.load_workbook(str(p), data_only=True)
            ws = wb.active
            out_p = _resolve_file_path(output_filename, p.stem, ".csv")
            with open(out_p, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.writer(f)
                for row in ws.iter_rows(values_only=True):
                    writer.writerow(["" if v is None else v for v in row])
            return f"Converted Excel to CSV: {out_p}"
        else:
            with open(p, "r", encoding="utf-8-sig") as f:
                rows = [r for r in csv.reader(f)]
            out_p = _resolve_file_path(output_filename, p.stem, ".xlsx")
            return create_excel_workbook(sheet_title=p.stem[:31], data=rows, filename=str(out_p), open_after=open_after)
    except Exception as e:
        return f"CSV/Excel conversion failed: {e}"


# ── 3. MICROSOFT POWERPOINT AUTOMATION ───────────────────────────────────────

_PPT_THEMES = {
    "corporate_blue": {"bg": (15, 23, 42), "title": (248, 250, 252), "body": (203, 213, 225), "accent": (56, 189, 248)},
    "academic_teal": {"bg": (248, 250, 252), "title": (15, 118, 110), "body": (30, 41, 59), "accent": (20, 184, 166)},
    "modern_dark": {"bg": (24, 24, 27), "title": (250, 204, 21), "body": (228, 228, 231), "accent": (250, 204, 21)},
    "minimal_light": {"bg": (255, 255, 255), "title": (17, 24, 39), "body": (55, 65, 81), "accent": (37, 99, 235)},
}


def _apply_slide_theme(slide, theme_cfg: Optional[Dict[str, tuple]]) -> None:
    if not theme_cfg:
        return
    from pptx.dml.color import RGBColor

    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(*theme_cfg["bg"])
    for idx, shape in enumerate(slide.shapes):
        if shape.has_text_frame:
            col = theme_cfg["title"] if idx == 0 else theme_cfg["body"]
            for p in shape.text_frame.paragraphs:
                for r in p.runs:
                    r.font.color.rgb = RGBColor(*col)


def _add_ppt_slide(prs, slide_info: Dict[str, Any], theme_cfg: Optional[Dict[str, tuple]]) -> None:
    from pptx.util import Inches

    bullet_layout = prs.slide_layouts[1]
    slide_obj = prs.slides.add_slide(bullet_layout)
    slide_obj.shapes.title.text = str(slide_info.get("title", "Slide"))
    tf = slide_obj.shapes.placeholders[1].text_frame
    bullets = slide_info.get("bullets") or slide_info.get("content", [])
    if isinstance(bullets, list) and bullets:
        tf.text = str(bullets[0])
        for b in bullets[1:]:
            p = tf.add_paragraph()
            p.text = str(b)
    elif isinstance(bullets, str) and bullets.strip():
        tf.text = bullets.strip()

    notes = slide_info.get("speaker_notes") or slide_info.get("notes")
    if notes:
        slide_obj.notes_slide.notes_text_frame.text = str(notes)

    img_p = _resolve_existing_path(slide_info.get("image_path"))
    if img_p and img_p.exists():
        slide_obj.shapes.add_picture(str(img_p), Inches(6.2), Inches(1.8), width=Inches(3.2))

    _apply_slide_theme(slide_obj, theme_cfg)


def create_powerpoint_presentation(
    title: str = "",
    subtitle: Optional[str] = None,
    slides: Optional[List[Dict[str, Any]]] = None,
    topic: Optional[str] = None,
    num_slides: int = 5,
    theme: Optional[str] = "corporate_blue",
    template: Optional[str] = None,
    filename: Optional[str] = None,
    open_after: bool = True,
) -> str:
    """Create a themed PowerPoint deck with bullet slides and speaker notes."""
    try:
        import pptx

        tpl_key = str(template or "").lower().strip()
        if tpl_key == "academic_defense" and not theme:
            theme = "academic_teal"
        elif tpl_key == "business_pitch" and not theme:
            theme = "corporate_blue"

        theme_cfg = _PPT_THEMES.get(str(theme or "").lower().strip())
        prs = pptx.Presentation()

        s1 = prs.slides.add_slide(prs.slide_layouts[0])
        s1.shapes.title.text = title or topic or "Presentation"
        if len(s1.placeholders) > 1:
            s1.placeholders[1].text = subtitle or (f"Topic: {topic}\nPrepared by Nexa Desktop AI" if topic else "Prepared by Nexa Desktop AI")
        _apply_slide_theme(s1, theme_cfg)

        if slides and isinstance(slides, list):
            for slide_info in slides:
                _add_ppt_slide(prs, slide_info, theme_cfg)
        elif topic:
            try:
                from core import gemini
                cnt = max(3, min(15, int(num_slides or 5)))
                prompt = (
                    f"Generate a {cnt}-slide professional presentation on '{topic}'. "
                    f"Output strictly valid JSON array:\n"
                    f'[{{"title": "Slide Title", "bullets": ["Point 1", "Point 2", "Point 3"], "speaker_notes": "Brief talking points"}}]\n'
                    f"Only output JSON."
                )
                res = gemini.call(prompt, tier=gemini.SMART, timeout_ms=30000)
                if res and res.text:
                    m = re.search(r"\[.*\]", res.text, re.DOTALL)
                    if m:
                        for slide_info in json.loads(m.group(0)):
                            _add_ppt_slide(prs, slide_info, theme_cfg)
            except Exception as _llm_err:
                print(f"[PowerPoint] LLM slide generation fallback: {_llm_err}")

        out_path = _resolve_file_path(filename, "Nexa_Presentation", ".pptx")
        prs.save(str(out_path))
        if open_after:
            _launch_file(out_path)
        return f"Microsoft PowerPoint presentation created successfully!\nSaved to: {out_path}"
    except Exception as e:
        return f"Failed to create PowerPoint presentation: {e}"


def read_powerpoint_presentation(filename: str) -> str:
    """Read slides, bullet points, and speaker notes from an existing .pptx file."""
    try:
        import pptx
        p = _resolve_existing_path(filename)
        if p is None:
            return f"Error: PowerPoint file not found: {filename}"
        prs = pptx.Presentation(str(p))
        lines = [f"=== PowerPoint: {p.name} ({len(prs.slides)} slides) ==="]
        for idx, slide in enumerate(prs.slides, 1):
            lines.append(f"\n[Slide {idx}]")
            for shape in slide.shapes:
                if shape.has_text_frame and shape.text_frame.text.strip():
                    lines.append(shape.text_frame.text.strip())
            if slide.has_notes_slide and slide.notes_slide.notes_text_frame.text.strip():
                lines.append(f"Notes: {slide.notes_slide.notes_text_frame.text.strip()}")
        return "\n".join(lines[:300])
    except Exception as e:
        return f"Failed to read PowerPoint presentation: {e}"


def add_slides_to_powerpoint(
    filename: str,
    slides: List[Dict[str, Any]],
    theme: Optional[str] = None,
    open_after: bool = True,
) -> str:
    """Add new slides to an existing PowerPoint presentation."""
    try:
        import pptx
        p = _resolve_existing_path(filename)
        if p is None:
            return f"Error: PowerPoint file not found: {filename}"
        if not slides or not isinstance(slides, list):
            return "Error: 'slides' list is required to add slides."
        prs = pptx.Presentation(str(p))
        theme_cfg = _PPT_THEMES.get(str(theme or "").lower().strip()) if theme else None
        for s_info in slides:
            _add_ppt_slide(prs, s_info, theme_cfg)
        prs.save(str(p))
        if open_after:
            _launch_file(p)
        return f"Added {len(slides)} slide(s) to {p} (Total: {len(prs.slides)})."
    except Exception as e:
        return f"Failed to add slides to PowerPoint: {e}"


# ── 4. LIVE NATIVE COM (PDF, PRINT & ACTIVE WINDOW EDITING) ───────────────────

def convert_office_to_pdf(input_path: str, output_path: Optional[str] = None) -> str:
    """Convert any Word, Excel, or PowerPoint document directly to PDF via Windows COM."""
    if not _IS_WIN:
        return "Native Office COM conversion is supported on Windows."

    p = _resolve_existing_path(input_path) or Path(input_path).expanduser().resolve()
    if not p.exists():
        return f"Error: Input file not found at {input_path}"

    pdf_out = Path(output_path).expanduser().resolve() if output_path else p.with_suffix(".pdf")
    pdf_out.parent.mkdir(parents=True, exist_ok=True)

    try:
        import win32com.client
        ext = p.suffix.lower()
        if ext in (".doc", ".docx"):
            word = win32com.client.Dispatch("Word.Application")
            word.Visible = False
            doc = word.Documents.Open(str(p))
            doc.SaveAs(str(pdf_out), FileFormat=17)
            doc.Close()
            word.Quit()
            return f"Successfully exported Word document to PDF:\n{pdf_out}"
        elif ext in (".xls", ".xlsx"):
            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            wb = excel.Workbooks.Open(str(p))
            wb.ExportAsFixedFormat(0, str(pdf_out))
            wb.Close(False)
            excel.Quit()
            return f"Successfully exported Excel workbook to PDF:\n{pdf_out}"
        elif ext in (".ppt", ".pptx"):
            ppt = win32com.client.Dispatch("PowerPoint.Application")
            prs = ppt.Presentations.Open(str(p), WithWindow=False)
            prs.SaveAs(str(pdf_out), 32)
            prs.Close()
            ppt.Quit()
            return f"Successfully exported PowerPoint presentation to PDF:\n{pdf_out}"
        return f"Unsupported Office file format: {ext}"
    except Exception as e:
        return f"COM PDF Conversion failed: {e}"


@contextmanager
def _com_scope():
    """Initialize COM apartment on background worker threads and clean up safely."""
    com_mod = None
    inited = False
    if _IS_WIN:
        try:
            import pythoncom  # type: ignore
            com_mod = pythoncom
            pythoncom.CoInitialize()
            inited = True
        except Exception:
            pass
    try:
        yield
    finally:
        if inited and com_mod is not None:
            try:
                com_mod.CoUninitialize()
            except Exception:
                pass


def _col_index_to_letter(idx: int) -> str:
    res = ""
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        res = chr(65 + rem) + res
    return res or "A"


def _col_letter_to_index(col: Any) -> int:
    """Convert an Excel column letter ('P', 'AA'), cell ref ('P2'), or 1-based int string to 1-based column index."""
    if isinstance(col, int):
        return max(1, col)
    s = str(col or "").strip().upper()
    if s.isdigit():
        return max(1, int(s))
    m = re.match(r"^\$?([A-Z]+)", s)
    if not m:
        raise ValueError(f"Invalid column reference: {col!r}")
    letters = m.group(1)
    idx = 0
    for ch in letters:
        idx = idx * 26 + (ord(ch) - 64)
    return idx


def _parse_cell_ref(ref: str) -> tuple[int, int]:
    """Parse cell ref like 'S2' or '$P$10' into (row, col_idx). Defaults row=1 if only column given."""
    s = str(ref or "").strip().upper().replace("$", "")
    m = re.match(r"^([A-Z]+)(\d*)$", s)
    if not m:
        raise ValueError(f"Invalid cell/column reference: {ref!r}")
    col_idx = _col_letter_to_index(m.group(1))
    row_idx = int(m.group(2)) if m.group(2) else 1
    return max(1, row_idx), col_idx


def _is_numeric_cell(val: Any) -> bool:
    if isinstance(val, bool) or val is None:
        return False
    if isinstance(val, (int, float)):
        return True
    try:
        float(str(val).replace(",", "").strip())
        return True
    except Exception:
        return False


def _get_active_excel_com():
    import win32com.client
    last_err = None
    for attempt in range(5):
        try:
            excel = win32com.client.GetActiveObject("Excel.Application")
            if not excel or excel.Workbooks.Count < 1 or excel.ActiveWorkbook is None:
                raise RuntimeError("No active Excel workbook open")
            return excel, excel.ActiveWorkbook, excel.ActiveSheet
        except Exception as e:
            last_err = e
            msg = str(e).lower()
            if "-2147418111" in msg or "call was rejected" in msg or "busy" in msg:
                time.sleep(0.15)
                continue
            raise
    raise RuntimeError(str(last_err or "Failed to connect to active Excel COM object"))


def _excel_color_to_ole_bgr(color_spec: Any) -> int:
    """Convert color name ('red', 'yellow', 'green') or '#RRGGBB' hex into Excel OLE BGR int."""
    if isinstance(color_spec, int):
        return color_spec
    named = {
        "red": "FF6B6B", "light_red": "FFC7CE", "pink": "FFC7CE",
        "green": "6BCB77", "light_green": "C6EFCE",
        "yellow": "FFD93D", "light_yellow": "FFEB9C",
        "blue": "4D96FF", "light_blue": "D9E1F2",
        "orange": "FFA94D", "gray": "D9D9D9", "grey": "D9D9D9",
        "white": "FFFFFF", "black": "000000",
    }
    raw = str(color_spec or "yellow").strip().lower().lstrip("#")
    hex_rgb = named.get(raw, raw)
    if len(hex_rgb) != 6:
        hex_rgb = "FFEB9C"
    try:
        r = int(hex_rgb[0:2], 16)
        g = int(hex_rgb[2:4], 16)
        b = int(hex_rgb[4:6], 16)
        return r + (g << 8) + (b << 16)
    except Exception:
        return 0x9CEBFF


def _excel_inspect_active() -> str:
    if not _IS_WIN:
        return "Live Excel COM inspection is supported on Windows only."
    with _com_scope():
        try:
            excel, wb, ws = _get_active_excel_com()
            sel = excel.Selection
            sel_addr = str(getattr(sel, "Address", "") or "").replace("$", "")
            ac = excel.ActiveCell
            ac_addr = str(getattr(ac, "Address", "") or "").replace("$", "")
            ac_val = getattr(ac, "Value", None)
            ac_formula = getattr(ac, "Formula", "")

            sel_rows = min(getattr(getattr(sel, "Rows", None), "Count", 1) or 1, 40)
            sel_cols = min(getattr(getattr(sel, "Columns", None), "Count", 1) or 1, 12)
            sel_preview = []
            if hasattr(sel, "Cells"):
                for r in range(1, sel_rows + 1):
                    row_vals = []
                    for c in range(1, sel_cols + 1):
                        v = sel.Cells(r, c).Value
                        row_vals.append("" if v is None else str(v))
                    if any(row_vals):
                        sel_preview.append(" | ".join(row_vals))
            else:
                v = getattr(sel, "Value", None)
                if v is not None:
                    sel_preview.append(str(v))

            ur = ws.UsedRange
            ur_row0 = int(getattr(ur, "Row", 1) or 1)
            ur_col0 = int(getattr(ur, "Column", 1) or 1)
            ur_addr = str(getattr(ur, "Address", "") or "").replace("$", "")
            ur_total_rows = int(getattr(ur.Rows, "Count", 0) or 0)
            ur_total_cols = int(getattr(ur.Columns, "Count", 0) or 0)
            ur_rows = min(ur_total_rows, 150)
            ur_cols = min(ur_total_cols, 35)
            sheet_preview = []
            for r in range(1, ur_rows + 1):
                abs_r = ur_row0 + r - 1
                non_empty_cells = []
                for c in range(1, ur_cols + 1):
                    v = ur.Cells(r, c).Value
                    if v is not None and str(v) != "":
                        abs_c = ur_col0 + c - 1
                        disp = int(v) if isinstance(v, float) and v.is_integer() else v
                        non_empty_cells.append(f"{_col_index_to_letter(abs_c)}{abs_r}={disp}")
                if non_empty_cells:
                    sheet_preview.append(f"Row {abs_r}: " + " | ".join(non_empty_cells))

            out = [
                f"=== Active Excel: {wb.Name} | Sheet: {ws.Name} ===",
                f"ActiveCell: {ac_addr} (value={ac_val!r}, formula={ac_formula!r})",
                f"Selection: {sel_addr} ({sel_rows}x{sel_cols})",
                f"UsedRange: {ur_addr} ({ur_total_rows}x{ur_total_cols})",
            ]
            if sel_preview:
                out.append("Selected Values:\n" + "\n".join(sel_preview[:25]))
            if sheet_preview:
                if len(sheet_preview) > 70:
                    shown = sheet_preview[:55] + [f"... ({len(sheet_preview) - 65} intermediate rows omitted) ..."] + sheet_preview[-10:]
                else:
                    shown = sheet_preview
                out.append("Sheet Preview (non-empty coordinates):\n" + "\n".join(shown))
            return "\n".join(out)
        except Exception as e:
            return f"No active Excel window found or COM error: {e}"


def _to_number_if_possible(val: Any) -> Optional[float]:
    if isinstance(val, bool) or val is None:
        return None
    if isinstance(val, (int, float)):
        return float(val)
    try:
        return float(str(val).replace(",", "").strip())
    except Exception:
        return None


def _matches_condition(val: Any, match_value: Any = None, condition: str = "==") -> bool:
    """Evaluate a cell value against a filter condition supporting numeric, string, and list matching."""
    cond = str(condition or "==").strip().lower()
    if cond in ("empty", "blank", "is_empty"):
        return val is None or str(val).strip() == ""
    if cond in ("not_empty", "non_empty", "present"):
        return val is not None and str(val).strip() != ""
    if val is None or str(val).strip() == "":
        return False

    if isinstance(match_value, (list, tuple, set)):
        return any(_matches_condition(val, item, cond if cond in ("==", "!=") else "==") for item in match_value)

    # Support inline operator prefix inside match_value e.g. ">=3000" when condition is default
    if isinstance(match_value, str) and cond in ("==", "eq", "equals", "="):
        m_op = re.match(r"^\s*(>=|<=|!=|==|>|<)\s*(.+)$", match_value)
        if m_op:
            cond = m_op.group(1)
            match_value = m_op.group(2)

    num_v = _to_number_if_possible(val)
    num_m = _to_number_if_possible(match_value)
    if num_v is not None and num_m is not None:
        if cond in ("==", "eq", "equals", "="):
            return num_v == num_m
        if cond in ("!=", "ne", "<>", "not_equals"):
            return num_v != num_m
        if cond in (">", "gt"):
            return num_v > num_m
        if cond in (">=", "gte"):
            return num_v >= num_m
        if cond in ("<", "lt"):
            return num_v < num_m
        if cond in ("<=", "lte"):
            return num_v <= num_m

    s_val = str(val).strip().lower()
    s_m = "" if match_value is None else str(match_value).strip().lower()
    if cond in ("==", "eq", "equals", "="):
        return s_val == s_m
    if cond in ("!=", "ne", "<>", "not_equals"):
        return s_val != s_m
    if cond in ("contains", "in", "substring"):
        return s_m in s_val
    if cond in ("not_contains", "excludes"):
        return s_m not in s_val
    if cond in ("startswith", "starts_with"):
        return s_val.startswith(s_m)
    if cond in ("endswith", "ends_with"):
        return s_val.endswith(s_m)
    return False


def _excel_column_last_row(ws: Any, col_idx: int) -> int:
    """Safely determine last populated row in a column across real Excel COM and test mocks."""
    last_row = 0
    try:
        ur = ws.UsedRange
        ur_row0 = int(getattr(ur, "Row", 1) or 1)
        ur_cnt = int(getattr(ur.Rows, "Count", 0) or 0)
        last_row = max(last_row, ur_row0 + max(0, ur_cnt - 1))
    except Exception:
        pass
    try:
        end_cell = ws.Cells(ws.Rows.Count, col_idx).End(-4162)
        last_row = max(last_row, int(getattr(end_cell, "Row", 0) or 0))
    except Exception:
        pass
    return min(max(last_row, 1), 100000)


def _excel_col_has_internal_blanks(ws: Any, col_idx: int, s_row: int, last_r: int) -> bool:
    """Return True if column has blank cell(s) strictly above its last non-empty value."""
    seen_data = False
    seen_blank_after_data = False
    has_gap = False
    for r in range(s_row, last_r + 1):
        v = ws.Cells(r, col_idx).Value
        empty = (v is None or str(v).strip() == "")
        if not empty:
            seen_data = True
            if seen_blank_after_data:
                has_gap = True
        elif seen_data:
            seen_blank_after_data = True
    return has_gap


def _excel_detect_gap_columns(ws: Any, s_row: int = 1) -> List[int]:
    """Scan UsedRange columns and return 1-based column indices containing internal blank gaps."""
    gap_cols: List[int] = []
    try:
        ur = ws.UsedRange
        ur_col0 = int(getattr(ur, "Column", 1) or 1)
        ur_cols = min(int(getattr(ur.Columns, "Count", 1) or 1), 60)
        ur_row0 = int(getattr(ur, "Row", 1) or 1)
        ur_rows = min(int(getattr(ur.Rows, "Count", 1) or 1), 10000)
        last_r = max(s_row, ur_row0 + max(0, ur_rows - 1))
        for offset in range(ur_cols):
            c_idx = ur_col0 + offset
            if _excel_col_has_internal_blanks(ws, c_idx, s_row, last_r):
                gap_cols.append(c_idx)
    except Exception:
        pass
    return gap_cols


def _compact_single_column(ws: Any, src_c: int, dst_c: int, s_row: int, dst_r_override: Optional[int] = None) -> tuple[int, int, int, int]:
    """Pack all non-empty values in src_c tightly into dst_c without blank gaps.
    Returns (packed_count, blanks_removed, write_start_row, write_end_row).
    """
    last_r = max(s_row, _excel_column_last_row(ws, src_c))
    raw_entries: List[tuple[int, Any]] = []
    for r in range(s_row, last_r + 1):
        v = ws.Cells(r, src_c).Value
        if v is not None and str(v).strip() != "":
            raw_entries.append((r, v))
    if not raw_entries:
        return 0, 0, s_row, s_row

    first_r, first_v = raw_entries[0]
    has_header = (
        len(raw_entries) > 1
        and _to_number_if_possible(first_v) is None
        and isinstance(first_v, str)
        and _to_number_if_possible(raw_entries[1][1]) is not None
    )
    data_entries = raw_entries[1:] if has_header else raw_entries
    span_start = data_entries[0][0] if data_entries else first_r
    span_end = raw_entries[-1][0]
    blanks_removed = max(0, (span_end - span_start + 1) - len(data_entries))
    if not has_header:
        blanks_removed += max(0, first_r - s_row)

    write_start = dst_r_override if dst_r_override is not None else ((first_r + 1) if has_header else s_row)
    if dst_c != src_c and has_header and dst_r_override is None:
        if ws.Cells(first_r, dst_c).Value is None or str(ws.Cells(first_r, dst_c).Value).strip() == "":
            ws.Cells(first_r, dst_c).Value = first_v

    vals_to_write = [v for _, v in data_entries]
    if dst_c == src_c:
        for r in range(write_start, span_end + 1):
            ws.Cells(r, src_c).Value = None
    for idx, val in enumerate(vals_to_write):
        ws.Cells(write_start + idx, dst_c).Value = val
    try:
        ws.Columns(dst_c).AutoFit()
    except Exception:
        pass
    end_row = write_start + max(0, len(vals_to_write) - 1)
    return len(vals_to_write), blanks_removed, write_start, end_row


def _excel_transform_column(
    action: str,
    source_col: Optional[Any] = None,
    target_col: Optional[Any] = None,
    match_value: Any = None,
    condition: str = "==",
    start_row: Optional[int] = None,
    move: Optional[bool] = None,
    compact_source: Optional[bool] = None,
    sort_order: str = "asc",
    sheet_name: Optional[str] = None,
    scope: str = "column",
    delimiter: Optional[str] = None,
    formula: Optional[str] = None,
    content: Optional[str] = None,
    replacements: Optional[Dict[str, Any]] = None,
    color: Optional[str] = None,
    bold: Optional[bool] = None,
    number_format: Optional[str] = None,
) -> str:
    """Perform live in-place column/sheet transforms on open Excel:
    compact/remove_blanks, remove_blank_rows, filter_copy, filter_move, delete_matching,
    replace, clear, sort, deduplicate, fill_formula/number_rows, split_column, merge_columns, format_cells.
    """
    if not _IS_WIN:
        return "Live Excel COM transformation is supported on Windows only."
    act = str(action or "filter_copy").lower().strip()
    if move is None:
        move = act in ("filter_move", "move_matching")
    # By default compact remaining rows after filter_move so no blank holes are left behind!
    do_compact_source = bool(move) if compact_source is None else bool(compact_source)

    with _com_scope():
        try:
            excel, wb, ws = _get_active_excel_com()
            if sheet_name:
                try:
                    ws = wb.Sheets(sheet_name)
                    ws.Activate()
                except Exception:
                    pass

            # 0. COMPACT / REMOVE BLANKS (column or full sheet blank rows)
            if act in ("remove_blank_rows", "delete_blank_rows") or (
                act in ("compact", "compact_column", "remove_blanks", "close_gaps", "pack", "squeeze", "shift_up", "clear_blanks")
                and str(scope or "").lower().strip() in ("row", "rows", "sheet")
            ):
                ur = ws.UsedRange
                ur_r0 = int(getattr(ur, "Row", 1) or 1)
                ur_c0 = int(getattr(ur, "Column", 1) or 1)
                ur_rows = min(int(getattr(ur.Rows, "Count", 0) or 0), 10000)
                ur_cols = min(int(getattr(ur.Columns, "Count", 0) or 0), 50)
                deleted = 0
                for r in range(ur_r0 + ur_rows - 1, ur_r0 - 1, -1):
                    row_has_data = False
                    for c in range(ur_c0, ur_c0 + ur_cols):
                        v = ws.Cells(r, c).Value
                        if v is not None and str(v).strip() != "":
                            row_has_data = True
                            break
                    if not row_has_data:
                        try:
                            ws.Rows(r).Delete()
                            deleted += 1
                        except Exception:
                            pass
                return f"Removed {deleted} completely blank row(s) in '{wb.Name}' / '{ws.Name}'."

            if act in ("compact", "compact_column", "remove_blanks", "close_gaps", "pack", "squeeze", "shift_up", "clear_blanks"):
                s_row = int(start_row) if start_row else 1
                cols_to_compact: List[int] = []
                dst_override_row: Optional[int] = None
                dst_c_explicit: Optional[int] = None
                if source_col:
                    if str(source_col).strip().lower() == "all":
                        cols_to_compact = _excel_detect_gap_columns(ws, s_row=s_row)
                    else:
                        src_r_ov, src_c = _parse_cell_ref(str(source_col))
                        if not start_row and re.search(r"\d+$", str(source_col).strip()):
                            s_row = src_r_ov
                        cols_to_compact = [src_c]
                elif target_col and not match_value:
                    dst_r_ov, dst_c = _parse_cell_ref(str(target_col))
                    if not start_row and re.search(r"\d+$", str(target_col).strip()):
                        s_row = dst_r_ov
                    cols_to_compact = [dst_c]
                else:
                    # Smart auto-detect: check active/selected column first, else scan all UsedRange gap columns
                    sel = excel.Selection
                    sel_c = int(getattr(sel, "Column", 0) or getattr(excel.ActiveCell, "Column", 0) or 1)
                    sel_last_r = _excel_column_last_row(ws, sel_c)
                    if _excel_col_has_internal_blanks(ws, sel_c, s_row, sel_last_r):
                        cols_to_compact = [sel_c]
                    else:
                        cols_to_compact = _excel_detect_gap_columns(ws, s_row=s_row) or [sel_c]

                if target_col and source_col and str(source_col).strip().lower() != "all":
                    d_r_ov, d_c = _parse_cell_ref(str(target_col))
                    dst_c_explicit = d_c
                    if re.search(r"\d+$", str(target_col).strip()):
                        dst_override_row = d_r_ov

                summaries = []
                for c_idx in cols_to_compact:
                    target_idx = dst_c_explicit if (dst_c_explicit is not None and len(cols_to_compact) == 1) else c_idx
                    cnt, blanks_rm, w_start, w_end = _compact_single_column(ws, c_idx, target_idx, s_row, dst_override_row)
                    if cnt > 0:
                        c_l = _col_index_to_letter(c_idx)
                        d_l = _col_index_to_letter(target_idx)
                        summaries.append(f"col {c_l} -> {d_l}{w_start}:{d_l}{w_end} ({cnt} values packed, {blanks_rm} blank gap(s) removed)")
                if not summaries:
                    return f"No non-empty cells found to compact in '{wb.Name}'."
                return f"Compacted blank cells in '{wb.Name}': " + "; ".join(summaries) + "."

            # Resolve source column for all column-oriented operations
            if source_col:
                src_r_override, src_c = _parse_cell_ref(str(source_col).split(",")[0].strip())
                s_row = int(start_row) if start_row else (src_r_override if re.search(r"\d+$", str(source_col).split(",")[0].strip()) else 1)
            else:
                sel = excel.Selection
                src_c = int(getattr(sel, "Column", 1) or getattr(excel.ActiveCell, "Column", 1) or 1)
                s_row = int(start_row) if start_row else int(getattr(sel, "Row", 1) or 1)
            src_letter = _col_index_to_letter(src_c)

            # 0b. CLEAR COLUMN / RANGE
            if act in ("clear", "clear_column", "clear_range"):
                last_r = max(s_row, _excel_column_last_row(ws, src_c))
                cleared = 0
                for r in range(s_row, last_r + 1):
                    if ws.Cells(r, src_c).Value is not None:
                        ws.Cells(r, src_c).Value = None
                        cleared += 1
                return f"Cleared {cleared} cell(s) in column {src_letter} starting at row {s_row}."

            # 0c. FIND & REPLACE IN LIVE EXCEL
            if act in ("replace", "find_replace", "replace_values"):
                rep_map = dict(replacements or {})
                if not rep_map and match_value is not None:
                    rep_map = {str(match_value): ("" if content is None else content)}
                if not rep_map:
                    return "Please provide 'replacements' dict or 'match_value' + 'content' to replace."
                ur = ws.UsedRange
                ur_r0 = int(getattr(ur, "Row", 1) or 1)
                ur_c0 = int(getattr(ur, "Column", 1) or 1)
                ur_rows = min(int(getattr(ur.Rows, "Count", 0) or 0), 10000)
                col_list = [src_c] if source_col else list(range(ur_c0, ur_c0 + min(int(getattr(ur.Columns, "Count", 0) or 0), 60)))
                r_start = s_row if source_col else ur_r0
                r_end = max(r_start, _excel_column_last_row(ws, src_c)) if source_col else (ur_r0 + max(0, ur_rows - 1))
                replaced_cnt = 0
                for r in range(r_start, r_end + 1):
                    for c in col_list:
                        val = ws.Cells(r, c).Value
                        if val is None:
                            continue
                        for old_k, new_v in rep_map.items():
                            if _matches_condition(val, old_k, "=="):
                                num_new = _to_number_if_possible(new_v)
                                ws.Cells(r, c).Value = num_new if num_new is not None else new_v
                                replaced_cnt += 1
                                break
                            elif isinstance(val, str) and str(old_k) in val:
                                ws.Cells(r, c).Value = val.replace(str(old_k), str(new_v))
                                replaced_cnt += 1
                                break
                return f"Replaced {replaced_cnt} cell(s) in live Excel '{wb.Name}'."

            # 0d. FORMAT CELLS / CONDITIONAL HIGHLIGHT
            if act in ("format_cells", "style", "highlight", "color", "autofit"):
                last_r = max(s_row, _excel_column_last_row(ws, src_c))
                target_cols = [src_c]
                if target_col and not source_col:
                    _, tc = _parse_cell_ref(str(target_col))
                    target_cols = [tc]
                styled = 0
                ole_bg = _excel_color_to_ole_bgr(color) if color else None
                for c in target_cols:
                    for r in range(s_row, last_r + 1):
                        cell = ws.Cells(r, c)
                        val = cell.Value
                        if match_value is not None or condition not in ("==", ""):
                            if match_value is not None and not _matches_condition(val, match_value, condition):
                                continue
                        elif val is None or str(val).strip() == "":
                            continue
                        if bold is not None and hasattr(cell, "Font"):
                            cell.Font.Bold = bool(bold)
                        if ole_bg is not None and hasattr(cell, "Interior"):
                            cell.Interior.Color = ole_bg
                        if number_format:
                            try:
                                cell.NumberFormat = str(number_format)
                            except Exception:
                                pass
                        styled += 1
                    try:
                        ws.Columns(c).AutoFit()
                    except Exception:
                        pass
                return f"Styled {styled} cell(s) in live Excel '{wb.Name}'."

            # 0e. FILL FORMULA / NUMBER ROWS DOWN COLUMN
            if act in ("fill_formula", "apply_formula", "fill_down", "number_rows"):
                last_r = max(s_row, int(getattr(ws.UsedRange.Rows, "Count", 0) or 0) + int(getattr(ws.UsedRange, "Row", 1) or 1) - 1)
                dst_r_ov, dst_c = _parse_cell_ref(str(target_col or source_col or "A"))
                f_row = int(start_row) if start_row else (dst_r_ov if re.search(r"\d+$", str(target_col or source_col or "")) else 1)
                count_filled = 0
                tpl = str(formula or content or "").strip()
                if act == "number_rows" or not tpl:
                    seq = 1
                    for r in range(f_row, last_r + 1):
                        ws.Cells(r, dst_c).Value = seq
                        seq += 1
                        count_filled += 1
                else:
                    for r in range(f_row, last_r + 1):
                        if "{row}" in tpl:
                            expr = tpl.replace("{row}", str(r))
                        else:
                            expr = re.sub(r"(\$?[A-Z]+)(\d+)", lambda m: f"{m.group(1)}{int(m.group(2)) + (r - f_row)}", tpl)
                        ws.Cells(r, dst_c).Formula = expr if expr.startswith("=") else f"={expr}"
                        count_filled += 1
                    try:
                        ws.Calculate()
                    except Exception:
                        pass
                d_l = _col_index_to_letter(dst_c)
                return f"Filled {count_filled} row(s) in {d_l}{f_row}:{d_l}{last_r}."

            # 0f. SPLIT COLUMN / MERGE COLUMNS
            if act in ("split_column", "split"):
                sep = "," if delimiter is None else str(delimiter)
                last_r = max(s_row, _excel_column_last_row(ws, src_c))
                dst_r_ov, dst_c = _parse_cell_ref(str(target_col)) if target_col else (s_row, src_c + 1)
                split_cnt = 0
                for r in range(s_row, last_r + 1):
                    v = ws.Cells(r, src_c).Value
                    if v is not None and str(v).strip() != "":
                        parts = [p.strip() for p in (str(v).split(sep) if sep else str(v).split())]
                        for idx, p in enumerate(parts):
                            num = _to_number_if_possible(p)
                            ws.Cells(r, dst_c + idx).Value = num if num is not None else p
                        split_cnt += 1
                return f"Split {split_cnt} row(s) from column {src_letter} into column {_col_index_to_letter(dst_c)}+."

            if act in ("merge_columns", "combine_columns"):
                sep = " " if delimiter is None else str(delimiter)
                src_specs = [s.strip() for s in str(source_col or "").split(",") if s.strip()]
                if len(src_specs) < 2:
                    return "For merge_columns, pass multiple columns in source_col e.g. source_col='A,B' and target_col='C'."
                src_cols = [_parse_cell_ref(s)[1] for s in src_specs]
                last_r = max([_excel_column_last_row(ws, c) for c in src_cols] + [s_row])
                _, dst_c = _parse_cell_ref(str(target_col)) if target_col else (s_row, max(src_cols) + 1)
                merged_cnt = 0
                for r in range(s_row, last_r + 1):
                    vals = []
                    for c in src_cols:
                        v = ws.Cells(r, c).Value
                        if v is not None and str(v).strip() != "":
                            vals.append(str(int(v) if isinstance(v, float) and v.is_integer() else v).strip())
                    if vals:
                        ws.Cells(r, dst_c).Value = sep.join(vals)
                        merged_cnt += 1
                return f"Merged {merged_cnt} row(s) from {', '.join(src_specs)} into column {_col_index_to_letter(dst_c)}."

            last_r = max(s_row, _excel_column_last_row(ws, src_c))
            raw_entries: List[tuple[int, Any]] = []
            for r in range(s_row, last_r + 1):
                v = ws.Cells(r, src_c).Value
                if v is not None and str(v).strip() != "":
                    raw_entries.append((r, v))

            if not raw_entries:
                return f"No non-empty values found in column {src_letter} starting at row {s_row}."

            # Resolve destination column & starting row
            if target_col:
                dst_r_override, dst_c = _parse_cell_ref(str(target_col))
                has_explicit_dst_row = bool(re.search(r"\d+$", str(target_col).strip()))
            else:
                dst_c = src_c if act in ("sort", "sort_column", "sort_range", "deduplicate", "unique", "remove_duplicates", "delete_matching", "remove_matching", "clear_matching") else (src_c + 1)
                dst_r_override = raw_entries[0][0]
                has_explicit_dst_row = False
            dst_letter = _col_index_to_letter(dst_c)

            # Detect optional header in row s_row / first non-empty row (text followed by numbers/other data)
            first_r, first_v = raw_entries[0]
            has_header = (
                len(raw_entries) > 1
                and _to_number_if_possible(first_v) is None
                and isinstance(first_v, str)
                and _to_number_if_possible(raw_entries[1][1]) is not None
            )

            # 1. SORT
            if act in ("sort", "sort_column", "sort_range"):
                reverse = str(sort_order or "asc").lower().strip() in ("desc", "descending", "reverse")
                data_entries = raw_entries[1:] if has_header else raw_entries
                def _sort_key(item: tuple[int, Any]):
                    n = _to_number_if_possible(item[1])
                    return (0, n) if n is not None else (1, str(item[1]).lower())
                sorted_vals = [v for _, v in sorted(data_entries, key=_sort_key, reverse=reverse)]
                write_start = dst_r_override if has_explicit_dst_row else ((first_r + 1) if has_header else first_r)
                if has_header and dst_c != src_c and not has_explicit_dst_row:
                    ws.Cells(first_r, dst_c).Value = first_v
                if dst_c == src_c:
                    for r, _ in data_entries:
                        ws.Cells(r, src_c).Value = None
                for idx, val in enumerate(sorted_vals):
                    ws.Cells(write_start + idx, dst_c).Value = val
                try:
                    ws.Columns(dst_c).AutoFit()
                except Exception:
                    pass
                return (
                    f"Sorted {len(sorted_vals)} values ({'descending' if reverse else 'ascending'}) "
                    f"from {src_letter} into {dst_letter}{write_start}:{dst_letter}{write_start + len(sorted_vals) - 1}."
                )

            # 2. DEDUPLICATE / UNIQUE
            if act in ("deduplicate", "unique", "remove_duplicates"):
                data_entries = raw_entries[1:] if has_header else raw_entries
                seen = set()
                unique_vals = []
                for _, v in data_entries:
                    num = _to_number_if_possible(v)
                    key = ("num", num) if num is not None else ("str", str(v).strip())
                    if key not in seen:
                        seen.add(key)
                        unique_vals.append(v)
                write_start = dst_r_override if has_explicit_dst_row else ((first_r + 1) if has_header else first_r)
                if dst_c == src_c:
                    for r, _ in data_entries:
                        ws.Cells(r, src_c).Value = None
                for idx, val in enumerate(unique_vals):
                    ws.Cells(write_start + idx, dst_c).Value = val
                try:
                    ws.Columns(dst_c).AutoFit()
                except Exception:
                    pass
                return (
                    f"Extracted {len(unique_vals)} unique values (from {len(data_entries)}) "
                    f"from {src_letter} into {dst_letter}{write_start}:{dst_letter}{write_start + len(unique_vals) - 1}."
                )

            # 2b. DELETE / REMOVE MATCHING CELLS OR ROWS
            if act in ("delete_matching", "remove_matching", "clear_matching"):
                data_entries = raw_entries[1:] if (has_header and match_value is not None and str(first_v) != str(match_value)) else raw_entries
                matched = [(r, v) for (r, v) in data_entries if _matches_condition(v, match_value, condition)]
                unmatched = [(r, v) for (r, v) in data_entries if not _matches_condition(v, match_value, condition)]
                if not matched:
                    return f"No cells in column {src_letter} matched ({condition} {match_value!r}) to remove."
                if str(scope or "").lower().strip() in ("row", "rows"):
                    for r, _ in sorted(matched, key=lambda x: x[0], reverse=True):
                        ws.Rows(r).Delete()
                    return f"Deleted {len(matched)} matching worksheet row(s) where column {src_letter} matched ({condition} {match_value!r})."
                if compact_source is False:
                    for r, _ in matched:
                        ws.Cells(r, src_c).Value = None
                    return f"Cleared {len(matched)} matching cell(s) in column {src_letter}."
                keep_start = (first_r + 1) if (has_header and data_entries is not raw_entries) else first_r
                for r, _ in data_entries:
                    ws.Cells(r, src_c).Value = None
                for idx, (_, val) in enumerate(unmatched):
                    ws.Cells(keep_start + idx, src_c).Value = val
                return (
                    f"Removed {len(matched)} matching cell(s) from column {src_letter} and compacted "
                    f"{len(unmatched)} remaining value(s) into {src_letter}{keep_start}:{src_letter}{keep_start + max(0, len(unmatched) - 1)}."
                )

            # 3. FILTER COPY / FILTER MOVE
            data_entries = raw_entries[1:] if (has_header and match_value is not None and str(first_v) != str(match_value)) else raw_entries
            matched = [(r, v) for (r, v) in data_entries if _matches_condition(v, match_value, condition)]
            unmatched = [(r, v) for (r, v) in data_entries if not _matches_condition(v, match_value, condition)]

            if not matched:
                return f"No cells in column {src_letter} matched condition ({condition} {match_value!r}) across {len(data_entries)} populated rows."

            if has_explicit_dst_row:
                write_start = dst_r_override
            else:
                write_start = (first_r + 1) if (has_header and data_entries is not raw_entries) else first_r
                if has_header and data_entries is not raw_entries and dst_c != src_c:
                    if ws.Cells(first_r, dst_c).Value is None or str(ws.Cells(first_r, dst_c).Value).strip() == "":
                        ws.Cells(first_r, dst_c).Value = first_v

            if dst_c == src_c:
                # Self-column filter: clear all data cells in src_c first so no stale tail rows remain!
                for r, _ in data_entries:
                    ws.Cells(r, src_c).Value = None
                for idx, (_, val) in enumerate(matched):
                    ws.Cells(write_start + idx, dst_c).Value = val
                end_row = write_start + len(matched) - 1
                return f"Filtered column {src_letter} in-place to {len(matched)} matching cell(s) in {src_letter}{write_start}:{src_letter}{end_row} in '{wb.Name}'."

            for idx, (_, val) in enumerate(matched):
                ws.Cells(write_start + idx, dst_c).Value = val
            try:
                ws.Columns(dst_c).AutoFit()
            except Exception:
                pass

            action_word = "Copied"
            compact_note = ""
            if move:
                action_word = "Moved"
                if do_compact_source:
                    keep_start = (first_r + 1) if (has_header and data_entries is not raw_entries) else first_r
                    for r, _ in data_entries:
                        ws.Cells(r, src_c).Value = None
                    for idx, (_, val) in enumerate(unmatched):
                        ws.Cells(keep_start + idx, src_c).Value = val
                    compact_note = f" and compacted {src_letter}{keep_start}:{src_letter}{keep_start + max(0, len(unmatched) - 1)} (no blank gaps)"
                else:
                    for r, _ in matched:
                        ws.Cells(r, src_c).Value = None

            end_row = write_start + len(matched) - 1
            return (
                f"{action_word} {len(matched)} matching cell(s) (scanned {len(data_entries)} rows in column {src_letter}) "
                f"into {dst_letter}{write_start}:{dst_letter}{end_row}{compact_note} in '{wb.Name}'."
            )
        except Exception as e:
            return f"Excel column transformation error: {e}"


class _OfficeComASTGuard(ast.NodeVisitor):
    """Extra in-process AST guard preventing shell/network/file-delete calls inside COM scripts."""
    _BLOCKED_MODULES = {"subprocess", "shutil", "socket", "urllib", "http", "requests", "ctypes", "winreg", "_winapi", "msvcrt", "pathlib"}
    _BLOCKED_ATTRS = {"system", "popen", "spawnl", "spawnlp", "spawnv", "spawnvp", "remove", "unlink", "rmdir", "rmtree", "Popen", "run"}

    def __init__(self):
        self.violations: List[str] = []

    def visit_Import(self, node: ast.Import):
        for alias in node.names:
            root = alias.name.split(".")[0].lower()
            if root in self._BLOCKED_MODULES:
                self.violations.append(f"Module '{alias.name}' is not allowed inside Office COM scripts.")
        self.generic_visit(node)

    def visit_ImportFrom(self, node: ast.ImportFrom):
        root = (node.module or "").split(".")[0].lower()
        if root in self._BLOCKED_MODULES:
            self.violations.append(f"Import from '{node.module}' is not allowed inside Office COM scripts.")
        self.generic_visit(node)

    def visit_Call(self, node: ast.Call):
        if isinstance(node.func, ast.Attribute) and node.func.attr in self._BLOCKED_ATTRS:
            self.violations.append(f"Call '.{node.func.attr}()' is not allowed inside Office COM scripts.")
        elif isinstance(node.func, ast.Name) and node.func.id in ("open", "__import__", "eval", "exec", "compile"):
            self.violations.append(f"Builtin '{node.func.id}()' is not allowed inside Office COM scripts.")
        self.generic_visit(node)


def _run_office_com_script(app: str, script_code: str) -> str:
    """Execute an AST-validated Python COM automation script directly against live Word/Excel/PowerPoint."""
    if not _IS_WIN:
        return "Live Office COM scripting is supported on Windows only."
    if not script_code or not str(script_code).strip():
        return "Error: No COM script provided."

    clean_code = str(script_code).strip()
    clean_code = re.sub(r"^```[a-zA-Z0-9_\-]*\r?\n?", "", clean_code)
    clean_code = re.sub(r"\r?\n?```$", "", clean_code).strip()
    clean_code = textwrap.dedent(clean_code)

    from core.nexa_execution_sandbox import analyze_python_script
    verdict = analyze_python_script(clean_code, working_dir=_BASE_DIR)
    if not verdict.safe:
        return f"Security Violation: Office COM script rejected: {verdict.reason}"

    guard = _OfficeComASTGuard()
    try:
        tree = ast.parse(clean_code)
    except SyntaxError as e:
        return f"COM script SyntaxError at line {e.lineno}: {e.msg}"
    guard.visit(tree)
    if guard.violations:
        return f"Security Violation: Office COM script rejected: {'; '.join(guard.violations)}"

    app_norm = str(app or "excel").lower().strip()
    stdout_buf = io.StringIO()

    def _capture_print(*args, **kwargs):
        sep = kwargs.get("sep", " ")
        end = kwargs.get("end", "\n")
        stdout_buf.write(sep.join(str(a) for a in args) + end)

    with _com_scope():
        try:
            import win32com.client
            ns: Dict[str, Any] = {
                "print": _capture_print,
                "col_letter_to_index": _col_letter_to_index,
                "col_index_to_letter": _col_index_to_letter,
                "to_number": _to_number_if_possible,
                "matches_condition": _matches_condition,
                "result": None,
            }

            if app_norm in ("excel", "sheet", "xlsx", "csv"):
                excel, wb, ws = _get_active_excel_com()
                ns.update({
                    "excel": excel,
                    "wb": wb,
                    "ws": ws,
                    "selection": getattr(excel, "Selection", None),
                    "active_cell": getattr(excel, "ActiveCell", None),
                })
                target_label = f"Excel '{wb.Name}' / '{ws.Name}'"
            elif app_norm in ("word", "doc", "docx"):
                word = win32com.client.GetActiveObject("Word.Application")
                if not word or word.Documents.Count < 1 or word.ActiveDocument is None:
                    return "No active Word document open."
                doc = word.ActiveDocument
                ns.update({"word": word, "doc": doc, "selection": word.Selection})
                target_label = f"Word '{doc.Name}'"
            elif app_norm in ("powerpoint", "ppt", "pptx", "presentation", "slides"):
                ppt = win32com.client.GetActiveObject("PowerPoint.Application")
                if not ppt or ppt.Presentations.Count < 1 or ppt.ActivePresentation is None:
                    return "No active PowerPoint presentation open."
                prs = ppt.ActivePresentation
                win = getattr(ppt, "ActiveWindow", None)
                slide = getattr(getattr(win, "View", None), "Slide", None) if win else None
                ns.update({"ppt": ppt, "prs": prs, "slide": slide})
                target_label = f"PowerPoint '{prs.Name}'"
            else:
                return f"Unsupported app '{app}' for run_com_script."

            compiled = compile(tree, "<nexa_office_com>", "exec")
            exec(compiled, ns, ns)

            if app_norm in ("excel", "sheet", "xlsx", "csv"):
                try:
                    ns["ws"].Calculate()
                except Exception:
                    pass

            out_text = stdout_buf.getvalue().strip()
            res_val = ns.get("result")
            parts = [f"Executed Office COM script on {target_label}."]
            if out_text:
                parts.append(out_text)
            if res_val is not None:
                parts.append(f"Result: {res_val}")
            return "\n".join(parts)
        except Exception as e:
            return f"Office COM script error: {e}"


def _excel_auto_calculate_selection(
    operation: str = "sum",
    target_cell: Optional[str] = None,
    formula_override: Optional[str] = None,
    source_col: Optional[str] = None,
) -> str:
    if not _IS_WIN:
        return "Live Excel COM calculation is supported on Windows only."
    op_map = {
        "sum": "SUM", "add": "SUM", "total": "SUM", "auto_sum": "SUM", "sum_selection": "SUM",
        "average": "AVERAGE", "avg": "AVERAGE", "mean": "AVERAGE",
        "count": "COUNT",
        "min": "MIN", "minimum": "MIN",
        "max": "MAX", "maximum": "MAX",
    }
    fn_name = op_map.get(str(operation or "sum").lower().strip(), "SUM")

    with _com_scope():
        try:
            excel, wb, ws = _get_active_excel_com()
            sel = excel.Selection
            ac = excel.ActiveCell

            if formula_override and str(formula_override).strip().startswith("="):
                dest = ws.Range(target_cell.upper()) if target_cell else ac
                dest.Formula = str(formula_override).strip()
                dest.Font.Bold = True
                ws.Calculate()
                dest.Select()
                addr = str(dest.Address).replace("$", "")
                return f"Applied formula {dest.Formula} in {addr} -> Result: {dest.Value}"

            if source_col:
                src_r_ov, src_c = _parse_cell_ref(str(source_col))
                s_row = src_r_ov if re.search(r"\d+$", str(source_col).strip()) else 1
                last_r = max(s_row, _excel_column_last_row(ws, src_c))
                num_rows = [r for r in range(s_row, last_r + 1) if _is_numeric_cell(ws.Cells(r, src_c).Value)]
                col_l = _col_index_to_letter(src_c)
                if not num_rows:
                    return f"No numeric cells found in column {col_l}."
                src_range = f"{col_l}{min(num_rows)}:{col_l}{max(num_rows)}"
                dest = ws.Range(target_cell.upper()) if target_cell else ws.Cells(max(num_rows) + 1, src_c)
                dest.Formula = f"={fn_name}({src_range})"
                dest.Font.Bold = True
                ws.Calculate()
                dest.Select()
                dest_addr = str(dest.Address).replace("$", "")
                return f"Calculated {fn_name}({src_range}) in {dest_addr} = {dest.Value}"

            n_rows = int(getattr(sel.Rows, "Count", 1) or 1)
            n_cols = int(getattr(sel.Columns, "Count", 1) or 1)
            start_r = int(sel.Row)
            start_c = int(sel.Column)

            results: List[str] = []

            # Case 1: Single cell selected
            if n_rows == 1 and n_cols == 1:
                cur_val = ac.Value
                # Subcase 1a: Selected cell is empty (e.g. bottom cell right below numbers or right of numbers)
                if cur_val is None or str(cur_val).strip() == "":
                    # Scan contiguous numeric cells directly above
                    r_top = start_r - 1
                    while r_top >= 1 and _is_numeric_cell(ws.Cells(r_top, start_c).Value):
                        r_top -= 1
                    r_top += 1
                    if r_top < start_r:
                        col_l = _col_index_to_letter(start_c)
                        src_range = f"{col_l}{r_top}:{col_l}{start_r - 1}"
                        dest = ws.Range(target_cell.upper()) if target_cell else ac
                        dest.Formula = f"={fn_name}({src_range})"
                        dest.Font.Bold = True
                        ws.Calculate()
                        dest_addr = str(dest.Address).replace("$", "")
                        return f"Calculated {fn_name}({src_range}) in {dest_addr} = {dest.Value}"

                    # Scan contiguous numeric cells directly left
                    c_left = start_c - 1
                    while c_left >= 1 and _is_numeric_cell(ws.Cells(start_r, c_left).Value):
                        c_left -= 1
                    c_left += 1
                    if c_left < start_c:
                        src_range = f"{_col_index_to_letter(c_left)}{start_r}:{_col_index_to_letter(start_c - 1)}{start_r}"
                        dest = ws.Range(target_cell.upper()) if target_cell else ac
                        dest.Formula = f"={fn_name}({src_range})"
                        dest.Font.Bold = True
                        ws.Calculate()
                        dest_addr = str(dest.Address).replace("$", "")
                        return f"Calculated {fn_name}({src_range}) in {dest_addr} = {dest.Value}"
                    return f"Selected cell {_col_index_to_letter(start_c)}{start_r} is empty and no adjacent numeric list was found."

                # Subcase 1b: Single filled numeric cell -> find contiguous numeric column or row around it
                r_top = start_r
                while r_top > 1 and _is_numeric_cell(ws.Cells(r_top - 1, start_c).Value):
                    r_top -= 1
                r_bot = start_r
                while _is_numeric_cell(ws.Cells(r_bot + 1, start_c).Value):
                    r_bot += 1
                if r_bot > r_top:
                    col_l = _col_index_to_letter(start_c)
                    src_range = f"{col_l}{r_top}:{col_l}{r_bot}"
                    dest = ws.Range(target_cell.upper()) if target_cell else ws.Cells(r_bot + 1, start_c)
                    dest.Formula = f"={fn_name}({src_range})"
                    dest.Font.Bold = True
                    ws.Calculate()
                    dest.Select()
                    dest_addr = str(dest.Address).replace("$", "")
                    return f"Calculated {fn_name}({src_range}) in {dest_addr} = {dest.Value}"

                c_left = start_c
                while c_left > 1 and _is_numeric_cell(ws.Cells(start_r, c_left - 1).Value):
                    c_left -= 1
                c_right = start_c
                while _is_numeric_cell(ws.Cells(start_r, c_right + 1).Value):
                    c_right += 1
                if c_right > c_left:
                    src_range = f"{_col_index_to_letter(c_left)}{start_r}:{_col_index_to_letter(c_right)}{start_r}"
                    dest = ws.Range(target_cell.upper()) if target_cell else ws.Cells(start_r, c_right + 1)
                    dest.Formula = f"={fn_name}({src_range})"
                    dest.Font.Bold = True
                    ws.Calculate()
                    dest.Select()
                    dest_addr = str(dest.Address).replace("$", "")
                    return f"Calculated {fn_name}({src_range}) in {dest_addr} = {dest.Value}"
                return f"Only a single number ({cur_val}) found at {_col_index_to_letter(start_c)}{start_r}."

            # Case 2: Multi-cell selection
            if target_cell:
                dest = ws.Range(target_cell.upper())
                src_addr = str(sel.Address).replace("$", "")
                dest.Formula = f"={fn_name}({src_addr})"
                dest.Font.Bold = True
                ws.Calculate()
                dest.Select()
                return f"Calculated {fn_name}({src_addr}) in {target_cell.upper()} = {dest.Value}"

            if n_cols == 1:
                # Single column selection: trim trailing empty cells if selection included blank target cell at bottom
                last_num_r = start_r - 1
                first_num_r = None
                for r in range(start_r, start_r + n_rows):
                    if _is_numeric_cell(ws.Cells(r, start_c).Value):
                        if first_num_r is None:
                            first_num_r = r
                        last_num_r = r
                if first_num_r is None:
                    return f"No numeric cells found in selected range {str(sel.Address).replace('$', '')}."
                col_l = _col_index_to_letter(start_c)
                src_range = f"{col_l}{first_num_r}:{col_l}{last_num_r}"
                dest_r = last_num_r + 1
                dest = ws.Cells(dest_r, start_c)
                dest.Formula = f"={fn_name}({src_range})"
                dest.Font.Bold = True
                ws.Calculate()
                dest.Select()
                return f"Calculated {fn_name}({src_range}) in {col_l}{dest_r} = {dest.Value}"

            if n_rows == 1:
                # Single row selection: place formula to the right
                last_num_c = start_c - 1
                first_num_c = None
                for c in range(start_c, start_c + n_cols):
                    if _is_numeric_cell(ws.Cells(start_r, c).Value):
                        if first_num_c is None:
                            first_num_c = c
                        last_num_c = c
                if first_num_c is None:
                    return f"No numeric cells found in selected row {str(sel.Address).replace('$', '')}."
                src_range = f"{_col_index_to_letter(first_num_c)}{start_r}:{_col_index_to_letter(last_num_c)}{start_r}"
                dest_c = last_num_c + 1
                dest = ws.Cells(start_r, dest_c)
                dest.Formula = f"={fn_name}({src_range})"
                dest.Font.Bold = True
                ws.Calculate()
                dest.Select()
                return f"Calculated {fn_name}({src_range}) in {_col_index_to_letter(dest_c)}{start_r} = {dest.Value}"

            # 2D matrix selection: summarize each numeric column cleanly underneath
            for c in range(start_c, start_c + n_cols):
                num_rows_in_col = [r for r in range(start_r, start_r + n_rows) if _is_numeric_cell(ws.Cells(r, c).Value)]
                if num_rows_in_col:
                    col_l = _col_index_to_letter(c)
                    r0, r1 = min(num_rows_in_col), max(num_rows_in_col)
                    dest_r = start_r + n_rows
                    dest = ws.Cells(dest_r, c)
                    dest.Formula = f"={fn_name}({col_l}{r0}:{col_l}{r1})"
                    dest.Font.Bold = True
                    ws.Calculate()
                    results.append(f"{col_l}{dest_r}={dest.Value} ({dest.Formula})")
            if not results:
                return f"No numeric values found in selection {str(sel.Address).replace('$', '')}."
            return f"Calculated {fn_name} for active Excel selection: " + ", ".join(results)
        except Exception as e:
            return f"Excel live calculation failed: {e}"


def _excel_live_update(
    data: Optional[List[List[Any]]] = None,
    cell_updates: Optional[Dict[str, Any]] = None,
    formulas: Optional[List[Dict[str, str]]] = None,
    append_rows: Optional[List[List[Any]]] = None,
    content: str = "",
    start_cell: Optional[str] = None,
    sheet_name: Optional[str] = None,
) -> str:
    if not _IS_WIN:
        return "Live Excel COM editing is supported on Windows only."
    with _com_scope():
        try:
            excel, wb, ws = _get_active_excel_com()
            if sheet_name:
                try:
                    ws = wb.Sheets(sheet_name)
                    ws.Activate()
                except Exception:
                    ws = wb.Sheets.Add(After=wb.Sheets(wb.Sheets.Count))
                    ws.Name = sheet_name[:31]

            touched: List[str] = []
            if cell_updates and isinstance(cell_updates, dict):
                for coord, val in cell_updates.items():
                    c_str = str(coord).upper().strip()
                    ws.Range(c_str).Value = val
                    touched.append(c_str)

            if formulas and isinstance(formulas, list):
                for f_item in formulas:
                    if isinstance(f_item, dict) and f_item.get("cell") and f_item.get("formula"):
                        c_str = str(f_item["cell"]).upper().strip()
                        ws.Range(c_str).Formula = str(f_item["formula"])
                        ws.Range(c_str).Font.Bold = True
                        touched.append(f_str := c_str)

            matrix = append_rows if append_rows else data
            if matrix and isinstance(matrix, list):
                if start_cell:
                    base = ws.Range(str(start_cell).upper().strip())
                    r0, c0 = int(base.Row), int(base.Column)
                elif append_rows and getattr(ws.UsedRange, "Rows", None):
                    ur = ws.UsedRange
                    has_content = any(
                        ur.Cells(r, c).Value is not None
                        for r in range(1, min(ur.Rows.Count, 5) + 1)
                        for c in range(1, min(ur.Columns.Count, 5) + 1)
                    )
                    r0 = (int(ur.Row) + int(ur.Rows.Count)) if has_content else int(excel.ActiveCell.Row or 1)
                    c0 = int(ur.Column) if has_content else int(excel.ActiveCell.Column or 1)
                else:
                    r0 = int(excel.ActiveCell.Row or 1)
                    c0 = int(excel.ActiveCell.Column or 1)

                for r_off, row in enumerate(matrix):
                    row_seq = list(row) if isinstance(row, (list, tuple)) else [row]
                    for c_off, val in enumerate(row_seq):
                        cell = ws.Cells(r0 + r_off, c0 + c_off)
                        if isinstance(val, str) and val.strip().startswith("="):
                            cell.Formula = val.strip()
                        else:
                            cell.Value = val
                end_addr = f"{_col_index_to_letter(c0 + max(0, max(len(r) if isinstance(r, (list, tuple)) else 1 for r in matrix) - 1))}{r0 + len(matrix) - 1}"
                touched.append(f"{_col_index_to_letter(c0)}{r0}:{end_addr}")

            if content and not matrix and not cell_updates and not formulas:
                excel.ActiveCell.Value = content
                touched.append(str(excel.ActiveCell.Address).replace("$", ""))

            ws.Calculate()
            try:
                ws.UsedRange.Columns.AutoFit()
            except Exception:
                pass
            return f"Updated open Excel workbook '{wb.Name}' ({ws.Name}) directly in-place at: {', '.join(touched) or 'ActiveCell'}"
        except Exception as e:
            return f"Excel live update failed: {e}"


def _word_inspect_active() -> str:
    with _com_scope():
        try:
            import win32com.client
            word = win32com.client.GetActiveObject("Word.Application")
            doc = word.ActiveDocument
            sel_text = str(getattr(word.Selection, "Text", "") or "").strip()
            full_text = str(getattr(doc.Content, "Text", "") or "").strip()
            return (
                f"=== Active Word Document: {doc.Name} | Words: {doc.Words.Count} ===\n"
                f"Selection: {sel_text[:300]!r}\n"
                f"Tail Preview:\n{full_text[-900:]}"
            )
        except Exception as e:
            return f"No active Word window found or COM error: {e}"


def _ppt_inspect_active() -> str:
    with _com_scope():
        try:
            import win32com.client
            ppt = win32com.client.GetActiveObject("PowerPoint.Application")
            prs = ppt.ActivePresentation
            cur_idx = 1
            try:
                cur_idx = int(ppt.ActiveWindow.View.Slide.SlideIndex)
            except Exception:
                pass
            slide = prs.Slides(cur_idx)
            texts = []
            for shp in slide.Shapes:
                if shp.HasTextFrame and shp.TextFrame.HasText:
                    t = str(shp.TextFrame.TextRange.Text or "").strip()
                    if t:
                        texts.append(t)
            return (
                f"=== Active PowerPoint: {prs.Name} | Slide {cur_idx}/{prs.Slides.Count} ===\n"
                + ("\n---\n".join(texts) if texts else "(blank slide)")
            )
        except Exception as e:
            return f"No active PowerPoint window found or COM error: {e}"


def _ppt_live_edit(title: str = "", content: str = "", bullets: Optional[List[str]] = None, action: str = "live_insert") -> str:
    with _com_scope():
        try:
            import win32com.client
            ppt = win32com.client.GetActiveObject("PowerPoint.Application")
            prs = ppt.ActivePresentation
            if action in ("add_slide", "new_slide"):
                slide = prs.Slides.Add(prs.Slides.Count + 1, 2)  # ppLayoutText
                if title and slide.Shapes.HasTitle:
                    slide.Shapes.Title.TextFrame.TextRange.Text = str(title)
                body_lines = bullets or ([content] if content else [])
                if body_lines and len(slide.Shapes.Placeholders) >= 2:
                    slide.Shapes.Placeholders(2).TextFrame.TextRange.Text = "\n".join(str(b) for b in body_lines)
                return f"Added Slide {slide.SlideIndex} to active PowerPoint '{prs.Name}'."
            cur_idx = 1
            try:
                cur_idx = int(ppt.ActiveWindow.View.Slide.SlideIndex)
            except Exception:
                pass
            slide = prs.Slides(cur_idx)
            if title and slide.Shapes.HasTitle:
                slide.Shapes.Title.TextFrame.TextRange.Text = str(title)
            body_lines = bullets or ([content] if content else [])
            if body_lines and len(slide.Shapes.Placeholders) >= 2:
                slide.Shapes.Placeholders(2).TextFrame.TextRange.Text = "\n".join(str(b) for b in body_lines)
            return f"Updated Slide {cur_idx} directly inside active PowerPoint '{prs.Name}'."
        except Exception as e:
            return f"PowerPoint live edit failed: {e}"


def _has_open_com_workbook(app: str, filename: Optional[str] = None) -> bool:
    if not _IS_WIN:
        return False
    with _com_scope():
        try:
            import win32com.client
            if app in ("excel", "sheet", "xlsx", "csv"):
                excel = win32com.client.GetActiveObject("Excel.Application")
                if excel and excel.Workbooks.Count > 0 and excel.ActiveWorkbook is not None:
                    if not filename:
                        return True
                    return Path(filename).name.lower() == str(excel.ActiveWorkbook.Name).lower()
            elif app in ("word", "doc", "docx"):
                word = win32com.client.GetActiveObject("Word.Application")
                if word and word.Documents.Count > 0 and word.ActiveDocument is not None:
                    if not filename:
                        return True
                    return Path(filename).name.lower() == str(word.ActiveDocument.Name).lower()
            elif app in ("powerpoint", "ppt", "pptx", "presentation", "slides"):
                ppt = win32com.client.GetActiveObject("PowerPoint.Application")
                if ppt and ppt.Presentations.Count > 0 and ppt.ActivePresentation is not None:
                    if not filename:
                        return True
                    return Path(filename).name.lower() == str(ppt.ActivePresentation.Name).lower()
        except Exception:
            pass
    return False


def live_insert_into_open_office(app: str, content: str = "", cell_updates: Optional[Dict[str, Any]] = None) -> str:
    """Insert text/cells directly into the currently open Word, Excel, or PowerPoint window via COM."""
    if not _IS_WIN:
        return "Live Office COM automation is supported on Windows only."
    if app in ("excel", "sheet", "xlsx", "csv"):
        return _excel_live_update(cell_updates=cell_updates, content=content)
    if app in ("powerpoint", "ppt", "pptx", "presentation", "slides"):
        return _ppt_live_edit(content=content, action="live_insert")
    with _com_scope():
        try:
            import win32com.client
            if app in ("word", "doc", "docx"):
                word = win32com.client.GetActiveObject("Word.Application")
                doc = word.ActiveDocument
                word.Selection.TypeText(str(content or ""))
                return f"Inserted text directly into active Word document: {doc.Name}"
            return f"Live insertion not supported for '{app}'."
        except Exception as e:
            return f"No active {app} window found or COM error: {e}"


def print_office_document(filename: str) -> str:
    """Send a Word, Excel, or PowerPoint document to the default Windows printer."""
    if not _IS_WIN:
        return "Native Office printing is supported on Windows."
    p = _resolve_existing_path(filename)
    if p is None:
        return f"Error: File not found: {filename}"
    try:
        import win32com.client
        ext = p.suffix.lower()
        if ext in (".doc", ".docx"):
            word = win32com.client.Dispatch("Word.Application")
            doc = word.Documents.Open(str(p))
            doc.PrintOut()
            doc.Close(False)
            word.Quit()
        elif ext in (".xls", ".xlsx"):
            excel = win32com.client.Dispatch("Excel.Application")
            wb = excel.Workbooks.Open(str(p))
            wb.PrintOut()
            wb.Close(False)
            excel.Quit()
        elif ext in (".ppt", ".pptx"):
            ppt = win32com.client.Dispatch("PowerPoint.Application")
            prs = ppt.Presentations.Open(str(p), WithWindow=False)
            prs.PrintOut()
            prs.Close()
            ppt.Quit()
        else:
            return f"Unsupported format for printing: {ext}"
        return f"Sent '{p.name}' to default printer."
    except Exception as e:
        return f"Printing failed: {e}"


# ── DISPATCH HANDLER & TOOL DECLARATION ──────────────────────────────────────

def office_suite(
    parameters: dict,
    response=None,
    player=None,
    session_memory=None,
) -> str:
    """Action dispatch for Microsoft Office Suite operations."""
    params = parameters or {}
    app = str(params.get("app", "word")).lower().strip()
    action = str(params.get("action", "create")).lower().strip()

    title = params.get("title", "")
    content = params.get("content", "")
    data = params.get("data")
    formulas = params.get("formulas")
    chart_type = params.get("chart_type")
    slides = params.get("slides")
    topic = params.get("topic")
    filename = params.get("filename") or params.get("path")
    open_after = params.get("open_after", True)

    if player:
        player.write_log(f"[Office] {app} -> {action}")

    try:
        if action in ("inspect_active", "read_active", "guide", "status", "selection"):
            if app in ("excel", "sheet", "xlsx", "csv"):
                return _excel_inspect_active()
            if app in ("word", "doc", "docx"):
                return _word_inspect_active()
            if app in ("powerpoint", "ppt", "pptx", "presentation", "slides"):
                return _ppt_inspect_active()

        if action in ("run_com_script", "run_script", "execute_com"):
            return _run_office_com_script(app, params.get("script") or params.get("code") or content)

        if action in (
            "compact", "compact_column", "remove_blanks", "close_gaps", "pack", "squeeze", "shift_up", "clear_blanks",
            "remove_blank_rows", "delete_blank_rows",
            "filter_copy", "filter_move", "copy_matching", "move_matching", "filter",
            "delete_matching", "remove_matching", "clear_matching",
            "clear", "clear_column", "clear_range",
            "find_replace", "replace_values",
            "format_cells", "style", "highlight", "color", "autofit",
            "fill_formula", "apply_formula", "fill_down", "number_rows",
            "split_column", "split", "merge_columns", "combine_columns",
            "sort", "sort_column", "sort_range", "deduplicate", "unique", "remove_duplicates", "transform",
        ) or (app in ("excel", "sheet", "xlsx", "csv") and action in ("replace", "replace_text") and _has_open_com_workbook("excel", filename)):
            if app not in ("excel", "sheet", "xlsx", "csv"):
                return f"Column transformation action '{action}' is currently supported for Excel only."
            resolved_action = str(params.get("operation") or action).lower().strip() if action == "transform" else action
            return _excel_transform_column(
                action=resolved_action,
                source_col=params.get("source_col") or params.get("start_cell"),
                target_col=params.get("target_col") or params.get("target_cell"),
                match_value=params.get("match_value"),
                condition=str(params.get("condition") or "=="),
                start_row=params.get("start_row"),
                move=params.get("move"),
                compact_source=params.get("compact_source"),
                sort_order=str(params.get("sort_order") or "asc"),
                sheet_name=params.get("sheet_name"),
                scope=str(params.get("scope") or "column"),
                delimiter=params.get("delimiter"),
                formula=params.get("formula"),
                content=content,
                replacements=params.get("replacements"),
                color=params.get("color"),
                bold=params.get("bold"),
                number_format=params.get("number_format"),
            )

        if action in ("auto_sum", "sum", "sum_selection", "calculate", "formula_selection", "average", "avg", "count", "min", "max"):
            op = params.get("operation") or (action if action in ("average", "avg", "count", "min", "max") else "sum")
            return _excel_auto_calculate_selection(
                operation=str(op),
                target_cell=params.get("target_cell"),
                formula_override=params.get("formula"),
                source_col=params.get("source_col"),
            )

        if action in ("live_insert", "type_active", "insert_active", "live_edit"):
            if app in ("excel", "sheet", "xlsx", "csv"):
                return _excel_live_update(
                    data=data,
                    cell_updates=params.get("cell_updates"),
                    formulas=formulas,
                    append_rows=params.get("append_rows"),
                    content=content,
                    start_cell=params.get("start_cell"),
                    sheet_name=params.get("sheet_name"),
                )
            if app in ("powerpoint", "ppt", "pptx", "presentation", "slides"):
                return _ppt_live_edit(title=title or topic or "", content=content, bullets=params.get("bullets"), action=action)
            return live_insert_into_open_office(app, content=content, cell_updates=params.get("cell_updates"))

        if action in ("print",):
            return print_office_document(filename)

        # 1. WORD DISPATCH
        if app in ("word", "doc", "docx"):
            if action in ("append", "edit", "replace", "replace_text") and _has_open_com_workbook("word", filename):
                if action in ("replace", "replace_text") and params.get("replacements"):
                    with _com_scope():
                        import win32com.client
                        word = win32com.client.GetActiveObject("Word.Application")
                        doc = word.ActiveDocument
                        cnt = 0
                        for k, v in (params.get("replacements") or {}).items():
                            find = word.Selection.Find
                            find.ClearFormatting()
                            if find.Execute(FindText=str(k), ReplaceWith=str(v), Replace=2):
                                cnt += 1
                        return f"Replaced placeholders inside open Word document '{doc.Name}' ({cnt} rules processed)."
                text_to_add = content or (title or "")
                if params.get("bullets"):
                    text_to_add = (text_to_add + "\n" if text_to_add else "") + "\n".join(f"• {b}" for b in params["bullets"])
                return live_insert_into_open_office("word", content=text_to_add)
            if action in ("create", "create_document", "new"):
                if not filename and not params.get("template") and not params.get("create_new") and _has_open_com_workbook("word"):
                    text_to_add = content or (title or "")
                    if params.get("bullets"):
                        text_to_add = (text_to_add + "\n" if text_to_add else "") + "\n".join(f"• {b}" for b in params["bullets"])
                    if text_to_add:
                        return live_insert_into_open_office("word", content=text_to_add)
                return create_word_document(
                    title=title or topic or "",
                    content=content,
                    headings=params.get("headings"),
                    table_data=data,
                    bullets=params.get("bullets"),
                    template=params.get("template"),
                    page_size=params.get("page_size"),
                    margin_inches=params.get("margin_inches"),
                    font_name=params.get("font_name"),
                    font_size=params.get("font_size"),
                    align=params.get("align"),
                    header_text=params.get("header_text"),
                    footer_text=params.get("footer_text"),
                    page_numbers=bool(params.get("page_numbers", False)),
                    image_path=params.get("image_path"),
                    filename=filename,
                    open_after=open_after,
                )
            if action in ("read", "read_document"):
                return read_word_document(filename)
            if action in ("append", "edit"):
                return append_word_document(
                    filename=filename,
                    title=title,
                    content=content,
                    headings=params.get("headings"),
                    bullets=params.get("bullets"),
                    table_data=data,
                    image_path=params.get("image_path"),
                    font_name=params.get("font_name"),
                    font_size=params.get("font_size"),
                    align=params.get("align"),
                    open_after=open_after,
                )
            if action in ("replace", "replace_text", "fill_template"):
                return replace_word_text(
                    filename=filename,
                    replacements=params.get("replacements") or {},
                    output_filename=params.get("output_path"),
                    open_after=open_after,
                )
            if action in ("pdf", "save_pdf", "export_pdf"):
                return convert_office_to_pdf(filename, params.get("output_path"))
            if action in ("open", "launch"):
                p = _resolve_existing_path(filename) or Path(filename).expanduser().resolve()
                _launch_file(p)
                return f"Opened Word document: {p}"

        # 2. EXCEL DISPATCH
        if app in ("excel", "sheet", "xlsx", "csv"):
            if action in ("edit", "append", "append_row", "update_cell", "formula") and _has_open_com_workbook("excel", filename):
                return _excel_live_update(
                    data=data,
                    cell_updates=params.get("cell_updates"),
                    formulas=formulas,
                    append_rows=params.get("append_rows"),
                    content=content,
                    start_cell=params.get("start_cell"),
                    sheet_name=params.get("sheet_name"),
                )
            if action in ("create", "create_sheet", "new", "workbook"):
                if (
                    not filename
                    and not params.get("template")
                    and not params.get("sheets")
                    and not params.get("create_new")
                    and _has_open_com_workbook("excel")
                ):
                    return _excel_live_update(
                        data=data,
                        cell_updates=params.get("cell_updates"),
                        formulas=formulas,
                        append_rows=params.get("append_rows"),
                        content=content,
                        start_cell=params.get("start_cell"),
                        sheet_name=params.get("sheet_name"),
                    )
                return create_excel_workbook(
                    sheet_title=title or "Data",
                    data=data,
                    formulas=formulas,
                    chart_type=chart_type,
                    sheets=params.get("sheets"),
                    template=params.get("template"),
                    currency_cols=params.get("currency_cols"),
                    currency_symbol=params.get("currency_symbol", "৳"),
                    highlight_rules=params.get("highlight_rules"),
                    filename=filename,
                    open_after=open_after,
                )
            if action in ("read", "read_sheet"):
                return read_excel_workbook(
                    filename=filename,
                    sheet_name=params.get("sheet_name"),
                    max_rows=int(params.get("max_rows", 100)),
                )
            if action in ("edit", "append", "append_row", "update_cell", "add_sheet"):
                return edit_excel_workbook(
                    filename=filename,
                    sheet_name=params.get("sheet_name"),
                    cell_updates=params.get("cell_updates"),
                    append_rows=params.get("append_rows") or data,
                    add_sheet=params.get("add_sheet") or (title if action == "add_sheet" else None),
                    open_after=open_after,
                )
            if action in ("from_csv", "to_csv"):
                return convert_csv_excel(
                    filename=filename,
                    output_filename=params.get("output_path"),
                    to_csv=(action == "to_csv"),
                    open_after=open_after,
                )
            if action in ("pdf", "save_pdf", "export_pdf"):
                return convert_office_to_pdf(filename, params.get("output_path"))
            if action in ("open", "launch"):
                p = _resolve_existing_path(filename) or Path(filename).expanduser().resolve()
                _launch_file(p)
                return f"Opened Excel workbook: {p}"

        # 3. POWERPOINT DISPATCH
        if app in ("powerpoint", "ppt", "pptx", "presentation", "slides"):
            if action in ("add_slide", "edit", "append") and _has_open_com_workbook("powerpoint", filename):
                return _ppt_live_edit(
                    title=title or topic or "",
                    content=content,
                    bullets=params.get("bullets"),
                    action="add_slide" if action == "add_slide" else "live_insert",
                )
            if action in ("create", "create_presentation", "new", "slides"):
                return create_powerpoint_presentation(
                    title=title or topic or "Presentation",
                    subtitle=params.get("subtitle"),
                    slides=slides,
                    topic=topic,
                    num_slides=int(params.get("num_slides", 5)),
                    theme=params.get("theme", "corporate_blue"),
                    template=params.get("template"),
                    filename=filename,
                    open_after=open_after,
                )
            if action in ("read", "read_slides"):
                return read_powerpoint_presentation(filename)
            if action in ("add_slide", "edit", "append"):
                return add_slides_to_powerpoint(
                    filename=filename,
                    slides=slides or [],
                    theme=params.get("theme"),
                    open_after=open_after,
                )
            if action in ("pdf", "save_pdf", "export_pdf"):
                return convert_office_to_pdf(filename, params.get("output_path"))
            if action in ("open", "launch"):
                p = _resolve_existing_path(filename) or Path(filename).expanduser().resolve()
                _launch_file(p)
                return f"Opened PowerPoint presentation: {p}"

        if action in ("pdf", "convert_pdf"):
            return convert_office_to_pdf(filename, params.get("output_path"))

        return f"Unknown app '{app}' or action '{action}' for office_suite."
    except Exception as e:
        return f"Office Suite Error: {e}"


TOOL = {
    "name": "office_suite",
    "description": (
        "Complete Microsoft Office Suite Master Engine (Word, Excel, PowerPoint) with LIVE ACTIVE WINDOW COM CONTROL: "
        "CRITICAL IN-PLACE RULE: Whenever Word, Excel, or PowerPoint is ALREADY open on screen or the user says 'here', 'selected cells', 'calculate sum', 'remove blank gaps', 'in this sheet', "
        "DO NOT create a new duplicate file — call action='inspect_active' to read the open workbook/selection, "
        "action='auto_sum' (or 'average'/'count'/'min'/'max') to compute formulas directly on the user's selected cells or source_col, "
        "action='filter_copy' / 'filter_move' (auto-compacts source column by default) / 'compact' (or 'remove_blanks' / 'close_gaps' / 'remove_blank_rows') / 'delete_matching' / 'replace' / 'sort' / 'deduplicate' / 'fill_formula' / 'split_column' / 'merge_columns' / 'format_cells' for live sheet editing, "
        "action='live_edit'/'live_insert' WITHOUT filename to update the already open document directly in-place, "
        "OR action='run_com_script' to execute custom validated Python COM code directly against live excel/wb/ws, word/doc, or ppt/prs objects for ANY complex requirement! "
        "1. Microsoft Word (app='word'): inspect_active, live_insert, edit/append in-place, run_com_script, or create templates/documents, replace placeholders, read, export PDF, print. "
        "2. Microsoft Excel (app='excel'): inspect_active (full Sheet Preview with column-row coords like P2=3000), auto_sum / average / count / min / max, filter_copy / filter_move / compact / remove_blanks / delete_matching / replace / sort / deduplicate / fill_formula / split_column / merge_columns / format_cells / clear, live_edit, run_com_script, or create/read/edit workbooks & charts. "
        "3. Microsoft PowerPoint (app='powerpoint'): inspect_active, live_insert/add_slide on open deck, run_com_script, or create/read themed presentations."
    ),
    "parameters": {
        "type": "OBJECT",
        "properties": {
            "app": {"type": "STRING", "description": "word | excel | powerpoint"},
            "action": {
                "type": "STRING",
                "description": "inspect_active | auto_sum | average | count | min | max | filter_copy | filter_move | compact | remove_blanks | remove_blank_rows | delete_matching | clear | replace | fill_formula | number_rows | split_column | merge_columns | format_cells | sort | deduplicate | run_com_script | live_edit | live_insert | create | read | append | edit | update_cell | append_row | add_sheet | add_slide | from_csv | to_csv | open | pdf | print",
            },
            "operation": {"type": "STRING", "description": "Calculation or transform operation e.g. sum | average | count | min | max | filter_copy | filter_move | compact | sort | deduplicate"},
            "script": {"type": "STRING", "description": "Python COM automation script for action='run_com_script' (runs in-process with excel/wb/ws/selection/active_cell, word/doc, or ppt/prs pre-bound)"},
            "source_col": {"type": "STRING", "description": "Source Excel column letter or cell ref e.g. 'P', 'P2', or 'all' (for compact/remove_blanks); comma-separated 'A,B' for merge_columns"},
            "target_col": {"type": "STRING", "description": "Destination Excel column letter or cell ref e.g. 'S' or 'S1'"},
            "match_value": {"type": "STRING", "description": "Value (or expression like '>=3000') to match when filtering/deleting/replacing/highlighting rows e.g. '3000'"},
            "condition": {"type": "STRING", "description": "Filter operator: == | != | > | >= | < | <= | contains | not_contains | startswith | empty | not_empty"},
            "move": {"type": "BOOLEAN", "description": "If true on filter, removes matched values from source_col after copying to target_col"},
            "compact_source": {"type": "BOOLEAN", "description": "On filter_move defaults TRUE (shifts remaining values up to leave NO blank gaps); set false only if blank gaps should stay"},
            "scope": {"type": "STRING", "description": "'column' (default) | 'row' (for deleting whole worksheet rows in remove_blank_rows / delete_matching)"},
            "delimiter": {"type": "STRING", "description": "Delimiter for split_column or merge_columns (e.g. ',' or ' ')"},
            "color": {"type": "STRING", "description": "Fill color for format_cells/highlight e.g. 'yellow', 'red', 'green', '#FFEB9C'"},
            "bold": {"type": "BOOLEAN", "description": "Set bold font in format_cells"},
            "number_format": {"type": "STRING", "description": "Excel NumberFormat string e.g. '#,##0.00' or '৳#,##0'"},
            "sort_order": {"type": "STRING", "description": "Sort direction: asc | desc"},
            "start_row": {"type": "INTEGER", "description": "Optional 1-based starting row for Excel column transform"},
            "target_cell": {"type": "STRING", "description": "Optional destination cell for formula e.g. 'B12'"},
            "start_cell": {"type": "STRING", "description": "Optional top-left start cell for live_edit data e.g. 'A1'"},
            "formula": {"type": "STRING", "description": "Optional explicit Excel formula e.g. '=SUM(B2:B10)'"},
            "create_new": {"type": "BOOLEAN", "description": "Set true ONLY when user explicitly wants a brand-new separate file instead of editing an open workbook"},
            "title": {"type": "STRING", "description": "Document, sheet, or presentation title"},
            "content": {"type": "STRING", "description": "Body text for Word or live_insert"},
            "topic": {"type": "STRING", "description": "Topic for PowerPoint generation or Word document"},
            "template": {
                "type": "STRING",
                "description": "Built-in template: leave_application | official_notice | legal_notice | court_petition | assignment_cover | cv_resume | invoice_letter | student_marksheet | expense_budget | invoice | attendance | academic_defense | business_pitch",
            },
            "page_size": {"type": "STRING", "description": "Word page size: a4 | legal | letter"},
            "font_name": {"type": "STRING", "description": "Font e.g. Nikosh, Kalpurush, Times New Roman, Calibri"},
            "font_size": {"type": "INTEGER", "description": "Font size in points (e.g. 12)"},
            "align": {"type": "STRING", "description": "left | center | right | justify"},
            "header_text": {"type": "STRING", "description": "Word page header text"},
            "footer_text": {"type": "STRING", "description": "Word page footer text"},
            "page_numbers": {"type": "BOOLEAN", "description": "Include automatic page numbers in Word footer"},
            "bullets": {"type": "ARRAY", "description": "Bullet points list for Word", "items": {"type": "STRING"}},
            "replacements": {"type": "OBJECT", "description": "Placeholder map for Word replace action e.g. {'[Name]': 'Karim'}"},
            "image_path": {"type": "STRING", "description": "Optional image path to insert into Word or PowerPoint"},
            "data": {
                "type": "ARRAY",
                "description": "2D matrix for Excel sheets or Word tables",
                "items": {"type": "ARRAY", "items": {"type": "STRING"}},
            },
            "formulas": {"type": "ARRAY", "description": "Excel formulas [{'cell': 'B10', 'formula': '=SUM(B2:B9)'}]", "items": {"type": "OBJECT"}},
            "chart_type": {"type": "STRING", "description": "bar | column | line | pie"},
            "sheets": {"type": "ARRAY", "description": "Multi-sheet definitions for Excel", "items": {"type": "OBJECT"}},
            "sheet_name": {"type": "STRING", "description": "Target worksheet name for read/edit"},
            "cell_updates": {"type": "OBJECT", "description": "Map of cell->value for Excel e.g. {'B5': 500}"},
            "currency_cols": {"type": "ARRAY", "description": "1-based column indices to format as currency", "items": {"type": "INTEGER"}},
            "currency_symbol": {"type": "STRING", "description": "Currency symbol (default '৳')"},
            "highlight_rules": {"type": "ARRAY", "description": "Conditional highlight rules e.g. [{'col': 3, 'lt': 33, 'color': 'FFC7CE'}]", "items": {"type": "OBJECT"}},
            "slides": {"type": "ARRAY", "description": "Slide dicts [{'title': '...', 'bullets': [...], 'speaker_notes': '...'}]", "items": {"type": "OBJECT"}},
            "num_slides": {"type": "INTEGER", "description": "Number of slides to generate from topic (default 5)"},
            "theme": {"type": "STRING", "description": "PowerPoint theme: corporate_blue | academic_teal | modern_dark | minimal_light"},
            "filename": {"type": "STRING", "description": "Filename or path"},
            "output_path": {"type": "STRING", "description": "Optional output path for pdf/replace/csv"},
            "open_after": {"type": "BOOLEAN", "description": "Open file in Office on screen (default true)"},
        },
        "required": ["app"],
    },
    "handler": office_suite,
}
