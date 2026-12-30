#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "python-docx>=1.1.0",
# ]
# ///
"""
Generate Bar-Ilan University formatted English Curriculum Vitae (.docx)
from a structured candidate JSON file.

Usage:
    uv run generate_english_cv.py candidate_data.json output_english_cv.docx
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor


FONT_NAME = "Times New Roman"


def set_cell_padding(cell, top=80, bottom=80, left=120, right=120):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_table_borders(table, color="000000", sz="4"):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:bottom w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:right w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideH w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f'  <w:insideV w:val="single" w:sz="{sz}" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def add_page_number_field(paragraph):
    run = paragraph.add_run()
    run.font.name = FONT_NAME
    run.font.size = Pt(11)
    fldChar1 = OxmlElement("w:fldChar")
    fldChar1.set(qn("w:fldCharType"), "begin")
    instrText = OxmlElement("w:instrText")
    instrText.set(qn("xml:space"), "preserve")
    instrText.text = "PAGE"
    fldChar2 = OxmlElement("w:fldChar")
    fldChar2.set(qn("w:fldCharType"), "separate")
    fldChar3 = OxmlElement("w:fldChar")
    fldChar3.set(qn("w:fldCharType"), "end")
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def configure_header(header, left_text: str, right_text: str):
    p = header.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.tab_stops.add_tab_stop(Cm(16.0), WD_TAB_ALIGNMENT.RIGHT)
    r_left = p.add_run(left_text)
    r_left.bold = True
    r_left.italic = True
    r_left.font.name = FONT_NAME
    r_left.font.size = Pt(11)

    p.add_run("\t")

    r_right = p.add_run(right_text)
    r_right.bold = True
    r_right.font.name = FONT_NAME
    r_right.font.size = Pt(11)


def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:cantSplit")) is None:
        trPr.append(OxmlElement("w:cantSplit"))


def set_row_header(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn("w:tblHeader")) is None:
        trPr.append(OxmlElement("w:tblHeader"))


def format_table_keep_together(table, has_header_row: bool = True):
    """Prevent rows from splitting across pages and glue header/first row to preceding heading."""
    for row in table.rows:
        set_row_cant_split(row)
    if has_header_row and len(table.rows) > 1:
        set_row_header(table.rows[0])
        for cell in table.rows[0].cells:
            for p in cell.paragraphs:
                p.paragraph_format.keep_with_next = True
                p.paragraph_format.keep_together = True
    elif len(table.rows) == 1:
        for cell in table.rows[0].cells:
            for p in cell.paragraphs:
                p.paragraph_format.keep_together = True


def add_section_heading(doc: Document, title: str, centered: bool = False, space_before: int = 12):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER if centered else WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.keep_together = True
    run = p.add_run(title)
    run.bold = True
    run.underline = True
    run.font.name = FONT_NAME
    run.font.size = Pt(12)
    return p


def add_subheading(doc: Document, title: str, underline: bool = True, bold: bool = True, space_before: int = 6):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    p.paragraph_format.keep_together = True
    run = p.add_run(title)
    run.bold = bold
    run.underline = underline
    run.font.name = FONT_NAME
    run.font.size = Pt(11)
    return p


def add_body(
    doc: Document,
    text: str,
    space_after: int = 4,
    italic: bool = False,
    bold: bool = False,
    keep_with_next: bool = False,
):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(0)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.keep_together = True
    if keep_with_next:
        p.paragraph_format.keep_with_next = True
    run = p.add_run(text)
    run.font.name = FONT_NAME
    run.font.size = Pt(11)
    run.italic = italic
    run.bold = bold
    return p


def fill_cell(cell, text: str, bold: bool = False, underline: bool = False, align=WD_ALIGN_PARAGRAPH.LEFT, size: int = 11):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    run = p.add_run(text)
    run.bold = bold
    run.underline = underline
    run.font.name = FONT_NAME
    run.font.size = Pt(size)
    set_cell_padding(cell)


def parse_pub_item(item: Any) -> dict[str, str]:
    if isinstance(item, str):
        return {"citation": item.strip(), "url": "", "isi_ranking": "", "sjr_ranking": "", "journal_ranking": "", "contribution": ""}
    return {
        "citation": str(item.get("citation", "")).strip(),
        "url": str(item.get("url", "")).strip(),
        "isi_ranking": str(item.get("isi_ranking", "")).strip(),
        "sjr_ranking": str(item.get("sjr_ranking", "")).strip(),
        "journal_ranking": str(item.get("journal_ranking", "")).strip(),
        "contribution": str(item.get("contribution", "")).strip(),
    }


def render_pub_entry(doc: Document, counter: int, item: Any, include_rankings_and_contribution: bool = True):
    parsed = parse_pub_item(item)
    cit = parsed["citation"]
    if not cit:
        return False

    entry_paras = []

    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Cm(0.75)
    p.paragraph_format.first_line_indent = Cm(-0.75)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(1)
    p.paragraph_format.keep_together = True
    r = p.add_run(f"{counter}. {cit}")
    r.font.name = FONT_NAME
    r.font.size = Pt(11)
    entry_paras.append(p)

    if parsed["url"]:
        p_url = doc.add_paragraph()
        p_url.paragraph_format.left_indent = Cm(0.75)
        p_url.paragraph_format.space_before = Pt(0)
        p_url.paragraph_format.space_after = Pt(1)
        p_url.paragraph_format.keep_together = True
        r_lbl = p_url.add_run("Link: ")
        r_lbl.bold = True
        r_lbl.font.name = FONT_NAME
        r_lbl.font.size = Pt(9.5)
        r_url = p_url.add_run(parsed["url"])
        r_url.font.name = FONT_NAME
        r_url.font.size = Pt(9.5)
        r_url.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)
        entry_paras.append(p_url)

    if include_rankings_and_contribution:
        rank_parts = []
        if parsed["isi_ranking"]:
            rank_parts.append(f"ISI (Web of Science): {parsed['isi_ranking']}")
        if parsed["sjr_ranking"]:
            rank_parts.append(f"SJR: {parsed['sjr_ranking']}")
        if not rank_parts and parsed["journal_ranking"]:
            rank_parts.append(parsed["journal_ranking"])
        if rank_parts:
            p_rk = doc.add_paragraph()
            p_rk.paragraph_format.left_indent = Cm(0.75)
            p_rk.paragraph_format.space_before = Pt(0)
            p_rk.paragraph_format.space_after = Pt(1)
            p_rk.paragraph_format.keep_together = True
            r_rk = p_rk.add_run("  |  ".join(rank_parts))
            r_rk.font.name = FONT_NAME
            r_rk.font.size = Pt(9.5)
            r_rk.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)
            entry_paras.append(p_rk)

        if parsed["contribution"]:
            p_c = doc.add_paragraph()
            p_c.paragraph_format.left_indent = Cm(0.75)
            p_c.paragraph_format.space_before = Pt(0)
            p_c.paragraph_format.space_after = Pt(3)
            p_c.paragraph_format.keep_together = True
            r_cl = p_c.add_run("My contribution: ")
            r_cl.bold = True
            r_cl.italic = True
            r_cl.font.name = FONT_NAME
            r_cl.font.size = Pt(10)
            r_ct = p_c.add_run(parsed["contribution"])
            r_ct.font.name = FONT_NAME
            r_ct.font.size = Pt(10)
            entry_paras.append(p_c)

    # Keep all lines of a single publication entry together on the same page
    for ep in entry_paras[:-1]:
        ep.paragraph_format.keep_with_next = True

    return True


def add_pub_category(
    doc: Document,
    title: str,
    items: list[Any],
    accepted_items: list[Any] | None = None,
    starred: bool = False,
    include_rankings_and_contribution: bool = True,
):
    accepted_items = accepted_items or []
    if not items and not accepted_items:
        return

    heading = f"{title} *" if (starred and accepted_items) else title
    add_subheading(doc, heading, underline=True, bold=True, space_before=8)

    counter = 1
    for item in items:
        if render_pub_entry(doc, counter, item, include_rankings_and_contribution):
            counter += 1

    if accepted_items:
        add_subheading(doc, "*ACCEPTED FOR PUBLICATION", underline=True, bold=True, space_before=4)
        for item in accepted_items:
            if render_pub_entry(doc, counter, item, include_rankings_and_contribution):
                counter += 1


def build_english_cv(data: dict[str, Any], output_path: Path, include_rankings_and_contribution: bool = True):
    doc = Document()

    # Page setup: A4
    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.2)
    section.bottom_margin = Cm(2.2)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)
    section.different_first_page_header_footer = True

    meta = data.get("meta", {})
    personal = data.get("personal", {})

    title_prefix = meta.get("current_title_prefix", "Dr.").strip()
    name_en = personal.get("name_en", "").strip()
    date_en = meta.get("date_english", "").strip()
    full_date_en = meta.get("full_date_english", date_en).strip()
    header_left = f"{title_prefix} {name_en}" if name_en else title_prefix

    configure_header(section.first_page_header, header_left, date_en)
    configure_header(section.header, header_left, date_en)

    # Page number in footer starting page 2
    footer_p = section.footer.paragraphs[0]
    footer_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    add_page_number_field(footer_p)

    # Normal style default
    normal_style = doc.styles["Normal"]
    normal_style.font.name = FONT_NAME
    normal_style.font.size = Pt(11)

    # --- Page 1 Title Block ---
    p_univ = doc.add_paragraph()
    p_univ.paragraph_format.space_before = Pt(0)
    p_univ.paragraph_format.space_after = Pt(4)
    p_univ.paragraph_format.tab_stops.add_tab_stop(Cm(16.0), WD_TAB_ALIGNMENT.RIGHT)
    r1 = p_univ.add_run("BAR-ILAN UNIVERSITY")
    r1.bold = True
    r1.font.name = FONT_NAME
    r1.font.size = Pt(12)
    p_univ.add_run("\t")
    faculty_en = meta.get("faculty_en", "SOCIAL SCIENCES").strip().upper()
    if faculty_en.startswith("FACULTY OF "):
        faculty_en = faculty_en[len("FACULTY OF "):].strip()
    r2 = p_univ.add_run(f"FACULTY OF {faculty_en}")
    r2.bold = True
    r2.font.name = FONT_NAME
    r2.font.size = Pt(12)

    dept_en = meta.get("department_en", "").strip()
    if dept_en.lower().startswith("department of "):
        dept_en = dept_en[len("department of "):].strip()
    title_lines = [
        f"DEPARTMENT OF – {dept_en}",
        "CURRICULUM VITAE",
        f"Name: {name_en}",
    ]
    if full_date_en:
        title_lines.append(full_date_en)
    for line in title_lines:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(2)
        p.paragraph_format.space_after = Pt(4)
        r = p.add_run(line)
        r.bold = True
        r.font.name = FONT_NAME
        r.font.size = Pt(12)

    # --- PERSONAL DATA ---
    add_section_heading(doc, "PERSONAL DATA", space_before=6)
    pd_rows = [
        ("Address:", personal.get("address_en", "")),
        ("Tel:", personal.get("tel", "")),
        ("E-mail:", personal.get("email", "")),
        ("I.D :", personal.get("id_number", "")),
        ("Place of Birth:", personal.get("place_of_birth_en", "")),
        ("Date of Birth:", personal.get("date_of_birth", "")),
        ("Marital Status:", personal.get("marital_status_en", "")),
    ]
    tbl_pd = doc.add_table(rows=len(pd_rows), cols=2)
    tbl_pd.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_pd)
    for idx, (label, val) in enumerate(pd_rows):
        tbl_pd.rows[idx].cells[0].width = Cm(4.2)
        tbl_pd.rows[idx].cells[1].width = Cm(11.8)
        fill_cell(tbl_pd.rows[idx].cells[0], label, bold=True)
        fill_cell(tbl_pd.rows[idx].cells[1], str(val or ""))
    format_table_keep_together(tbl_pd, has_header_row=False)

    # --- EDUCATION ---
    add_section_heading(doc, "EDUCATION", space_before=12)
    edu = data.get("education", {})
    degrees = edu.get("degrees", [])
    postdoc = edu.get("postdoc", {})
    has_postdoc = bool(postdoc and postdoc.get("exists"))

    total_edu_rows = 1 + max(len(degrees), 1) + 2 + (1 if has_postdoc else 0)
    tbl_edu = doc.add_table(rows=total_edu_rows, cols=3)
    tbl_edu.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl_edu)

    headers = ("Year", "Degree", "Institution")
    col_widths = (Cm(3.2), Cm(4.0), Cm(8.8))
    for c_idx, h in enumerate(headers):
        tbl_edu.rows[0].cells[c_idx].width = col_widths[c_idx]
        fill_cell(tbl_edu.rows[0].cells[c_idx], h, bold=True)

    r_idx = 1
    for deg in degrees:
        for c_idx, key in enumerate(("year", "degree_en", "institution_en")):
            tbl_edu.rows[r_idx].cells[c_idx].width = col_widths[c_idx]
            fill_cell(tbl_edu.rows[r_idx].cells[c_idx], str(deg.get(key, "")))
        r_idx += 1
    if not degrees:
        r_idx += 1

    # THESIS row
    row_th = tbl_edu.rows[r_idx]
    row_th.cells[0].width = col_widths[0]
    fill_cell(row_th.cells[0], "THESIS:", bold=True, underline=True)
    merged_th = row_th.cells[1].merge(row_th.cells[2])
    fill_cell(merged_th, edu.get("phd_thesis_en", ""))
    r_idx += 1

    # SUPERVISOR row
    row_sup = tbl_edu.rows[r_idx]
    row_sup.cells[0].width = col_widths[0]
    fill_cell(row_sup.cells[0], "SUPERVISOR:", bold=True, underline=True)
    merged_sup = row_sup.cells[1].merge(row_sup.cells[2])
    fill_cell(merged_sup, edu.get("phd_supervisor_en", ""))
    r_idx += 1

    # Optional Post-Doctoral row (deleted if none!)
    if has_postdoc:
        row_pd = tbl_edu.rows[r_idx]
        row_pd.cells[0].width = col_widths[0]
        fill_cell(row_pd.cells[0], "Post-Doctoral:", bold=True)
        merged_pd = row_pd.cells[1].merge(row_pd.cells[2])
        pd_parts = [
            p for p in (
                postdoc.get("years", ""),
                postdoc.get("institution_en", ""),
                postdoc.get("department_en", ""),
                f"Host/Supervisor: {postdoc.get('supervisor_en')}" if postdoc.get("supervisor_en") else "",
            )
            if p
        ]
        fill_cell(merged_pd, ", ".join(pd_parts))
    format_table_keep_together(tbl_edu, has_header_row=True)

    # --- ACADEMIC AFFILIATIONS/APPOINTMENTS ---
    appts = data.get("appointments", {}).get("academic_en", [])
    if appts:
        add_section_heading(doc, "ACADEMIC AFFILIATIONS/APPOINTMENTS", space_before=12)
        tbl_app = doc.add_table(rows=1 + len(appts), cols=3)
        tbl_app.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(tbl_app)
        app_widths = (Cm(3.2), Cm(9.3), Cm(3.5))
        for c_idx, h in enumerate(("Year", "Appointment", "Work Percentage")):
            tbl_app.rows[0].cells[c_idx].width = app_widths[c_idx]
            fill_cell(tbl_app.rows[0].cells[c_idx], h, bold=True)
        for idx, app in enumerate(appts, start=1):
            vals = (app.get("year", ""), app.get("appointment", ""), app.get("work_percentage", ""))
            for c_idx, val in enumerate(vals):
                tbl_app.rows[idx].cells[c_idx].width = app_widths[c_idx]
                fill_cell(tbl_app.rows[idx].cells[c_idx], str(val))
        format_table_keep_together(tbl_app, has_header_row=True)

    # --- SUPERVISION OF GRADUATE STUDENTS ---
    sup = data.get("supervision", {})
    ma_past = sup.get("ma_past", [])
    ma_current = sup.get("ma_current", [])
    phd_past = sup.get("phd_past", [])
    phd_current = sup.get("phd_current", [])

    def render_student_group(group_title: str, past: list[dict], current: list[dict]):
        if not past and not current:
            return
        add_subheading(doc, group_title, underline=True, bold=True, space_before=6)
        if past:
            add_subheading(doc, "Previous:", underline=True, bold=False, space_before=3)
            t = doc.add_table(rows=1 + len(past), cols=4)
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            set_table_borders(t)
            ws = (Cm(3.8), Cm(6.7), Cm(2.0), Cm(3.5))
            for ci, h in enumerate(("Student Name", "Thesis / Dissertation Topic", "Year", "Co-Supervisor")):
                t.rows[0].cells[ci].width = ws[ci]
                fill_cell(t.rows[0].cells[ci], h, bold=True, size=10)
            for ri, st in enumerate(past, start=1):
                vals = (
                    st.get("student_en", ""),
                    st.get("topic_en", ""),
                    str(st.get("year", "")),
                    st.get("co_supervisor_en", "") or "—",
                )
                for ci, val in enumerate(vals):
                    t.rows[ri].cells[ci].width = ws[ci]
                    fill_cell(t.rows[ri].cells[ci], val, size=10)
            format_table_keep_together(t, has_header_row=True)

        if current:
            add_subheading(doc, "Current:", underline=True, bold=False, space_before=4)
            t = doc.add_table(rows=1 + len(current), cols=3)
            t.alignment = WD_TABLE_ALIGNMENT.CENTER
            set_table_borders(t)
            ws = (Cm(4.2), Cm(8.3), Cm(3.5))
            for ci, h in enumerate(("Student Name", "Thesis / Dissertation Topic", "Co-Supervisor")):
                t.rows[0].cells[ci].width = ws[ci]
                fill_cell(t.rows[0].cells[ci], h, bold=True, size=10)
            for ri, st in enumerate(current, start=1):
                vals = (
                    st.get("student_en", ""),
                    st.get("topic_en", ""),
                    st.get("co_supervisor_en", "") or "—",
                )
                for ci, val in enumerate(vals):
                    t.rows[ri].cells[ci].width = ws[ci]
                    fill_cell(t.rows[ri].cells[ci], val, size=10)
            format_table_keep_together(t, has_header_row=True)

    if any((ma_past, ma_current, phd_past, phd_current)):
        add_section_heading(doc, "SUPERVISION OF GRADUATE STUDENTS", space_before=12)
        render_student_group("M.A. Students:", ma_past, ma_current)
        render_student_group("Ph.D. Students:", phd_past, phd_current)

    # --- AWARDS / HONORS ---
    awards = data.get("awards_honors", {}).get("en", [])
    if awards:
        add_section_heading(doc, "AWARDS / HONORS", space_before=12)
        for aw in awards:
            add_body(doc, f"•  {aw}", space_after=2)

    # --- GRANTS (competitive only, NO unfunded grants in English CV) ---
    grants_data = data.get("grants", {})
    grants_until = grants_data.get("until_last_promotion", [])
    grants_since = grants_data.get("since_last_promotion", [])
    grants_legacy = grants_data.get("awarded", [])
    proc_type = meta.get("procedure_type", "promotion")
    split_by_promotion = proc_type in ("promotion", "promotion_and_tenure")

    def render_grants_table(rows_list: list[dict[str, Any]]):
        if not rows_list:
            return
        tbl_gr = doc.add_table(rows=1 + len(rows_list), cols=4)
        tbl_gr.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_table_borders(tbl_gr)
        gr_widths = (Cm(2.2), Cm(7.6), Cm(3.2), Cm(3.0))
        for c_idx, h in enumerate(("Year", "Foundation, Title & PI / Partners", "Total Amount", "My Share (%)")):
            tbl_gr.rows[0].cells[c_idx].width = gr_widths[c_idx]
            fill_cell(tbl_gr.rows[0].cells[c_idx], h, bold=True, size=10)
        for idx, gr in enumerate(rows_list, start=1):
            desc = str(gr.get("foundation_en", "")).strip()
            pi_info = str(gr.get("pi_and_partners", "")).strip()
            if pi_info:
                desc = f"{desc} ({pi_info})" if desc else pi_info
            amt = str(gr.get("amount", "")).strip()
            if gr.get("grade"):
                amt = f"{amt} ({gr['grade']})" if amt else str(gr["grade"])
            share = str(gr.get("my_share_percent", "")).strip()
            vals = (str(gr.get("year", "")), desc, amt, share)
            for c_idx, val in enumerate(vals):
                tbl_gr.rows[idx].cells[c_idx].width = gr_widths[c_idx]
                fill_cell(tbl_gr.rows[idx].cells[c_idx], val, size=10)
        format_table_keep_together(tbl_gr, has_header_row=True)

    if any((grants_until, grants_since, grants_legacy)):
        add_section_heading(doc, "GRANTS", space_before=12)
        if split_by_promotion and (grants_until or grants_since):
            if grants_until:
                add_subheading(doc, "I. Until Last Promotion", underline=True, bold=True, space_before=4)
                render_grants_table(grants_until)
            if grants_since:
                add_subheading(doc, "II. Since Last Promotion", underline=True, bold=True, space_before=6)
                render_grants_table(grants_since)
        else:
            combined_grants = grants_until + grants_since + grants_legacy
            render_grants_table(combined_grants)

    # --- COURSES TAUGHT / TEACHING EXPERIENCE ---
    courses = data.get("courses_taught_en", {})
    ba_courses = courses.get("ba", [])
    ma_courses = courses.get("ma", [])
    phd_courses = courses.get("phd", [])
    if any((ba_courses, ma_courses, phd_courses)):
        add_section_heading(doc, "COURSES TAUGHT / TEACHING EXPERIENCE", space_before=12)
        if ba_courses:
            add_subheading(doc, "Undergraduate:", underline=True, bold=False, space_before=4)
            add_body(doc, "B.A.", bold=True, space_after=2, keep_with_next=True)
            for c in ba_courses:
                add_body(doc, f"•  {c}", space_after=2)

        if ma_courses or phd_courses:
            add_subheading(doc, "Graduate:", underline=True, bold=False, space_before=6)
            if ma_courses:
                add_body(doc, "M.A.", bold=True, space_after=2, keep_with_next=True)
                for c in ma_courses:
                    add_body(doc, f"•  {c}", space_after=2)
            if phd_courses:
                add_body(doc, "Ph.D.", bold=True, space_after=2, keep_with_next=True)
                for c in phd_courses:
                    add_body(doc, f"•  {c}", space_after=2)

    # --- MAIN RESEARCH INTERESTS ---
    research_interests = data.get("research_interests", {}).get("en", [])
    if research_interests:
        add_section_heading(doc, "MAIN RESEARCH INTERESTS", space_before=12)
        for idx, interest in enumerate(research_interests, start=1):
            add_body(doc, f"{idx}.  {interest}", space_after=2)

    # --- ORGANIZED SCIENTIFIC CONFERENCES ---
    org_confs = data.get("organized_conferences", {}).get("en", [])
    if org_confs:
        add_section_heading(doc, "ORGANIZED SCIENTIFIC CONFERENCES", space_before=12)
        for oc in org_confs:
            add_body(doc, f"•  {oc}", space_after=2)

    # --- PROFESSIONAL FUNCTIONS ---
    prof_funcs = data.get("professional_functions", {}).get("en", [])
    if prof_funcs:
        add_section_heading(doc, "PROFESSIONAL FUNCTIONS", space_before=12)
        for pf in prof_funcs:
            add_body(doc, f"•  {pf}", space_after=2)

    # --- ADDITIONAL INFORMATION ---
    add_info = data.get("additional_information", {}).get("en", [])
    if add_info:
        add_section_heading(doc, "ADDITIONAL INFORMATION", space_before=12)
        for info in add_info:
            add_body(doc, f"•  {info}", space_after=2)

    # --- LIST OF PUBLICATIONS (New Page) ---
    doc.add_page_break()
    add_section_heading(doc, "LIST OF PUBLICATIONS", centered=True, space_before=0)

    pubs = data.get("publications", {})
    proc_type = meta.get("procedure_type", "promotion")
    split_by_promotion = proc_type in ("promotion", "promotion_and_tenure")

    until = pubs.get("until_last_promotion", {})
    since = pubs.get("since_last_promotion", {})

    until_keys = ("books_author", "books_editor", "chapters", "book_reviews_long", "articles", "book_reviews_short")
    since_keys = (
        "books_author", "books_author_accepted",
        "books_editor", "books_editor_accepted",
        "chapters", "chapters_accepted",
        "book_reviews_long",
        "articles", "articles_accepted",
        "book_reviews_short",
    )
    has_until = any(until.get(k) for k in until_keys)
    has_since = any(since.get(k) for k in since_keys)

    if split_by_promotion:
        if has_until:
            add_section_heading(doc, "I. UNTIL LAST PROMOTION (REFEREED PUBLICATIONS)", space_before=8)
            add_pub_category(doc, "BOOKS (as author)", until.get("books_author", []), include_rankings_and_contribution=include_rankings_and_contribution)
            add_pub_category(doc, "BOOKS (as editor)", until.get("books_editor", []), include_rankings_and_contribution=include_rankings_and_contribution)
            add_pub_category(doc, "CHAPTERS IN BOOKS", until.get("chapters", []), include_rankings_and_contribution=include_rankings_and_contribution)
            add_pub_category(doc, "BOOK REVIEWS IN REFEREED JOURNALS (More than 10 pages)", until.get("book_reviews_long", []), include_rankings_and_contribution=include_rankings_and_contribution)
            add_pub_category(doc, "ARTICLES IN REFEREED JOURNALS", until.get("articles", []), include_rankings_and_contribution=include_rankings_and_contribution)
            add_pub_category(doc, "BOOK REVIEWS IN REFEREED JOURNALS (Less than 10 pages)", until.get("book_reviews_short", []), include_rankings_and_contribution=include_rankings_and_contribution)

        if has_since:
            add_section_heading(doc, "II. SINCE LAST PROMOTION", space_before=12)
            add_pub_category(doc, "BOOKS (as author)", since.get("books_author", []), since.get("books_author_accepted", []), starred=True, include_rankings_and_contribution=include_rankings_and_contribution)
            add_pub_category(doc, "BOOKS (as editor)", since.get("books_editor", []), since.get("books_editor_accepted", []), starred=True, include_rankings_and_contribution=include_rankings_and_contribution)
            add_pub_category(doc, "CHAPTERS IN BOOKS", since.get("chapters", []), since.get("chapters_accepted", []), starred=True, include_rankings_and_contribution=include_rankings_and_contribution)
            add_pub_category(doc, "BOOK REVIEWS IN REFEREED JOURNALS (More than 10 pages)", since.get("book_reviews_long", []), include_rankings_and_contribution=include_rankings_and_contribution)
            add_pub_category(doc, "ARTICLES IN REFEREED JOURNALS", since.get("articles", []), since.get("articles_accepted", []), starred=True, include_rankings_and_contribution=include_rankings_and_contribution)
            add_pub_category(doc, "BOOK REVIEWS IN REFEREED JOURNALS (Less than 10 pages)", since.get("book_reviews_short", []), include_rankings_and_contribution=include_rankings_and_contribution)
    elif has_until or has_since:
        add_section_heading(doc, "I. REFEREED PUBLICATIONS", space_before=8)
        add_pub_category(doc, "BOOKS (as author)", until.get("books_author", []) + since.get("books_author", []), since.get("books_author_accepted", []), starred=True, include_rankings_and_contribution=include_rankings_and_contribution)
        add_pub_category(doc, "BOOKS (as editor)", until.get("books_editor", []) + since.get("books_editor", []), since.get("books_editor_accepted", []), starred=True, include_rankings_and_contribution=include_rankings_and_contribution)
        add_pub_category(doc, "CHAPTERS IN BOOKS", until.get("chapters", []) + since.get("chapters", []), since.get("chapters_accepted", []), starred=True, include_rankings_and_contribution=include_rankings_and_contribution)
        add_pub_category(doc, "BOOK REVIEWS IN REFEREED JOURNALS (More than 10 pages)", until.get("book_reviews_long", []) + since.get("book_reviews_long", []), include_rankings_and_contribution=include_rankings_and_contribution)
        add_pub_category(doc, "ARTICLES IN REFEREED JOURNALS", until.get("articles", []) + since.get("articles", []), since.get("articles_accepted", []), starred=True, include_rankings_and_contribution=include_rankings_and_contribution)
        add_pub_category(doc, "BOOK REVIEWS IN REFEREED JOURNALS (Less than 10 pages)", until.get("book_reviews_short", []) + since.get("book_reviews_short", []), include_rankings_and_contribution=include_rankings_and_contribution)

    # R&R is optional and separate; NEVER list Papers in Preparation / Submitted
    add_pub_category(doc, "REVISED AND RESUBMITTED", since.get("revised_and_resubmitted", []), include_rankings_and_contribution=include_rankings_and_contribution)

    add_pub_category(doc, "Non Refereed Publications", pubs.get("non_refereed", []), include_rankings_and_contribution=False)

    # Conferences: split into Until / Since Last Promotion for promotion procedures
    confs_until = pubs.get("conferences_until_last_promotion", [])
    confs_since = pubs.get("conferences_since_last_promotion", [])
    confs_legacy = pubs.get("conferences", [])
    if split_by_promotion and (confs_until or confs_since):
        add_section_heading(doc, "III. PAPERS PRESENTED AT SCIENTIFIC CONFERENCES", space_before=12)
        if confs_until:
            add_pub_category(doc, "Until Last Promotion", confs_until, include_rankings_and_contribution=False)
        if confs_since:
            add_pub_category(doc, "Since Last Promotion", confs_since, include_rankings_and_contribution=False)
    else:
        add_pub_category(doc, "III. PAPERS PRESENTED AT SCIENTIFIC CONFERENCES", confs_until + confs_since + confs_legacy, include_rankings_and_contribution=False)

    # --- ACADEMIC PROFILE (New Page) ---
    profile = data.get("academic_profile_en", {})
    profile_paras = profile.get("paragraphs", [])
    future = profile.get("future_plans_paragraph", "").strip()
    if profile_paras or future:
        doc.add_page_break()
        add_section_heading(doc, "ACADEMIC PROFILE", centered=True, space_before=0)
        for para in profile_paras:
            p = add_body(doc, para, space_after=6)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        if future:
            p = add_body(doc, future, space_after=6)
            p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            p.paragraph_format.space_before = Pt(6)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    print(f"Successfully generated English CV: {output_path}")


def main():
    args = [a for a in sys.argv[1:] if a != "--no-rankings-and-contribution"]
    include_rc = "--no-rankings-and-contribution" not in sys.argv[1:]
    if len(args) != 2:
        print("Usage: generate_english_cv.py <candidate_data.json> <output.docx> [--no-rankings-and-contribution]", file=sys.stderr)
        sys.exit(1)
    input_path = Path(args[0])
    output_path = Path(args[1])
    data = json.loads(input_path.read_text(encoding="utf-8"))
    build_english_cv(data, output_path, include_rankings_and_contribution=include_rc)


if __name__ == "__main__":
    main()
