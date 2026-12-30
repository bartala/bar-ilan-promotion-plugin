#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = [
#   "python-docx>=1.1.0",
# ]
# ///
"""
Generate Bar-Ilan University formatted Hebrew Proposal Form (טופס הצעה) (.docx)
including the Academic Achievements Summary Table (טופס ריכוז ההישגים האקדמיים)
and conditional appendices (נספח א', ב', ג') from a structured candidate JSON file.

Usage:
    uv run generate_proposal_form.py candidate_data.json output_proposal_form.docx
"""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor


FONT_NAME = "Arial"


def set_rtl_paragraph(p):
    pPr = p._p.get_or_add_pPr()
    bidi = pPr.find(qn("w:bidi"))
    if bidi is None:
        bidi = OxmlElement("w:bidi")
        pPr.append(bidi)
    bidi.set(qn("w:val"), "1")


def set_rtl_run(run):
    rPr = run._r.get_or_add_rPr()
    rtl = rPr.find(qn("w:rtl"))
    if rtl is None:
        rtl = OxmlElement("w:rtl")
        rPr.append(rtl)
    rtl.set(qn("w:val"), "1")
    lang = rPr.find(qn("w:lang"))
    if lang is None:
        lang = OxmlElement("w:lang")
        rPr.append(lang)
    lang.set(qn("w:bidi"), "he-IL")
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.append(rFonts)
    rFonts.set(qn("w:cs"), FONT_NAME)
    rFonts.set(qn("w:ascii"), FONT_NAME)
    rFonts.set(qn("w:hAnsi"), FONT_NAME)


def set_rtl_table(table):
    tblPr = table._tbl.tblPr
    bidiVisual = OxmlElement("w:bidiVisual")
    tblPr.append(bidiVisual)


def set_cell_padding(cell, top=70, bottom=70, left=100, right=100):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def set_cell_shading(cell, fill_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{fill_hex}"/>')
    tcPr.append(shd)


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


def add_rtl_p(
    doc: Document,
    text: str = "",
    bold: bool = False,
    underline: bool = False,
    size: int = 11,
    align=None,
    space_before: int = 2,
    space_after: int = 4,
    color: RGBColor | None = None,
    keep_with_next: bool = False,
):
    p = doc.add_paragraph()
    set_rtl_paragraph(p)
    # In OOXML, omitting w:jc on a w:bidi="1" paragraph aligns to the RIGHT edge
    # across Microsoft Word, Apple Pages, Google Docs, and LibreOffice.
    # (Setting WD_ALIGN_PARAGRAPH.RIGHT on a bidi paragraph inverts to visual-LEFT in Word!)
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.keep_with_next = keep_with_next
    if text:
        r = p.add_run(text)
        r.bold = bold
        r.underline = underline
        r.font.name = FONT_NAME
        r.font.size = Pt(size)
        if color:
            r.font.color.rgb = color
        set_rtl_run(r)
    return p


def fill_rtl_cell(
    cell,
    text: str,
    bold: bool = False,
    align=None,
    size: int = 10,
    shade: str | None = None,
):
    cell.text = ""
    p = cell.paragraphs[0]
    set_rtl_paragraph(p)
    if align is not None:
        p.alignment = align
    p.paragraph_format.space_before = Pt(1)
    p.paragraph_format.space_after = Pt(1)
    r = p.add_run(str(text))
    r.bold = bold
    r.font.name = FONT_NAME
    r.font.size = Pt(size)
    set_rtl_run(r)
    set_cell_padding(cell)
    if shade:
        set_cell_shading(cell, shade)


def add_ltr_citation(doc: Document, idx: int, item: Any):
    if isinstance(item, str):
        cit = item.strip()
        url = ""
        manuscript_pages = ""
        isi_ranking = ""
        sjr_ranking = ""
        ranking = ""
        contribution = ""
    else:
        cit = str(item.get("citation", "")).strip()
        url = str(item.get("url", "")).strip()
        manuscript_pages = str(item.get("manuscript_pages", "")).strip()
        isi_ranking = str(item.get("isi_ranking", "")).strip()
        sjr_ranking = str(item.get("sjr_ranking", "")).strip()
        ranking = str(item.get("journal_ranking", "")).strip()
        contribution = str(item.get("contribution", "")).strip()

    if not cit:
        return

    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    p.paragraph_format.left_indent = Cm(0.75)
    p.paragraph_format.first_line_indent = Cm(-0.75)
    p.paragraph_format.space_before = Pt(2)
    p.paragraph_format.space_after = Pt(1)

    text = f"{idx}. {cit}"
    if manuscript_pages:
        text += f" [{manuscript_pages} manuscript pages]"
    r = p.add_run(text)
    r.font.name = FONT_NAME
    r.font.size = Pt(10)

    # Source link on a separate line
    if url:
        p_url = doc.add_paragraph()
        p_url.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_url.paragraph_format.left_indent = Cm(0.75)
        p_url.paragraph_format.space_before = Pt(0)
        p_url.paragraph_format.space_after = Pt(1)
        r_lbl = p_url.add_run("Link: ")
        r_lbl.bold = True
        r_lbl.font.name = FONT_NAME
        r_lbl.font.size = Pt(9)
        r_link = p_url.add_run(url)
        r_link.font.name = FONT_NAME
        r_link.font.size = Pt(9)
        r_link.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)

    # Journal rankings (ISI + SJR) on a separate line
    rank_parts = []
    if isi_ranking:
        rank_parts.append(f"ISI (Web of Science): {isi_ranking}")
    if sjr_ranking:
        rank_parts.append(f"SJR: {sjr_ranking}")
    if not rank_parts and ranking:
        rank_parts.append(ranking)
    if rank_parts:
        p_rk = doc.add_paragraph()
        p_rk.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_rk.paragraph_format.left_indent = Cm(0.75)
        p_rk.paragraph_format.space_before = Pt(0)
        p_rk.paragraph_format.space_after = Pt(1)
        r_rk = p_rk.add_run("  |  ".join(rank_parts))
        r_rk.font.name = FONT_NAME
        r_rk.font.size = Pt(9)
        r_rk.font.color.rgb = RGBColor(0x1F, 0x4E, 0x79)

    # Contribution (short paragraph) on a separate line for collaborative works
    if contribution:
        p_c = doc.add_paragraph()
        p_c.alignment = WD_ALIGN_PARAGRAPH.LEFT
        p_c.paragraph_format.left_indent = Cm(0.75)
        p_c.paragraph_format.space_before = Pt(0)
        p_c.paragraph_format.space_after = Pt(3)
        r_cl = p_c.add_run("My contribution: ")
        r_cl.bold = True
        r_cl.italic = True
        r_cl.font.name = FONT_NAME
        r_cl.font.size = Pt(9.5)
        r_ct = p_c.add_run(contribution)
        r_ct.font.name = FONT_NAME
        r_ct.font.size = Pt(9.5)


def count_non_translated(items: list[Any]) -> int:
    count = 0
    for item in items:
        if isinstance(item, dict) and item.get("is_translation"):
            continue
        count += 1
    return count


def count_articles_by_role(items: list[Any]) -> dict[str, int]:
    roles = {"sole": 0, "first_or_senior": 0, "equal": 0, "other": 0}
    for item in items:
        if isinstance(item, dict):
            if item.get("is_translation"):
                continue
            role = item.get("authorship_role", "other")
            if role not in roles:
                role = "other"
            roles[role] += 1
        else:
            roles["other"] += 1
    return roles


def box(checked: bool) -> str:
    return "☒" if checked else "☐"


def build_proposal_form(data: dict[str, Any], output_path: Path):
    doc = Document()

    section = doc.sections[0]
    section.page_width = Cm(21.0)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(2.0)
    section.bottom_margin = Cm(2.0)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

    # Set section-level RTL direction for Hebrew document
    sectPr = section._sectPr
    sect_bidi = OxmlElement("w:bidi")
    sectPr.append(sect_bidi)

    meta = data.get("meta", {})
    personal = data.get("personal", {})
    edu = data.get("education", {})
    appts = data.get("appointments", {})
    sup = data.get("supervision", {})
    pubs = data.get("publications", {})

    proc = meta.get("procedure_type", "promotion")
    is_new = proc == "new_appointment"
    is_promo_tenure = proc == "promotion_and_tenure"
    is_promo = proc == "promotion"

    # --- Header Block (no instructional helper text) ---
    add_rtl_p(doc, "טופס הצעה ל:", bold=True, underline=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_rtl_p(
        doc,
        f"{box(is_new)} מינוי חדש     {box(is_promo_tenure)} העלאה בדרגה + קביעות     {box(is_promo)} העלאה בדרגה",
        bold=True,
        size=12,
        align=WD_ALIGN_PARAGRAPH.CENTER,
    )
    add_rtl_p(doc, "כחבר סגל באוניברסיטת בר-אילן", bold=True, underline=True, size=13, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)

    add_rtl_p(doc, f"תאריך: {meta.get('date_hebrew', '')}", size=11)
    add_rtl_p(doc, f"הפקולטה ל – {meta.get('faculty_he', '')}", bold=True, size=11)
    add_rtl_p(doc, f"המחלקה ל – {meta.get('department_he', '')}", bold=True, size=11, space_after=8)

    # --- 1. נתונים אישיים ---
    add_rtl_p(doc, "1.  נתונים אישיים:", bold=True, underline=True, keep_with_next=True)
    tbl1 = doc.add_table(rows=5, cols=2)
    tbl1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_rtl_table(tbl1)
    set_table_borders(tbl1)
    scholar_url = str(personal.get("google_scholar_url", "")).strip()
    rows1 = [
        (f"שם המועמד/ת בעברית: {personal.get('name_he', '')}", f"בלועזית: {personal.get('name_en', '')}"),
        (f"טלפון: {personal.get('tel', '')}", f"מס' ת\"ז: {personal.get('id_number', '')}"),
        (f"מקום לידה: {personal.get('place_of_birth_he', '')}", f"תאריך לידה: {personal.get('date_of_birth', '')}"),
        (f"דואר אלקטרוני: {personal.get('email', '')}", f"תאריך עליה: {personal.get('aliyah_date', '')}"),
        (f"כתובת בגוגל סקולר (או אחר): {scholar_url}", ""),
    ]
    for ri, (c0, c1) in enumerate(rows1):
        if ri == 4:
            merged = tbl1.rows[ri].cells[0].merge(tbl1.rows[ri].cells[1])
            # Right-aligned Hebrew label with clean link
            merged.text = ""
            p_gs = merged.paragraphs[0]
            set_rtl_paragraph(p_gs)
            p_gs.paragraph_format.space_before = Pt(1)
            p_gs.paragraph_format.space_after = Pt(1)
            r_lbl = p_gs.add_run("כתובת בגוגל סקולר (או אחר): ")
            r_lbl.bold = True
            r_lbl.font.name = FONT_NAME
            r_lbl.font.size = Pt(10)
            set_rtl_run(r_lbl)
            if scholar_url:
                r_url = p_gs.add_run(scholar_url)
                r_url.font.name = FONT_NAME
                r_url.font.size = Pt(9.5)
                r_url.font.color.rgb = RGBColor(0x05, 0x63, 0xC1)
            set_cell_padding(merged)
        else:
            tbl1.rows[ri].cells[0].width = Cm(8.3)
            tbl1.rows[ri].cells[1].width = Cm(8.3)
            fill_rtl_cell(tbl1.rows[ri].cells[0], c0)
            fill_rtl_cell(tbl1.rows[ri].cells[1], c1)

    # --- 2. קרבה משפחתית (no instructional hint text) ---
    has_rel = bool(personal.get("has_relative_at_biu", False))
    add_rtl_p(doc, "2.  קרבה משפחתית לעובד אוניברסיטה / מתנדב / חבר מוסדות עמותת האוניברסיטה:", bold=True, underline=True, space_before=8)
    add_rtl_p(doc, f"{box(has_rel)} יש          {box(not has_rel)} אין")

    # --- 3. הדרגה המוצעת ---
    add_rtl_p(
        doc,
        f"3.  הדרגה המוצעת: {meta.get('proposed_rank_he', '')}    |    "
        f"היקף המשרה: {meta.get('work_percentage', '')}    |    "
        f"שנת הלימודים: {meta.get('academic_year', '')}",
        bold=True,
        space_before=8,
    )
    has_tenure = bool(meta.get("has_tenure", False))
    tenure_since = meta.get("tenure_since", "________") if has_tenure else "________"
    add_rtl_p(doc, f"קביעות:  {box(not has_tenure)} אין     {box(has_tenure)} יש. אם כן, ממתי: {tenure_since}")

    # --- 4. השכלה ---
    add_rtl_p(doc, "4.  השכלה:", bold=True, underline=True, space_before=8, keep_with_next=True)
    degrees = edu.get("degrees", [])
    postdoc = edu.get("postdoc", {})
    edu_rows = []
    for d in degrees:
        edu_rows.append((
            d.get("degree_he", d.get("degree_en", "")),
            d.get("institution_he", d.get("institution_en", "")),
            d.get("department_he", ""),
            d.get("year_awarded", d.get("year", "")),
        ))
    if postdoc and postdoc.get("exists"):
        edu_rows.append((
            "פוסטדוקטורט",
            postdoc.get("institution_he", postdoc.get("institution_en", "")),
            postdoc.get("department_he", postdoc.get("department_en", "")),
            postdoc.get("years", ""),
        ))
    tbl4 = doc.add_table(rows=1 + max(len(edu_rows), 1), cols=4)
    tbl4.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_rtl_table(tbl4)
    set_table_borders(tbl4)
    w4 = (Cm(3.2), Cm(5.5), Cm(4.7), Cm(3.2))
    for ci, h in enumerate(("השכלה", "שם האוניברסיטה", "מחלקה", "שנת קבלת התואר")):
        tbl4.rows[0].cells[ci].width = w4[ci]
        fill_rtl_cell(tbl4.rows[0].cells[ci], h, bold=True, shade="EDEDED")
    for ri, row in enumerate(edu_rows, start=1):
        for ci, val in enumerate(row):
            tbl4.rows[ri].cells[ci].width = w4[ci]
            fill_rtl_cell(tbl4.rows[ri].cells[ci], val)

    # --- 5. עבודות מחקר ומנחים ---
    add_rtl_p(doc, "5.  עבודות מחקר ומנחים:", bold=True, underline=True, space_before=8)
    add_rtl_p(doc, f"נושא עבודת המסטר: {edu.get('ma_thesis_he') or edu.get('ma_thesis_en', '—')}")
    add_rtl_p(doc, f"שם המנחה: {edu.get('ma_supervisor_he') or edu.get('ma_supervisor_en', '—')}")
    add_rtl_p(doc, f"נושא עבודת הדוקטורט: {edu.get('phd_thesis_he') or edu.get('phd_thesis_en', '—')}")
    add_rtl_p(doc, f"שם המנחה: {edu.get('phd_supervisor_he') or edu.get('phd_supervisor_en', '—')}")
    if postdoc and postdoc.get("exists"):
        add_rtl_p(doc, f"נושא המחקר בפוסטדוקטורט: {postdoc.get('topic_he', '—')}")
        add_rtl_p(doc, f"שם המנחה/המארח: {postdoc.get('supervisor_he') or postdoc.get('supervisor_en', '—')}")

    # --- 6. דרגות קודמות בבר אילן ---
    add_rtl_p(doc, "6.  דרגות קודמות באוניברסיטת בר אילן:", bold=True, underline=True, space_before=8, keep_with_next=True)
    prev_ranks = appts.get("previous_biu_ranks_he", [])
    tbl6 = doc.add_table(rows=1 + max(len(prev_ranks), 1), cols=3)
    tbl6.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_rtl_table(tbl6)
    set_table_borders(tbl6)
    w6 = (Cm(6.0), Cm(4.6), Cm(6.0))
    for ci, h in enumerate(("דרגה", "אחוז משרה", "תאריך קבלת הדרגה")):
        tbl6.rows[0].cells[ci].width = w6[ci]
        fill_rtl_cell(tbl6.rows[0].cells[ci], h, bold=True, shade="EDEDED")
    for ri, r in enumerate(prev_ranks, start=1):
        vals = (r.get("rank", ""), r.get("work_percentage", ""), r.get("date_received", ""))
        for ci, val in enumerate(vals):
            tbl6.rows[ri].cells[ci].width = w6[ci]
            fill_rtl_cell(tbl6.rows[ri].cells[ci], val)

    # --- 7 & 8. מקומות עבודה (clean, no instructions) ---
    current_pos_he = str(appts.get("current_academic_position_he", "")).strip()
    add_rtl_p(
        doc,
        f"7.  מקום עבודה נוכחי באקדמיה: {current_pos_he}",
        bold=False,
        space_before=8,
    )
    other_pos = appts.get("other_positions_he", [])
    add_rtl_p(doc, "8.  מקומות עבודה נוספים בהווה ובעבר:", bold=True, underline=True, space_before=6)
    if other_pos:
        for op in other_pos:
            add_rtl_p(doc, f"•  {op}", space_after=2)

    # --- 9. הדרכת סטודנטים לתארים מתקדמים (no placeholders or instructions) ---
    add_rtl_p(doc, "9.  הדרכת סטודנטים לתארים מתקדמים:", bold=True, underline=True, space_before=8)

    def render_he_students(subtitle: str, items: list[dict], year_key: str, year_label: str):
        add_rtl_p(doc, subtitle, bold=True, underline=True, size=10, space_before=4, keep_with_next=True)
        if not items:
            return
        t = doc.add_table(rows=1 + len(items), cols=3)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        set_rtl_table(t)
        set_table_borders(t)
        ws = (Cm(6.6), Cm(3.5), Cm(6.5))
        for ci, h in enumerate(("שם התלמיד", year_label, "מדריך שותף")):
            t.rows[0].cells[ci].width = ws[ci]
            fill_rtl_cell(t.rows[0].cells[ci], h, bold=True, shade="EDEDED")
        for ri, st in enumerate(items, start=1):
            vals = (
                st.get("student_he") or st.get("student_en", ""),
                str(st.get(year_key, "")),
                st.get("co_supervisor_he") or st.get("co_supervisor_en", ""),
            )
            for ci, val in enumerate(vals):
                t.rows[ri].cells[ci].width = ws[ci]
                fill_rtl_cell(t.rows[ri].cells[ci], val)

    add_rtl_p(doc, "א. שמות תלמידי המוסמך:", bold=True, space_before=4)
    render_he_students("סטודנטים שסיימו את עבודת המחקר:", sup.get("ma_past", []), "year", "שנת הסיום")
    render_he_students("סטודנטים שטרם סיימו את עבודת המחקר:", sup.get("ma_current", []), "expected_year", "שנת הסיום (צפויה)")

    add_rtl_p(doc, "ב. שמות תלמידי הדוקטור:", bold=True, space_before=6)
    render_he_students("סטודנטים שסיימו את עבודת הדוקטורט:", sup.get("phd_past", []), "year", "שנת הסיום")
    render_he_students("סטודנטים שטרם סיימו את עבודת הדוקטורט:", sup.get("phd_current", []), "expected_year", "שנת הסיום (צפויה)")

    add_rtl_p(
        doc,
        "ג. רשימת פרסומים המבוססים על עבודות המוסמך והדוקטור של המודרכים:",
        bold=True,
        space_before=6,
    )
    for sp in sup.get("student_solo_publications_he", []):
        add_rtl_p(doc, f"•  {sp}", size=10)

    add_rtl_p(doc, "ד. שמות מונחים אשר זכו בפרסים יוקרתיים או במלגה יוקרתית לפוסט-דוקטורט:", bold=True, space_before=4)
    for sa in sup.get("student_awards_he", []):
        add_rtl_p(doc, f"•  {sa}", size=10)

    # --- 10. מלגות ופרסים ---
    add_rtl_p(doc, "10.  מלגות ופרסים:", bold=True, underline=True, space_before=8)
    for a in (data.get("awards_honors", {}).get("he", []) or data.get("awards_honors", {}).get("en", [])):
        add_rtl_p(doc, f"•  {a}", space_after=2)

    # --- 11. מענקי מחקר (הפרדה עד/מהדרגה האחרונה + החלק שלי באחוזים) ---
    add_rtl_p(doc, "11.  מענקי מחקר:", bold=True, underline=True, space_before=8)
    grants_data = data.get("grants", {})
    grants_until = grants_data.get("until_last_promotion", [])
    grants_since = grants_data.get("since_last_promotion", [])
    grants_legacy = grants_data.get("awarded", [])
    grants_unfunded = grants_data.get("unfunded", [])
    split_by_promotion = proc in ("promotion", "promotion_and_tenure")

    def format_he_grant(g: dict[str, Any]) -> str:
        fund = g.get("foundation_he") or g.get("foundation_en", "")
        yr = g.get("submission_year") or g.get("year", "")
        amt = str(g.get("amount", "")).strip()
        pi_info = str(g.get("pi_and_partners", "") or g.get("role", "")).strip()
        share = str(g.get("my_share_percent", "")).strip()
        parts = [p for p in (f"{fund} ({yr})" if yr else fund, amt, pi_info, f"האחוז היחסי של המועמד בסכום הזכייה: {share}" if share else "") if p]
        return " | ".join(parts)

    add_rtl_p(doc, "א. הצעות שזכו במענק:", bold=True)
    if split_by_promotion and (grants_until or grants_since):
        if grants_until:
            add_rtl_p(doc, "עד הדרגה האחרונה:", bold=True, underline=True, size=10, space_before=2)
            for g in grants_until:
                add_rtl_p(doc, f"•  {format_he_grant(g)}", space_after=2)
        if grants_since:
            add_rtl_p(doc, "מהדרגה האחרונה:", bold=True, underline=True, size=10, space_before=4)
            for g in grants_since:
                add_rtl_p(doc, f"•  {format_he_grant(g)}", space_after=2)
    else:
        for g in grants_until + grants_since + grants_legacy:
            add_rtl_p(doc, f"•  {format_he_grant(g)}", space_after=2)

    add_rtl_p(doc, "ב. הצעות שהוגשו אך לא זכו במימון:", bold=True, space_before=4)
    for g in grants_unfunded:
        add_rtl_p(doc, f"•  {format_he_grant(g)}", space_after=2)

    # --- 12-15 ---
    for num, title, key in (
        ("12", "ארגון כנסים מדעיים:", "organized_conferences"),
        ("13", "ניסיון מקצועי אחר (תפקידים ציבוריים):", "professional_functions"),
        ("14", "תחומי התמחות מדעיים:", "research_interests"),
        ("15", "מידע נוסף:", "additional_information"),
    ):
        add_rtl_p(doc, f"{num}.  {title}", bold=True, underline=True, space_before=6)
        for it in (data.get(key, {}).get("he", []) or data.get(key, {}).get("en", [])):
            add_rtl_p(doc, f"•  {it}", space_after=2)

    # --- 16. חיוניות למחלקה + חתימת רמ"ח בתחתית דף סעיף 16 ---
    doc.add_page_break()
    add_rtl_p(doc, "16.  חיוניות למחלקה:", bold=True, underline=True, space_before=4, keep_with_next=True)
    tbl16 = doc.add_table(rows=1, cols=1)
    tbl16.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_rtl_table(tbl16)
    set_table_borders(tbl16)
    tbl16.rows[0].cells[0].width = Cm(16.6)
    fill_rtl_cell(tbl16.rows[0].cells[0], "\n" * 28, size=10)

    # Department Chair Signature anchored at the bottom of the Section 16 page
    add_rtl_p(
        doc,
        "תאריך: _______________          חתימת ראש המחלקה: _______________________          (שם ברור)",
        bold=True,
        space_before=16,
        space_after=4,
    )

    # --- 17. רשימת פרסומים ---
    doc.add_page_break()
    add_rtl_p(doc, "17.  רשימת פרסומים", bold=True, underline=True, size=13, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=6)

    until = pubs.get("until_last_promotion", {})
    since = pubs.get("since_last_promotion", {})

    def render_pub_block(block_title: str, source: dict[str, Any], include_accepted: bool = False):
        if block_title:
            add_rtl_p(doc, block_title, bold=True, underline=True, size=12, space_before=8)
        cats = [
            ("ספרים (מחבר) / Books (as author)", source.get("books_author", []), source.get("books_author_accepted", []) if include_accepted else []),
            ("ספרים (עורך) / Books (as editor)", source.get("books_editor", []), source.get("books_editor_accepted", []) if include_accepted else []),
            ("פרקים בספרים / Chapters in Books", source.get("chapters", []), source.get("chapters_accepted", []) if include_accepted else []),
            ("מאמרים בכתבי עת / Articles in Refereed Journals", source.get("articles", []), source.get("articles_accepted", []) if include_accepted else []),
            ("בקורת ספרים בכתבי עת / Reviews of Books in Periodicals", source.get("book_reviews_long", []) + source.get("book_reviews_short", []), []),
        ]
        for label, published, accepted in cats:
            if not published and not accepted:
                continue
            add_rtl_p(doc, label, bold=True, underline=True, size=11, space_before=6, keep_with_next=True)
            idx = 1
            for item in published:
                add_ltr_citation(doc, idx, item)
                idx += 1
            if accepted:
                add_rtl_p(doc, "התקבל לפרסום / ACCEPTED FOR PUBLICATION:", bold=True, size=10, space_before=3)
                for item in accepted:
                    add_ltr_citation(doc, idx, item)
                    idx += 1

    add_rtl_p(doc, "א. פרסומים שפיטים / Refereed Publications", bold=True, underline=True, size=12, space_before=6)
    if split_by_promotion:
        render_pub_block("עד הדרגה האחרונה (Until Last Promotion)", until, include_accepted=False)
        render_pub_block("מהדרגה האחרונה (Since Last Promotion)", since, include_accepted=True)
    else:
        combined = {
            "books_author": until.get("books_author", []) + since.get("books_author", []),
            "books_author_accepted": since.get("books_author_accepted", []),
            "books_editor": until.get("books_editor", []) + since.get("books_editor", []),
            "books_editor_accepted": since.get("books_editor_accepted", []),
            "chapters": until.get("chapters", []) + since.get("chapters", []),
            "chapters_accepted": since.get("chapters_accepted", []),
            "articles": until.get("articles", []) + since.get("articles", []),
            "articles_accepted": since.get("articles_accepted", []),
            "book_reviews_long": until.get("book_reviews_long", []) + since.get("book_reviews_long", []),
            "book_reviews_short": until.get("book_reviews_short", []) + since.get("book_reviews_short", []),
        }
        render_pub_block("", combined, include_accepted=True)

    # R&R is optional and separate; NEVER include Papers in Preparation / Submitted
    if since.get("revised_and_resubmitted"):
        add_rtl_p(doc, "בבחינה חוזרת / REVISED AND RESUBMITTED", bold=True, underline=True, size=11, space_before=6)
        for idx, item in enumerate(since.get("revised_and_resubmitted", []), start=1):
            add_ltr_citation(doc, idx, item)

    if pubs.get("non_refereed"):
        add_rtl_p(doc, "ב. פרסומים שאינם שפיטים / Non-refereed publications", bold=True, underline=True, size=12, space_before=8)
        for idx, item in enumerate(pubs.get("non_refereed", []), start=1):
            add_ltr_citation(doc, idx, item)

    confs_until = pubs.get("conferences_until_last_promotion", [])
    confs_since = pubs.get("conferences_since_last_promotion", [])
    confs_legacy = pubs.get("conferences", [])
    if confs_until or confs_since or confs_legacy:
        add_rtl_p(doc, "ג. הרצאות בכנסים מדעיים / PAPERS PRESENTED AT SCIENTIFIC CONFERENCES", bold=True, underline=True, size=12, space_before=8)
        if split_by_promotion and (confs_until or confs_since):
            if confs_until:
                add_rtl_p(doc, "עד הדרגה האחרונה (Until Last Promotion)", bold=True, underline=True, size=11, space_before=4)
                for idx, item in enumerate(confs_until, start=1):
                    add_ltr_citation(doc, idx, item)
            if confs_since:
                add_rtl_p(doc, "מהדרגה האחרונה (Since Last Promotion)", bold=True, underline=True, size=11, space_before=4)
                for idx, item in enumerate(confs_since, start=1):
                    add_ltr_citation(doc, idx, item)
        else:
            for idx, item in enumerate(confs_until + confs_since + confs_legacy, start=1):
                add_ltr_citation(doc, idx, item)

    # --- 18. פרופיל אקדמי — למינוי חדש בלבד (מוסר בהליך קידום!) ---
    if is_new:
        prof_he = data.get("academic_profile_he", {})
        add_rtl_p(doc, "18.  פרופיל אקדמי:", bold=True, underline=True, space_before=10)
        for para in prof_he.get("paragraphs", []):
            add_rtl_p(doc, para, space_after=4)
        if prof_he.get("future_plans_paragraph"):
            add_rtl_p(doc, "תוכניות מחקר לעתיד:", bold=True, space_before=4)
            add_rtl_p(doc, prof_he.get("future_plans_paragraph", ""))

    # --- 19. טופס ריכוז ההישגים האקדמיים (New Page) ---
    doc.add_page_break()
    add_rtl_p(doc, "19.  טופס ריכוז ההישגים האקדמיים", bold=True, underline=True, size=14, align=WD_ALIGN_PARAGRAPH.CENTER, space_after=8)

    # Compute counts automatically
    since_books_a = count_non_translated(since.get("books_author", []) + since.get("books_author_accepted", []))
    total_books_a = count_non_translated(until.get("books_author", [])) + since_books_a

    since_books_e = count_non_translated(since.get("books_editor", []) + since.get("books_editor_accepted", []))
    total_books_e = count_non_translated(until.get("books_editor", [])) + since_books_e

    since_chaps = count_non_translated(since.get("chapters", []) + since.get("chapters_accepted", []))
    total_chaps = count_non_translated(until.get("chapters", [])) + since_chaps

    since_books_tot = since_books_a + since_books_e + since_chaps
    total_books_tot = total_books_a + total_books_e + total_chaps

    since_art_roles = count_articles_by_role(since.get("articles", []) + since.get("articles_accepted", []))
    until_art_roles = count_articles_by_role(until.get("articles", []))
    total_art_roles = {k: since_art_roles[k] + until_art_roles[k] for k in since_art_roles}

    since_art_tot = sum(since_art_roles.values())
    total_art_tot = sum(total_art_roles.values())

    # א. פרסומים
    add_rtl_p(doc, "א. פרסומים", bold=True, size=11, keep_with_next=True)
    pub_summary_rows = [
        ("ספרים", "ספרים", since_books_a, total_books_a),
        ("", "ספרים כעורך", since_books_e, total_books_e),
        ("", "פרקים בספרים", since_chaps, total_chaps),
        ("", 'סה"כ', since_books_tot, total_books_tot),
        ("מאמרים", "מחבר יחיד", since_art_roles["sole"], total_art_roles["sole"]),
        ("", "מחבר ראשון או ראשי", since_art_roles["first_or_senior"], total_art_roles["first_or_senior"]),
        ("", "שותף מלא", since_art_roles["equal"], total_art_roles["equal"]),
        ("", "אחר", since_art_roles["other"], total_art_roles["other"]),
        ("", 'סה"כ', since_art_tot, total_art_tot),
        ('סה"כ פרסומים', "", since_books_tot + since_art_tot, total_books_tot + total_art_tot),
    ]
    tbl_s1 = doc.add_table(rows=1 + len(pub_summary_rows), cols=4)
    tbl_s1.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_rtl_table(tbl_s1)
    set_table_borders(tbl_s1)
    ws1 = (Cm(3.6), Cm(5.0), Cm(4.0), Cm(4.0))
    for ci, h in enumerate(("", "", "פרסומים מהדרגה הקודמת", 'סה"כ פרסומים בכל הדרגות')):
        tbl_s1.rows[0].cells[ci].width = ws1[ci]
        fill_rtl_cell(tbl_s1.rows[0].cells[ci], h, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, shade="EDEDED")
    for ri, (c0, c1, c2, c3) in enumerate(pub_summary_rows, start=1):
        is_total = c1 == 'סה"כ' or c0 == 'סה"כ פרסומים'
        shade = "F7F7F7" if is_total else None
        for ci, val in enumerate((c0, c1, str(c2), str(c3))):
            tbl_s1.rows[ri].cells[ci].width = ws1[ci]
            align = WD_ALIGN_PARAGRAPH.CENTER if ci >= 2 else None
            fill_rtl_cell(tbl_s1.rows[ri].cells[ci], val, bold=(is_total or ci == 0), align=align, shade=shade)

    # ב. הרצאות בכנסים וימי עיון (הפרדה עד/מהדרגה האחרונה)
    add_rtl_p(doc, "ב. הרצאות בכנסים וימי עיון", bold=True, size=11, space_before=8, keep_with_next=True)

    def tally_confs(clist: list[Any]) -> dict[tuple[str, str], int]:
        counts = {
            ("international", "israel"): 0,
            ("international", "abroad"): 0,
            ("lecture", "israel"): 0,
            ("lecture", "abroad"): 0,
            ("poster_other", "israel"): 0,
            ("poster_other", "abroad"): 0,
        }
        for c in clist:
            if isinstance(c, dict):
                cat = c.get("category", "lecture")
                loc = c.get("location", "abroad")
                if (cat, loc) in counts:
                    counts[(cat, loc)] += 1
        return counts

    c_until = tally_confs(confs_until)
    c_since = tally_confs(confs_since + confs_legacy)

    conf_rows = [
        ("כנסים בינלאומיים", "בארץ", c_since[("international", "israel")], c_until[("international", "israel")] + c_since[("international", "israel")]),
        ("", 'בחו"ל', c_since[("international", "abroad")], c_until[("international", "abroad")] + c_since[("international", "abroad")]),
        ("הרצאות", "בארץ", c_since[("lecture", "israel")], c_until[("lecture", "israel")] + c_since[("lecture", "israel")]),
        ("", 'בחו"ל', c_since[("lecture", "abroad")], c_until[("lecture", "abroad")] + c_since[("lecture", "abroad")]),
        ("פוסטרים ואחרים", "בארץ", c_since[("poster_other", "israel")], c_until[("poster_other", "israel")] + c_since[("poster_other", "israel")]),
        ("", 'בחו"ל', c_since[("poster_other", "abroad")], c_until[("poster_other", "abroad")] + c_since[("poster_other", "abroad")]),
    ]
    tbl_s2 = doc.add_table(rows=1 + len(conf_rows), cols=4)
    tbl_s2.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_rtl_table(tbl_s2)
    set_table_borders(tbl_s2)
    ws2 = (Cm(4.4), Cm(3.2), Cm(4.5), Cm(4.5))
    for ci, h in enumerate(("", "", "מהדרגה האחרונה", 'סה"כ בכל הדרגות')):
        tbl_s2.rows[0].cells[ci].width = ws2[ci]
        fill_rtl_cell(tbl_s2.rows[0].cells[ci], h, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, shade="EDEDED")
    for ri, (c0, c1, c2, c3) in enumerate(conf_rows, start=1):
        for ci, val in enumerate((c0, c1, str(c2), str(c3))):
            tbl_s2.rows[ri].cells[ci].width = ws2[ci]
            fill_rtl_cell(tbl_s2.rows[ri].cells[ci], val, bold=(ci == 0), align=WD_ALIGN_PARAGRAPH.CENTER if ci >= 2 else None)

    # ג. מענקי מחקר (הפרדה עד/מהדרגה האחרונה + החלק שלי %)
    add_rtl_p(doc, "ג. מענקי מחקר", bold=True, size=11, space_before=8, keep_with_next=True)
    gr_until_rows = grants_until
    gr_since_rows = grants_since + grants_legacy
    total_gr_rows = (
        2
        + (1 + max(len(gr_until_rows), 1) if split_by_promotion and gr_until_rows else 0)
        + (1 + max(len(gr_since_rows), 1) if split_by_promotion and gr_since_rows else max(len(gr_until_rows + gr_since_rows), 1))
        + 1
        + max(len(grants_unfunded), 1)
    )
    tbl_s3 = doc.add_table(rows=total_gr_rows, cols=5)
    tbl_s3.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_rtl_table(tbl_s3)
    set_table_borders(tbl_s3)
    ws3 = (Cm(2.6), Cm(4.5), Cm(2.3), Cm(3.7), Cm(3.5))

    m0 = tbl_s3.rows[0].cells[0].merge(tbl_s3.rows[0].cells[4])
    fill_rtl_cell(m0, "זכיות", bold=True, shade="EDEDED")
    for ci, h in enumerate(("סכום", "שם הקרן", "תאריך", "PI / שותפים", "האחוז היחסי של המועמד בסכום הזכייה")):
        tbl_s3.rows[1].cells[ci].width = ws3[ci]
        fill_rtl_cell(tbl_s3.rows[1].cells[ci], h, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, shade="F7F7F7")

    ri = 2

    def write_grant_row(r_idx: int, g: dict[str, Any]):
        vals = (
            str(g.get("amount", "")),
            str(g.get("foundation_he") or g.get("foundation_en", "")),
            str(g.get("submission_year") or g.get("year", "")),
            str(g.get("pi_and_partners", "") or g.get("role", "")),
            str(g.get("my_share_percent", "")),
        )
        for ci, val in enumerate(vals):
            tbl_s3.rows[r_idx].cells[ci].width = ws3[ci]
            fill_rtl_cell(tbl_s3.rows[r_idx].cells[ci], val, align=WD_ALIGN_PARAGRAPH.CENTER if ci == 4 else None)

    if split_by_promotion and (gr_until_rows or gr_since_rows):
        if gr_until_rows:
            mu = tbl_s3.rows[ri].cells[0].merge(tbl_s3.rows[ri].cells[4])
            fill_rtl_cell(mu, "עד הדרגה האחרונה", bold=True, shade="F7F7F7")
            ri += 1
            for g in gr_until_rows:
                write_grant_row(ri, g)
                ri += 1
        if gr_since_rows:
            ms = tbl_s3.rows[ri].cells[0].merge(tbl_s3.rows[ri].cells[4])
            fill_rtl_cell(ms, "מהדרגה האחרונה", bold=True, shade="F7F7F7")
            ri += 1
            for g in gr_since_rows:
                write_grant_row(ri, g)
                ri += 1
    else:
        combined_gr = gr_until_rows + gr_since_rows
        for g in combined_gr:
            write_grant_row(ri, g)
            ri += 1
        if not combined_gr:
            ri += 1

    m_un = tbl_s3.rows[ri].cells[0].merge(tbl_s3.rows[ri].cells[4])
    fill_rtl_cell(m_un, "הגשות ללא זכיה", bold=True, shade="EDEDED")
    ri += 1
    for g in grants_unfunded:
        write_grant_row(ri, g)
        ri += 1

    # ד. הנחיה של סטודנטים לתארים מתקדמים
    add_rtl_p(doc, "ד. הנחיה של סטודנטים לתארים מתקדמים", bold=True, size=11, space_before=8, keep_with_next=True)
    ma_done = len(sup.get("ma_past", []))
    ma_cur = len(sup.get("ma_current", []))
    phd_done = len(sup.get("phd_past", []))
    phd_cur = len(sup.get("phd_current", []))

    tbl_s4 = doc.add_table(rows=3, cols=6)
    tbl_s4.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_rtl_table(tbl_s4)
    set_table_borders(tbl_s4)
    # Row 0 merged pairs: סה"כ | בכתיבה | סיימו
    tbl_s4.rows[0].cells[0].merge(tbl_s4.rows[0].cells[1])
    tbl_s4.rows[0].cells[2].merge(tbl_s4.rows[0].cells[3])
    tbl_s4.rows[0].cells[4].merge(tbl_s4.rows[0].cells[5])
    fill_rtl_cell(tbl_s4.rows[0].cells[0], 'סה"כ', bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, shade="EDEDED")
    fill_rtl_cell(tbl_s4.rows[0].cells[2], "בכתיבה", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, shade="EDEDED")
    fill_rtl_cell(tbl_s4.rows[0].cells[4], "סיימו", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, shade="EDEDED")
    for ci, h in enumerate(("מ.א.", "דוקט'", "מ.א.", "דוקט'", "מ.א.", "דוקט'")):
        fill_rtl_cell(tbl_s4.rows[1].cells[ci], h, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, shade="F7F7F7")
    for ci, val in enumerate((ma_done + ma_cur, phd_done + phd_cur, ma_cur, phd_cur, ma_done, phd_done)):
        fill_rtl_cell(tbl_s4.rows[2].cells[ci], str(val), align=WD_ALIGN_PARAGRAPH.CENTER)

    # ה. משובי הוראה
    add_rtl_p(
        doc,
        "ה. משובי הוראה",
        bold=True,
        size=11,
        space_before=8,
        keep_with_next=True,
    )
    tbl_s5 = doc.add_table(rows=2, cols=2)
    tbl_s5.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_rtl_table(tbl_s5)
    set_table_borders(tbl_s5)
    fill_rtl_cell(tbl_s5.rows[0].cells[0], "גודל כיתה ממוצע", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, shade="EDEDED")
    fill_rtl_cell(tbl_s5.rows[0].cells[1], "ממוצע משובי הוראה", bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, shade="EDEDED")
    fill_rtl_cell(tbl_s5.rows[1].cells[0], "", align=WD_ALIGN_PARAGRAPH.CENTER)
    fill_rtl_cell(tbl_s5.rows[1].cells[1], "", align=WD_ALIGN_PARAGRAPH.CENTER)

    # --- Conditional Appendices ---
    if meta.get("track") == "parallel_teaching":
        # נספח א'
        doc.add_page_break()
        add_rtl_p(doc, "נספח א' - מיועד למסלול המקביל (המורים)", bold=True, underline=True, size=13)
        add_rtl_p(doc, f"הפקולטה: {meta.get('faculty_he', '___________')}    |    המחלקה: {meta.get('department_he', '___________')}    |    שם המורה: {personal.get('name_he', '___________')}")
        add_rtl_p(doc, "א. שאלון על טיב ההוראה ופעילות אקדמית (למילוי על ידי ראש המחלקה):", bold=True, underline=True, space_before=6)
        for q in (
            "א. האם המורה מתמסר להוראה ודואג לחדש את הרצאותיו ולעדכנן?",
            "ב. האם הוא משפר את שיטות ההוראה, ודואג לעזרי לימוד וכיוצ\"ב?",
            "ג. באיזו מידה הוא מקיים קשר עם התלמידים גם מחוץ למסגרת השיעורים הפורמלית?",
            "ד. האם הוא מוכן למלא תפקידי הוראה שהמחלקה מטילה עליו?",
            "ה. חוות דעת כללית על עבודתו כמורה: ☐ מצטיין  ☐ טוב מאוד (10% עליונים)  ☐ טוב (רבעון עליון)  ☐ חציון עליון  ☐ מתחת לזה",
            "ו. השתלבות בעבודת המחלקה:",
            "ז. נתונים על תפקידים שהיו מוטלים על המורה בשנים האחרונות, פרט להוראה, והערכה על ביצועם:",
            "ח. מידע אחר על פעילות המורה מחוץ לאוניברסיטה:",
        ):
            add_rtl_p(doc, q, space_after=8)
        add_rtl_p(doc, "שם ראש המחלקה: _______________     חתימה: _______________     תאריך: _______________", bold=True, space_before=12)

        # נספח ב'
        doc.add_page_break()
        add_rtl_p(doc, "נספח ב' - מיועד למסלול המקביל (המורים)", bold=True, underline=True, size=13)
        add_rtl_p(doc, "דין וחשבון על ביקור בשיעור", bold=True, underline=True, size=13, align=WD_ALIGN_PARAGRAPH.CENTER)
        add_rtl_p(doc, "נושא הקורס: __________________________________________________")
        add_rtl_p(doc, "סוג השיעור: הרצאה – תרגיל – לימודי יסוד – מעבדה   |   תאריך: ___________   |   מספר תלמידים: _______")
        for q in (
            "1. באיזו מידה הקנה השיעור מידע?",
            "2. באיזו מידה שלט המורה בחומר?",
            "3. באיזו מידה היה השיעור מעניין מעורר מחשבה?",
            "4. האם השיעור היה מתוכנן כראוי?",
            "5. מה דעתך הכללית על כישוריו הפדגוגיים והדידקטיים של המורה?",
            "6. השתתפות התלמידים בשיעור:",
            "7. מה הייתה התייחסות המורה לשאלות התלמידים?",
            "8. מהי הערכתך הכללית את השיעור?",
            "9. הערות נוספות:",
        ):
            add_rtl_p(doc, q, space_after=8)
        add_rtl_p(doc, "שם המורה המבקר: _______________     חתימת המורה המבקר: _______________     תאריך: _______________", bold=True, space_before=12)

    # נספח ג' (הצהרה על קרבה משפחתית) — always included if has_relative_at_biu is True
    if has_rel:
        doc.add_page_break()
        rel = personal.get("relative_details", {})
        emp_type = rel.get("employment_type", "")
        add_rtl_p(doc, "נספח ג'", bold=True, underline=True, size=13)
        add_rtl_p(
            doc,
            "הצהרה על קרבה משפחתית לעובד האוניברסיטה, למתנדב או לחבר מוסדות עמותת האוניברסיטה",
            bold=True,
            underline=True,
            size=12,
            align=WD_ALIGN_PARAGRAPH.CENTER,
        )
        add_rtl_p(doc, f"תאריך: {meta.get('date_hebrew', '____________')}")
        add_rtl_p(doc, f"1. נתונים אישיים:   שם המועמד/ת בעברית: {personal.get('name_he', '')}    |    מס' ת\"ז: {personal.get('id_number', '')}")
        add_rtl_p(doc, f"2. קרבה משפחתית לעובד האוניברסיטה, למתנדב או לחבר מוסדות עמותת האוניברסיטה:   {box(True)} קיים     {box(False)} לא קיים")
        add_rtl_p(doc, "עובד האוניברסיטה מועסק:", bold=True)
        for code, label in (
            ("admin", "במינהל"),
            ("academic", "באקדמיה"),
            ("research_grant", 'ע"ח תקציב מחקר'),
            ("association", "מוסדות העמותה"),
            ("volunteer", "מתנדב"),
        ):
            add_rtl_p(doc, f"    {box(emp_type == code)}  {label}", space_after=2)
        add_rtl_p(doc, f"שם עובד האוניברסיטה / שם החבר בוועדת העמותה: {rel.get('name', '__________________')}", space_before=6)
        add_rtl_p(doc, f"הגוף בו מועסק/מתנדב קרוב המשפחה: {rel.get('unit', '__________________')}    |    קרבה: {rel.get('relationship', '__________________')}")
        add_rtl_p(doc, "חתימת המועמד: _______________________          תאריך: _______________", bold=True, space_before=18)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))
    print(f"Successfully generated Hebrew Proposal Form: {output_path}")


def main():
    if len(sys.argv) != 3:
        print("Usage: generate_proposal_form.py <candidate_data.json> <output.docx>", file=sys.stderr)
        sys.exit(1)
    input_path = Path(sys.argv[1])
    output_path = Path(sys.argv[2])
    data = json.loads(input_path.read_text(encoding="utf-8"))
    build_proposal_form(data, output_path)


if __name__ == "__main__":
    main()
