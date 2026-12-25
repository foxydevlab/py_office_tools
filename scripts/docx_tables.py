#!/usr/bin/env python3
"""
docx_tables.py — Option 3: Professional DOCX Table Styler (Bilingual-Safe)
Module: scripts/docx_tables.py

Features:
  1. Runs Pre-Flight Inspection (inspect_docx) & reports table count before styling
  2. Preserves all existing Heading 1..3 styles and document outline levels
  3. Applies crisp borders, cell padding, header row shading, zebra striping,
     repeating headers across page breaks (w:tblHeader), and row split protection (w:cantSplit)
  4. Automatically detects Arabic-dominant tables and sets <w:bidiVisual/> + RTL cell alignment
"""

import sys
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import docx
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor

from doc_structure import ARABIC_CHAR_RE, LATIN_CHAR_RE, dominant_direction, inspect_docx
from utils import (
    JobTracker,
    console,
    get_versioned_output_path,
    load_template_preset,
    pick_file,
    show_inspection_report,
)


def _set_cell_shading(cell, hex_color: str) -> None:
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:shd")):
        tcPr.remove(old)
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color.lstrip("#")}"/>')
    tcPr.append(shd)


def _set_cell_margins(cell, top: int = 90, bottom: int = 90, left: int = 130, right: int = 130) -> None:
    """Sets cell padding in dxa (20 dxa = 1 pt)."""
    tcPr = cell._tc.get_or_add_tcPr()
    for old in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(old)
    tcMar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        node = OxmlElement(f"w:{side}")
        node.set(qn("w:w"), str(val))
        node.set(qn("w:type"), "dxa")
        tcMar.append(node)
    tcPr.append(tcMar)


def _set_table_borders(table, border_color: str = "C5D1DF") -> None:
    tblPr = table._tbl.tblPr
    for old in tblPr.findall(qn("w:tblBorders")):
        tblPr.remove(old)
    color = border_color.lstrip("#")
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        f'  <w:top w:val="single" w:sz="6" w:space="0" w:color="{color}"/>'
        f'  <w:bottom w:val="single" w:sz="8" w:space="0" w:color="{color}"/>'
        f'  <w:left w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'  <w:right w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'  <w:insideH w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f'  <w:insideV w:val="single" w:sz="4" w:space="0" w:color="{color}"/>'
        f"</w:tblBorders>"
    )
    tblPr.append(borders)


def _table_is_arabic_dominant(table) -> bool:
    ar_count = 0
    en_count = 0
    for row in table.rows:
        for cell in row.cells:
            txt = cell.text or ""
            ar_count += len(ARABIC_CHAR_RE.findall(txt))
            en_count += len(LATIN_CHAR_RE.findall(txt))
    return ar_count > en_count


def _style_cell_text(cell, is_header: bool, latin_font: str, arabic_font: str, base_pt: float, ar_boost: float) -> None:
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    for para in cell.paragraphs:
        txt = (para.text or "").strip()
        if not txt:
            continue
        para.paragraph_format.space_before = Pt(1)
        para.paragraph_format.space_after = Pt(1)
        para.paragraph_format.line_spacing = 1.12

        direction = dominant_direction(txt)
        pPr = para._p.get_or_add_pPr()
        for old in pPr.findall(qn("w:bidi")):
            pPr.remove(old)
        if direction == "RTL":
            pPr.append(OxmlElement("w:bidi"))
            if para.alignment != WD_ALIGN_PARAGRAPH.CENTER:
                para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        else:
            if para.alignment == WD_ALIGN_PARAGRAPH.RIGHT:
                para.alignment = WD_ALIGN_PARAGRAPH.LEFT

        for run in para.runs:
            r_txt = run.text or ""
            if not r_txt.strip():
                continue
            has_ar = bool(ARABIC_CHAR_RE.search(r_txt))
            rPr = run._r.get_or_add_rPr()
            rFonts = rPr.find(qn("w:rFonts"))
            if rFonts is None:
                rFonts = OxmlElement("w:rFonts")
                rPr.insert(0, rFonts)
            rFonts.set(qn("w:ascii"), latin_font)
            rFonts.set(qn("w:hAnsi"), latin_font)
            rFonts.set(qn("w:cs"), arabic_font)

            target_pt = base_pt + (ar_boost if has_ar else 0.0)
            run.font.name = arabic_font if has_ar else latin_font
            run.font.size = Pt(target_pt)
            if is_header:
                run.bold = True
                run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)
            else:
                run.font.color.rgb = RGBColor(0x1E, 0x24, 0x2B)


def style_docx_tables(input_path: str = None) -> str:
    if not input_path:
        input_path = pick_file("Select DOCX file to style tables", "*.docx|Word Documents")
    if not input_path:
        console.print("[yellow]No file selected.[/yellow]")
        return ""

    tracker = JobTracker("Option 3: Style DOCX Tables", input_path)

    # 1. Pre-Flight Inspection
    inspection = inspect_docx(input_path)
    show_inspection_report(inspection, show_preview=0)

    doc = docx.Document(input_path)
    table_count = len(doc.tables)
    if table_count == 0:
        console.print("[yellow]No tables found in this document. Nothing to style.[/yellow]")
        tracker.finish("CANCELLED")
        return ""

    preset = load_template_preset("standard_a4")
    latin_font = preset.get("latin_font", "Liberation Sans")
    arabic_font = preset.get("arabic_font", "Noto Naskh Arabic")
    cell_pt = max(9.5, float(preset.get("body_size_pt", 11.0)) - 1.0)
    ar_boost = float(preset.get("arabic_size_boost_pt", 1.5))

    header_bg = preset.get("table_header_bg", "1B365D")
    zebra_bg = preset.get("table_zebra_bg", "F4F7FA")

    # 2. Style every table while keeping all Heading 1..3 paragraphs untouched
    for t_idx, table in enumerate(doc.tables, start=1):
        _set_table_borders(table, "C5D1DF")
        tblPr = table._tbl.tblPr

        # Set visual RTL table direction if Arabic-dominant
        for old_bidi in tblPr.findall(qn("w:bidiVisual")):
            tblPr.remove(old_bidi)
        if _table_is_arabic_dominant(table):
            tblPr.append(OxmlElement("w:bidiVisual"))

        for r_idx, row in enumerate(table.rows):
            trPr = row._tr.get_or_add_trPr()
            # Prevent rows from splitting awkwardly across page breaks
            if trPr.find(qn("w:cantSplit")) is None:
                trPr.append(OxmlElement("w:cantSplit"))

            is_header = (r_idx == 0)
            if is_header and trPr.find(qn("w:tblHeader")) is None:
                trPr.append(OxmlElement("w:tblHeader"))

            bg = header_bg if is_header else (zebra_bg if r_idx % 2 == 0 else "FFFFFF")
            for cell in row.cells:
                _set_cell_shading(cell, bg)
                _set_cell_margins(cell)
                _style_cell_text(cell, is_header, latin_font, arabic_font, cell_pt, ar_boost)

    tracker.log(f"Styled {table_count} table(s) with repeating headers, cantSplit rows, and bilingual alignment.")
    out_path = get_versioned_output_path(input_path, suffix="tables")
    doc.save(str(out_path))
    tracker.finish("SUCCESS", str(out_path))
    return str(out_path)


if __name__ == "__main__":
    arg_file = sys.argv[1] if len(sys.argv) > 1 else None
    style_docx_tables(arg_file)
