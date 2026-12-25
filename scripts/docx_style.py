#!/usr/bin/env python3
"""
docx_style.py — Option 1: DOCX Typography, Margins & Structural Heading Promotion
Module: scripts/docx_style.py
"""

import sys
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import docx
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

from doc_structure import (
    ARABIC_CHAR_RE,
    dominant_direction,
    inspect_docx,
    promote_docx_headings,
)
from utils import (
    JobTracker,
    console,
    get_versioned_output_path,
    load_template_preset,
    pick_file,
    prompt_structure_action,
    show_inspection_report,
)


def _set_run_fonts(run, latin_font: str, arabic_font: str, pt_size: float, ar_boost: float, is_bold: bool = None, hex_color: str = None) -> None:
    text = run.text or ""
    has_ar = bool(ARABIC_CHAR_RE.search(text))
    effective_size = pt_size + (ar_boost if has_ar else 0.0)

    run.font.name = arabic_font if has_ar else latin_font
    run.font.size = Pt(effective_size)
    if is_bold is not None:
        run.bold = is_bold
    if hex_color:
        clean_hex = hex_color.lstrip("#")
        run.font.color.rgb = RGBColor.from_string(clean_hex)

    rPr = run._r.get_or_add_rPr()
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        rFonts = OxmlElement("w:rFonts")
        rPr.insert(0, rFonts)
    rFonts.set(qn("w:ascii"), latin_font)
    rFonts.set(qn("w:hAnsi"), latin_font)
    rFonts.set(qn("w:cs"), arabic_font)

    szCs = rPr.find(qn("w:szCs"))
    if szCs is None:
        szCs = OxmlElement("w:szCs")
        rPr.append(szCs)
    szCs.set(qn("w:val"), str(int(round((pt_size + ar_boost) * 2))))

    if has_ar:
        if rPr.find(qn("w:rtl")) is None:
            rPr.append(OxmlElement("w:rtl"))


def _get_jc_val(pPr) -> str | None:
    jc = pPr.find(qn("w:jc"))
    return jc.get(qn("w:val")) if jc is not None else None


def _set_para_direction(para, direction: str) -> None:
    pPr = para._p.get_or_add_pPr()
    bidi = pPr.find(qn("w:bidi"))
    jc_val = _get_jc_val(pPr)

    if direction == "RTL":
        if bidi is None:
            pPr.append(OxmlElement("w:bidi"))
        if jc_val in (None, "left", "start"):
            para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        if bidi is not None:
            pPr.remove(bidi)
        if jc_val == "end":
            para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        elif jc_val == "start":
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT


def style_docx_file(input_path: str = None, preset_name: str = "standard_a4") -> str:
    if not input_path:
        input_path = pick_file("Select DOCX file to style", "*.docx|Word Documents (*.docx)")
    if not input_path:
        return ""

    tracker = JobTracker("Option 1: Style DOCX", input_path)
    try:
        inspection = inspect_docx(input_path)
        show_inspection_report(inspection, show_preview=10)

        action = "KEEP"
        if inspection.status in ("VISUAL_HEADINGS_ONLY", "MIXED_STRUCTURE") and inspection.candidates:
            action = prompt_structure_action(inspection)
            if action == "CANCEL":
                tracker.finish("CANCELLED")
                return ""

        preset = load_template_preset(preset_name)
        console.print(f"[cyan]• Loaded preset:[/cyan] {preset.get('name', preset_name)}")

        doc = docx.Document(input_path)

        if action == "PROMOTE":
            promoted = promote_docx_headings(doc, inspection.candidates)
            tracker.log(f"Promoted {promoted} visual/semantic heading(s) to real Heading 1-3 tags.")

        for section in doc.sections:
            section.top_margin = Cm(float(preset.get("margin_top_cm", 2.0)))
            section.bottom_margin = Cm(float(preset.get("margin_bottom_cm", 2.0)))
            section.left_margin = Cm(float(preset.get("margin_left_cm", 2.0)))
            section.right_margin = Cm(float(preset.get("margin_right_cm", 2.0)))

        latin_font = preset.get("latin_font", "Liberation Sans")
        arabic_font = preset.get("arabic_font", "Noto Naskh Arabic")
        ar_boost = float(preset.get("arabic_size_boost_pt", 1.5))
        body_pt = float(preset.get("body_size_pt", 11.0))
        h1_pt = float(preset.get("h1_size_pt", 18.0))
        h2_pt = float(preset.get("h2_size_pt", 15.0))
        h3_pt = float(preset.get("h3_size_pt", 13.0))
        line_spacing = float(preset.get("line_spacing", 1.25))

        h1_color = preset.get("h1_color", "#1B365D")
        h2_color = preset.get("h2_color", "#2B547E")
        h3_color = preset.get("h3_color", "#1F4E79")
        body_color = preset.get("body_color", "#1A1A1A")

        styled_headings = 0
        styled_body = 0

        for para in doc.paragraphs:
            txt = (para.text or "").strip()
            if not txt:
                continue

            sname = (para.style.name or "").lower() if para.style else ""
            direction = dominant_direction(txt)
            _set_para_direction(para, direction)

            pf = para.paragraph_format
            if "heading 1" in sname:
                pf.space_before = Pt(14)
                pf.space_after = Pt(6)
                pf.line_spacing = 1.15
                pf.keep_with_next = True
                for r in para.runs:
                    _set_run_fonts(r, latin_font, arabic_font, h1_pt, ar_boost, is_bold=True, hex_color=h1_color)
                styled_headings += 1
            elif "heading 2" in sname:
                pf.space_before = Pt(11)
                pf.space_after = Pt(4)
                pf.line_spacing = 1.15
                pf.keep_with_next = True
                for r in para.runs:
                    _set_run_fonts(r, latin_font, arabic_font, h2_pt, ar_boost, is_bold=True, hex_color=h2_color)
                styled_headings += 1
            elif "heading 3" in sname:
                pf.space_before = Pt(8)
                pf.space_after = Pt(3)
                pf.line_spacing = 1.15
                pf.keep_with_next = True
                for r in para.runs:
                    _set_run_fonts(r, latin_font, arabic_font, h3_pt, ar_boost, is_bold=True, hex_color=h3_color)
                styled_headings += 1
            else:
                pf.space_before = Pt(0)
                pf.space_after = Pt(float(preset.get("paragraph_after_pt", 5.0)))
                pf.line_spacing = line_spacing
                for r in para.runs:
                    _set_run_fonts(r, latin_font, arabic_font, body_pt, ar_boost, is_bold=None, hex_color=body_color)
                styled_body += 1

        out_path = get_versioned_output_path(input_path, suffix="styled", ext=".docx")
        doc.save(str(out_path))
        tracker.log(f"Styled {styled_headings} heading(s) and {styled_body} body paragraph(s) using '{preset_name}'.")
        tracker.finish("SUCCESS", str(out_path))
        return str(out_path)
    except Exception as exc:
        tracker.log(f"Error: {exc}")
        tracker.finish("FAILED")
        raise


if __name__ == "__main__":
    style_docx_file()
