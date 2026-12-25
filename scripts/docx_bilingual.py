#!/usr/bin/env python3
"""
docx_bilingual.py — Option 2: Bilingual Arabic-English Direction & Script Formatter
Module: scripts/docx_bilingual.py

Fixes mixed Arabic/English direction & run properties without breaking Heading 1..3 tags:
  1. Runs Pre-Flight Inspection (inspect_docx) so you see heading status first
  2. Lets you choose alignment policy:
       - Smart Dominant-Script Alignment (Arabic lines RTL/Right, English/Bilingual headers LTR/Left) [Default]
       - Uniform Left-Aligned (Translation layout anchored to English)
       - Uniform Right-Aligned (Translation layout anchored to Arabic)
  3. Applies proper <w:bidi/> paragraph direction, run-level <w:rtl/> + <w:cs/> on Arabic runs,
     and Arabic optical font size boost while preserving all Heading 1..3 outline levels.
"""

import sys
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import docx
import questionary
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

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


def _has_arabic(text: str) -> bool:
    return bool(ARABIC_CHAR_RE.search(text or ""))


def _apply_paragraph_direction(para, mode: str) -> None:
    """
    Sets XML <w:bidi/> and alignment cleanly:
      - 'RTL': <w:bidi/> + Right alignment
      - 'LTR': removes <w:bidi/> + Left alignment (unless centered)
    """
    pPr = para._p.get_or_add_pPr()
    for old in pPr.findall(qn("w:bidi")):
        pPr.remove(old)

    if mode == "RTL":
        pPr.append(OxmlElement("w:bidi"))
        if para.alignment != WD_ALIGN_PARAGRAPH.CENTER:
            para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    else:
        if para.alignment not in (WD_ALIGN_PARAGRAPH.CENTER, WD_ALIGN_PARAGRAPH.JUSTIFY):
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT


def _format_runs_bilingual(para, latin_font: str, arabic_font: str, ar_boost_pt: float) -> None:
    """
    Ensures Arabic runs carry w:rtl + w:cs + optical font boost while Latin runs keep LTR flow.
    """
    for run in para.runs:
        txt = run.text or ""
        if not txt.strip():
            continue

        rPr = run._r.get_or_add_rPr()
        rFonts = rPr.find(qn("w:rFonts"))
        if rFonts is None:
            rFonts = OxmlElement("w:rFonts")
            rPr.insert(0, rFonts)

        rFonts.set(qn("w:ascii"), latin_font)
        rFonts.set(qn("w:hAnsi"), latin_font)
        rFonts.set(qn("w:cs"), arabic_font)

        has_ar = _has_arabic(txt)
        for old_rtl in rPr.findall(qn("w:rtl")):
            rPr.remove(old_rtl)

        if has_ar:
            rPr.append(OxmlElement("w:rtl"))
            run.font.name = arabic_font
            if run.font.size and ar_boost_pt > 0:
                base_pt = run.font.size.pt
                szCs = rPr.find(qn("w:szCs"))
                if szCs is None:
                    szCs = OxmlElement("w:szCs")
                    rPr.append(szCs)
                szCs.set(qn("w:val"), str(int(round((base_pt + ar_boost_pt) * 2))))
        else:
            run.font.name = latin_font


def format_bilingual_docx(input_path: str = None, alignment_policy: str = None) -> str:
    if not input_path:
        input_path = pick_file("Select DOCX file for Bilingual RTL/LTR Formatting", "*.docx|Word Documents")
    if not input_path:
        console.print("[yellow]No file selected.[/yellow]")
        return ""

    tracker = JobTracker("Option 2: Bilingual DOCX", input_path)

    # 1. Pre-Flight Inspection
    inspection = inspect_docx(input_path)
    show_inspection_report(inspection, show_preview=6)

    struct_action = prompt_structure_action(inspection)
    if struct_action == "cancel":
        tracker.finish("CANCELLED")
        return ""

    # 2. Choose Alignment Policy
    if not alignment_policy:
        choice = questionary.select(
            "Choose bilingual alignment mode:",
            choices=[
                "1. Smart Dominant-Script (Arabic RTL/Right, English & Bilingual Headers LTR/Left) [Recommended]",
                "2. Uniform Left-Aligned (Translation layout anchored to English)",
                "3. Uniform Right-Aligned (Translation layout anchored to Arabic)",
            ],
        ).ask()
        if not choice:
            tracker.finish("CANCELLED")
            return ""
        if choice.startswith("2."):
            alignment_policy = "UNIFORM_LTR"
        elif choice.startswith("3."):
            alignment_policy = "UNIFORM_RTL"
        else:
            alignment_policy = "SMART"

    preset = load_template_preset("standard_a4")
    latin_font = preset.get("latin_font", "Liberation Sans")
    arabic_font = preset.get("arabic_font", "Noto Naskh Arabic")
    ar_boost = float(preset.get("arabic_size_boost_pt", 1.5))

    doc = docx.Document(input_path)

    if struct_action == "promote" and inspection.candidates:
        promoted = promote_docx_headings(doc, inspection.candidates)
        tracker.log(f"Promoted {promoted} heading(s) to Heading 1-3 before bilingual pass.")

    # 3. Process all body paragraphs while preserving Heading 1..3 styles
    rtl_count = 0
    ltr_count = 0
    for para in doc.paragraphs:
        txt = (para.text or "").strip()
        if not txt:
            continue

        if alignment_policy == "UNIFORM_LTR":
            mode = "LTR"
        elif alignment_policy == "UNIFORM_RTL":
            mode = "RTL"
        else:
            mode = dominant_direction(txt)

        _apply_paragraph_direction(para, mode)
        _format_runs_bilingual(para, latin_font, arabic_font, ar_boost)
        if mode == "RTL":
            rtl_count += 1
        else:
            ltr_count += 1

    # 4. Also fix direction inside table cells
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for para in cell.paragraphs:
                    txt = (para.text or "").strip()
                    if not txt:
                        continue
                    mode = dominant_direction(txt) if alignment_policy == "SMART" else (
                        "RTL" if alignment_policy == "UNIFORM_RTL" else "LTR"
                    )
                    _apply_paragraph_direction(para, mode)
                    _format_runs_bilingual(para, latin_font, arabic_font, ar_boost)

    tracker.log(f"Applied bilingual formatting ({alignment_policy}): {ltr_count} LTR paragraphs, {rtl_count} RTL paragraphs.")
    out_path = get_versioned_output_path(input_path, suffix="bilingual")
    doc.save(str(out_path))
    tracker.finish("SUCCESS", str(out_path))
    return str(out_path)


if __name__ == "__main__":
    arg_file = sys.argv[1] if len(sys.argv) > 1 else None
    format_bilingual_docx(arg_file)
