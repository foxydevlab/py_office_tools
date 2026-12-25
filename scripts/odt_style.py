#!/usr/bin/env python3
"""
odt_style.py — Option 5: Style ODT & Auto-Promote Structural Headings
Module: scripts/odt_style.py

Workflow:
  1. Runs Pre-Flight Inspection (doc_structure.inspect_odt)
  2. Reports existing text:h outline tags vs. visual/semantic text:p heading candidates
  3. Offers interactive choice to promote detected headings to true text:h (outline-level 1..3)
  4. Applies JSON typography preset (Liberation Sans + Noto Naskh Arabic CTL compensation)
     and sets proper RTL/LTR paragraph writing-mode based on dominant script
"""

import sys
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from odf.opendocument import load as odf_load
from odf import style as odf_style
from odf import text as odf_text

from doc_structure import (
    _odf_plain_text,
    dominant_direction,
    inspect_odt,
    promote_odt_headings,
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


def _ensure_odt_paragraph_style(
    doc,
    style_name: str,
    latin_font: str,
    arabic_font: str,
    size_pt: float,
    ar_boost_pt: float,
    bold: bool = False,
    color_hex: str = "#1A1A1A",
    direction: str = "LTR",
    line_height_pct: int = 115,
    margin_top_pt: float = 0.0,
    margin_bottom_pt: float = 6.0,
    keep_with_next: bool = False,
) -> str:
    """Creates or replaces an automatic paragraph style in ODT with Latin + Arabic CTL settings."""
    for existing in list(doc.automaticstyles.childNodes):
        if getattr(existing, "getAttribute", None) and existing.getAttribute("name") == style_name:
            doc.automaticstyles.removeChild(existing)

    st = odf_style.Style(name=style_name, family="paragraph")

    p_props = {
        "lineheight": f"{line_height_pct}%",
        "margintop": f"{margin_top_pt}pt",
        "marginbottom": f"{margin_bottom_pt}pt",
    }
    if direction == "RTL":
        p_props["writingmode"] = "rl-tb"
        p_props["textalign"] = "right"
    else:
        p_props["writingmode"] = "lr-tb"
        p_props["textalign"] = "left"

    if keep_with_next:
        p_props["keepwithnext"] = "always"

    st.addElement(odf_style.ParagraphProperties(**p_props))

    ar_pt = round(size_pt + ar_boost_pt, 1)
    t_props = {
        "fontname": latin_font,
        "fontnamecomplex": arabic_font,
        "fontsize": f"{size_pt}pt",
        "fontsizecomplex": f"{ar_pt}pt",
        "color": color_hex if color_hex.startswith("#") else f"#{color_hex}",
    }
    if bold:
        t_props["fontweight"] = "bold"
        t_props["fontweightcomplex"] = "bold"

    st.addElement(odf_style.TextProperties(**t_props))
    doc.automaticstyles.addElement(st)
    return style_name


def style_odt_file(input_path: str = None, preset_name: str = None, auto_promote: bool = False) -> str:
    if not input_path:
        input_path = pick_file("Select ODT file to style", "*.odt|OpenDocument Text")
    if not input_path:
        console.print("[yellow]No file selected.[/yellow]")
        return ""

    tracker = JobTracker("Option 5: Style ODT", input_path)

    # 1. Pre-Flight Inspection
    inspection = inspect_odt(input_path)
    show_inspection_report(inspection, show_preview=10)

    if auto_promote:
        action = "promote" if inspection.candidates else "keep_as_is"
    else:
        action = prompt_structure_action(inspection)

    if action == "cancel":
        tracker.finish("CANCELLED")
        return ""

    preset = load_template_preset(preset_name)
    tracker.log(f"Loaded preset: {preset.get('name', 'Default')}")

    doc = odf_load(input_path)

    # 2. Promote detected headings to true text:h outline-level nodes if chosen
    if action == "promote" and inspection.candidates:
        promoted_count = promote_odt_headings(doc, inspection.candidates)
        tracker.log(f"Promoted {promoted_count} heading(s) to true ODT text:h outline levels.")

    latin_font = preset.get("latin_font", "Liberation Sans")
    arabic_font = preset.get("arabic_font", "Noto Naskh Arabic")
    body_pt = float(preset.get("body_size_pt", 11.0))
    ar_boost = float(preset.get("arabic_size_boost_pt", 1.5))
    line_pct = int(round(float(preset.get("line_spacing", 1.15)) * 100))
    space_after = float(preset.get("space_after_pt", 6.0))

    h1_pt = float(preset.get("h1_size_pt", 18.0))
    h2_pt = float(preset.get("h2_size_pt", 15.0))
    h3_pt = float(preset.get("h3_size_pt", 13.0))

    h1_color = preset.get("h1_color", "#1B365D")
    h2_color = preset.get("h2_color", "#2B547E")
    h3_color = preset.get("h3_color", "#1F4E78")
    body_color = preset.get("body_color", "#1A1A1A")

    # Pre-register LTR and RTL automatic styles for H1, H2, H3, and Body
    style_cache = {}
    for direction in ("LTR", "RTL"):
        style_cache[("H1", direction)] = _ensure_odt_paragraph_style(
            doc, f"PyOffice_H1_{direction}", latin_font, arabic_font, h1_pt, ar_boost,
            bold=True, color_hex=h1_color, direction=direction, line_height_pct=115,
            margin_top_pt=14.0, margin_bottom_pt=6.0, keep_with_next=True,
        )
        style_cache[("H2", direction)] = _ensure_odt_paragraph_style(
            doc, f"PyOffice_H2_{direction}", latin_font, arabic_font, h2_pt, ar_boost,
            bold=True, color_hex=h2_color, direction=direction, line_height_pct=115,
            margin_top_pt=11.0, margin_bottom_pt=4.0, keep_with_next=True,
        )
        style_cache[("H3", direction)] = _ensure_odt_paragraph_style(
            doc, f"PyOffice_H3_{direction}", latin_font, arabic_font, h3_pt, ar_boost,
            bold=True, color_hex=h3_color, direction=direction, line_height_pct=115,
            margin_top_pt=8.0, margin_bottom_pt=3.0, keep_with_next=True,
        )
        style_cache[("BODY", direction)] = _ensure_odt_paragraph_style(
            doc, f"PyOffice_Body_{direction}", latin_font, arabic_font, body_pt, ar_boost,
            bold=False, color_hex=body_color, direction=direction, line_height_pct=line_pct,
            margin_top_pt=0.0, margin_bottom_pt=space_after, keep_with_next=False,
        )

    # 3. Apply styles to all text:h and text:p blocks
    styled_blocks = 0
    for node in doc.text.childNodes:
        tag = getattr(node, "qname", None)
        if not tag or tag[1] not in ("h", "p"):
            continue
        txt = _odf_plain_text(node)
        if not txt:
            continue

        direction = dominant_direction(txt)
        if tag[1] == "h":
            lvl_raw = node.getAttribute("outlinelevel") or "1"
            lvl = max(1, min(3, int(lvl_raw))) if str(lvl_raw).isdigit() else 1
            node.setAttribute("stylename", style_cache[(f"H{lvl}", direction)])
        else:
            node.setAttribute("stylename", style_cache[("BODY", direction)])
        styled_blocks += 1

    tracker.log(f"Styled {styled_blocks} ODT block(s) with bilingual CTL fonts and writing-mode.")
    out_path = get_versioned_output_path(input_path, suffix="styled", ext=".odt")
    doc.save(str(out_path))
    tracker.finish("SUCCESS", str(out_path))
    return str(out_path)


if __name__ == "__main__":
    arg_file = sys.argv[1] if len(sys.argv) > 1 else None
    style_odt_file(arg_file)
