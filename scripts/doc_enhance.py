#!/usr/bin/env python3
"""
doc_enhance.py — Option 8: Document Structure, Polish & Optional Enhancements
Module: scripts/doc_enhance.py

Sub-Options (All Non-Destructive -> output/*_v2.*):
  - 8A: Heading & Outline Inspector / Repair (promote visual headings to real Heading 1..3 / text:h)
  - 8B: Clickable Table of Contents (TOC) Generator (inserts TOC block at top of DOCX)
  - 8C: Headers, Footers & Page Numbers (adds clean 'Page X of Y' footer + optional document title header)
  - 8D: Whitespace, Blank-Line & Raw Divider Cleanup (collapses duplicate empty lines & cleans '---' / '___')
"""

import re
import sys
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import docx
import questionary
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Pt, RGBColor
from odf.opendocument import load as odf_load
from rich.table import Table

from doc_structure import (
    dominant_direction,
    inspect_document,
    promote_docx_headings,
    promote_odt_headings,
)
from utils import (
    JobTracker,
    console,
    get_versioned_output_path,
    pick_file,
    show_inspection_report,
)

RAW_DIVIDER_RE = re.compile(r"^[\s\-_=*~•·]{3,}$")


# ---------------------------------------------------------------------------
# 8A: Heading & Outline Inspector / Repair
# ---------------------------------------------------------------------------

def enhance_headings(input_path: str = None) -> str:
    if not input_path:
        input_path = pick_file(
            "Select DOCX or ODT file to inspect/repair headings",
            "*.docx *.odt|Office Documents (*.docx, *.odt)",
        )
    if not input_path:
        return ""

    tracker = JobTracker("Option 8A: Heading & Outline Repair", input_path)
    inspection = inspect_document(input_path)
    show_inspection_report(inspection, show_preview=12)

    if not inspection.candidates:
        console.print("[yellow]No candidate headings found to promote or repair.[/yellow]")
        tracker.finish("CANCELLED")
        return ""

    while True:
        choice = questionary.select(
            "Choose Heading & Outline action:",
            choices=[
                f"1. Promote all {len(inspection.candidates)} detected heading(s) to real Heading 1-3 tags [Recommended]",
                "2. View complete list of detected headings before saving",
                "3. Cancel",
            ],
        ).ask()
        if not choice or choice.startswith("3."):
            tracker.finish("CANCELLED")
            return ""
        if choice.startswith("2."):
            tbl = Table(title=f"Full Detected Structure ({len(inspection.candidates)} items)")
            tbl.add_column("#", style="dim", width=5)
            tbl.add_column("Level", style="cyan", width=7)
            tbl.add_column("Block", style="magenta", width=9)
            tbl.add_column("Title", style="white")
            tbl.add_column("Basis", style="dim")
            for i, c in enumerate(inspection.candidates, start=1):
                tbl.add_row(str(i), f"H{c.level}", str(c.location_index + 1), c.title, c.reason)
            console.print(tbl)
            continue
        if choice.startswith("1."):
            break

    ext = Path(input_path).suffix.lower()
    out_path = get_versioned_output_path(input_path, suffix="headings", ext=ext)

    if ext == ".docx":
        doc = docx.Document(input_path)
        cnt = promote_docx_headings(doc, inspection.candidates)
        doc.save(str(out_path))
    elif ext == ".odt":
        doc = odf_load(input_path)
        cnt = promote_odt_headings(doc, inspection.candidates)
        doc.save(str(out_path))
    else:
        console.print("[red]Unsupported file extension for 8A.[/red]")
        tracker.finish("FAILED")
        return ""

    tracker.log(f"Promoted {cnt} heading(s) to real structural outline tags.")
    tracker.finish("SUCCESS", str(out_path))
    return str(out_path)


# ---------------------------------------------------------------------------
# 8B: Clickable Table of Contents (TOC) Generator (DOCX)
# ---------------------------------------------------------------------------

def _insert_docx_toc_at_top(doc, toc_title: str = "Table of Contents") -> None:
    """Inserts a native Word/LibreOffice TOC field + page break at the start of the document."""
    first_para = doc.paragraphs[0] if doc.paragraphs else doc.add_paragraph()

    title_p = first_para.insert_paragraph_before(toc_title)
    title_p.paragraph_format.space_before = Pt(6)
    title_p.paragraph_format.space_after = Pt(10)
    title_p.paragraph_format.keep_with_next = True
    if dominant_direction(toc_title) == "RTL":
        title_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
        title_p._p.get_or_add_pPr().append(OxmlElement("w:bidi"))
    for r in title_p.runs:
        r.bold = True
        r.font.size = Pt(16)
        r.font.color.rgb = RGBColor(0x1B, 0x36, 0x5D)

    toc_p = first_para.insert_paragraph_before()
    run = toc_p.add_run()
    toc_switches = ' TOC \\o "1-3" \\h \\z \\u '
    fldChar_begin = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    instrText = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve">{toc_switches}</w:instrText>')
    fldChar_sep = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>')
    placeholder = parse_xml(f'<w:t {nsdecls("w")}>Open in LibreOffice Writer (Tools -> Update -> Update All) to populate page numbers.</w:t>')
    fldChar_end = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')

    run._r.append(fldChar_begin)
    run._r.append(instrText)
    run._r.append(fldChar_sep)
    run._r.append(placeholder)
    run._r.append(fldChar_end)

    pb_p = first_para.insert_paragraph_before()
    pb_run = pb_p.add_run()
    pb_run.add_break(docx.enum.text.WD_BREAK.PAGE)


def enhance_insert_toc(input_path: str = None) -> str:
    if not input_path:
        input_path = pick_file("Select DOCX file to insert Table of Contents", "*.docx|Word Documents")
    if not input_path:
        return ""

    tracker = JobTracker("Option 8B: Insert Clickable TOC", input_path)
    inspection = inspect_document(input_path)
    show_inspection_report(inspection, show_preview=6)

    if not inspection.candidates:
        console.print("[red]No headings detected—cannot build a Table of Contents from an unindexed document.[/red]")
        tracker.finish("FAILED")
        return ""

    toc_title = questionary.text(
        "Enter Table of Contents heading title:",
        default="Table of Contents / الفهرس",
    ).ask()
    if toc_title is None:
        tracker.finish("CANCELLED")
        return ""

    doc = docx.Document(input_path)
    if inspection.status in ("VISUAL_HEADINGS_ONLY", "MIXED_STRUCTURE"):
        cnt = promote_docx_headings(doc, inspection.candidates)
        tracker.log(f"Auto-promoted {cnt} heading(s) to Heading 1-3 so TOC detects every entry.")

    _insert_docx_toc_at_top(doc, toc_title=toc_title.strip() or "Table of Contents")
    out_path = get_versioned_output_path(input_path, suffix="toc", ext=".docx")
    doc.save(str(out_path))

    tracker.log("Inserted native TOC field (Levels 1-3) + page break at top of document.")
    tracker.finish("SUCCESS", str(out_path))
    return str(out_path)


# ---------------------------------------------------------------------------
# 8C: Headers, Footers & Page Numbers (DOCX)
# ---------------------------------------------------------------------------

def _append_field(run, field_name: str) -> None:
    fldChar1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    instrText = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> {field_name} </w:instrText>')
    fldChar2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="separate"/>')
    fldChar3 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


def enhance_headers_footers(input_path: str = None) -> str:
    if not input_path:
        input_path = pick_file("Select DOCX file to add Headers & Page Numbers", "*.docx|Word Documents")
    if not input_path:
        return ""

    header_txt = questionary.text(
        "Header text (leave blank for no header text):",
        default=Path(input_path).stem.replace("_", " "),
    ).ask()
    if header_txt is None:
        return ""

    add_page_nums = questionary.confirm("Add centered 'Page X of Y' footer?", default=True).ask()
    if add_page_nums is None:
        return ""

    tracker = JobTracker("Option 8C: Headers & Page Numbers", input_path)
    doc = docx.Document(input_path)

    for section in doc.sections:
        if header_txt.strip():
            hdr = section.header
            hp = hdr.paragraphs[0] if hdr.paragraphs else hdr.add_paragraph()
            hp.text = header_txt.strip()
            hp.alignment = (
                WD_ALIGN_PARAGRAPH.RIGHT
                if dominant_direction(header_txt) == "RTL"
                else WD_ALIGN_PARAGRAPH.LEFT
            )
            for r in hp.runs:
                r.font.size = Pt(9.5)
                r.font.color.rgb = RGBColor(0x5A, 0x65, 0x77)

        if add_page_nums:
            ftr = section.footer
            fp = ftr.paragraphs[0] if ftr.paragraphs else ftr.add_paragraph()
            fp.text = ""
            fp.alignment = WD_ALIGN_PARAGRAPH.CENTER

            r1 = fp.add_run("Page ")
            r1.font.size = Pt(9.5)
            r1.font.color.rgb = RGBColor(0x5A, 0x65, 0x77)

            r_pg = fp.add_run()
            r_pg.font.size = Pt(9.5)
            r_pg.font.color.rgb = RGBColor(0x5A, 0x65, 0x77)
            _append_field(r_pg, "PAGE")

            r2 = fp.add_run(" of ")
            r2.font.size = Pt(9.5)
            r2.font.color.rgb = RGBColor(0x5A, 0x65, 0x77)

            r_num = fp.add_run()
            r_num.font.size = Pt(9.5)
            r_num.font.color.rgb = RGBColor(0x5A, 0x65, 0x77)
            _append_field(r_num, "NUMPAGES")

    out_path = get_versioned_output_path(input_path, suffix="numbered", ext=".docx")
    doc.save(str(out_path))
    tracker.log("Applied clean header and dynamic 'Page X of Y' footer.")
    tracker.finish("SUCCESS", str(out_path))
    return str(out_path)


# ---------------------------------------------------------------------------
# 8D: Whitespace, Blank-Line & Raw Divider Cleanup (DOCX)
# ---------------------------------------------------------------------------

def enhance_whitespace_cleanup(input_path: str = None) -> str:
    if not input_path:
        input_path = pick_file("Select DOCX file for Whitespace & Divider Cleanup", "*.docx|Word Documents")
    if not input_path:
        return ""

    tracker = JobTracker("Option 8D: Whitespace & Divider Cleanup", input_path)
    doc = docx.Document(input_path)

    removed_blanks = 0
    removed_dividers = 0
    prev_was_blank = False

    for para in list(doc.paragraphs):
        txt = (para.text or "").strip()
        has_media = bool(para._p.findall(".//" + qn("w:drawing")) or para._p.findall(".//" + qn("w:br")))

        if not txt and not has_media:
            if prev_was_blank:
                para._element.getparent().remove(para._element)
                removed_blanks += 1
            else:
                prev_was_blank = True
            continue

        if txt and RAW_DIVIDER_RE.match(txt) and not has_media:
            para._element.getparent().remove(para._element)
            removed_dividers += 1
            continue

        prev_was_blank = False

    out_path = get_versioned_output_path(input_path, suffix="cleaned", ext=".docx")
    doc.save(str(out_path))
    tracker.log(f"Removed {removed_blanks} extra blank line(s) and {removed_dividers} raw ASCII divider(s).")
    tracker.finish("SUCCESS", str(out_path))
    return str(out_path)


# ---------------------------------------------------------------------------
# Sub-Menu Dispatcher for Option 8
# ---------------------------------------------------------------------------

def run_doc_enhance_menu() -> None:
    choice = questionary.select(
        "Option 8 — Document Polish & Optional Enhancements:",
        choices=[
            "8A. Heading & Outline Inspector / Repair (Promote visual titles to real Heading 1-3)",
            "8B. Insert Clickable Table of Contents (TOC) at Top of Document",
            "8C. Add Headers, Footers & Page Numbers (Page X of Y)",
            "8D. Whitespace, Extra Blank-Line & Raw Divider Cleanup",
            "<- Back to Main Menu",
        ],
    ).ask()

    if not choice or choice.startswith("<-"):
        return
    if choice.startswith("8A."):
        enhance_headings()
    elif choice.startswith("8B."):
        enhance_insert_toc()
    elif choice.startswith("8C."):
        enhance_headers_footers()
    elif choice.startswith("8D."):
        enhance_whitespace_cleanup()


if __name__ == "__main__":
    run_doc_enhance_menu()
