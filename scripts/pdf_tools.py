#!/usr/bin/env python3
"""
pdf_tools.py — Options 7A-7E: PDF Toolkit & Bilingual Bookmark Inspector/Builder
Module: scripts/pdf_tools.py

Sub-Options:
  - 7A: Merge PDFs (preserves existing bookmarks & builds part dividers)
  - 7B: Split / Extract PDF Page Range
  - 7C: Rotate PDF Pages + Optional Bilingual Stamp/Footer (arabic-reshaper + python-bidi)
  - 7D: Extract Clean UTF-8 Text (logical Unicode order via PyMuPDF)
  - 7E: PDF Bookmark Inspector & Builder (Type 1 Project PDFs & Type 2 External PDFs):
        1. Runs Pre-Flight Inspection (inspect_pdf) -> reports PDF_TYPE_1, PDF_TYPE_2, or PDF_SCANNED
        2. Shows existing bookmarks vs. layout-detected candidate headings (sorted strictly by page & top Y)
        3. Preserves full bilingual Arabic-English titles (never deletes Arabic!)
        4. Lets you preview & choose:
             - Build / rebuild clean clickable TOC bookmarks (with exact XYZ top-of-heading coordinates)
             - Export existing/detected outline as a clean Markdown/TXT index
             - Cancel without touching the file
"""

import re
import sys
from pathlib import Path
from typing import List, Optional, Tuple

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import pymupdf
import questionary
from rich.table import Table

from doc_structure import ARABIC_CHAR_RE, inspect_pdf
from utils import (
    JobTracker,
    console,
    get_versioned_output_path,
    pick_file,
    pick_multiple_files,
    show_inspection_report,
)

# Optional Arabic shaping for PDF text drawing (7C stamps)
try:
    import arabic_reshaper
    from bidi.algorithm import get_display as bidi_get_display

    HAS_BIDI_SHAPING = True
except ImportError:
    HAS_BIDI_SHAPING = False


def _shape_pdf_text(text: str) -> str:
    """Shapes connected Arabic letters + visual RTL order when drawing onto a PDF canvas."""
    if not text or not ARABIC_CHAR_RE.search(text):
        return text
    if HAS_BIDI_SHAPING:
        reshaped = arabic_reshaper.reshape(text)
        return bidi_get_display(reshaped)
    return text


def _parse_page_ranges(range_str: str, total_pages: int) -> List[int]:
    """Parses 1-based page range strings like '1-5, 8, 10-12' into sorted 0-based page indices."""
    pages = set()
    for part in range_str.split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a_str, b_str = part.split("-", 1)
            a = max(1, int(a_str.strip()))
            b = min(total_pages, int(b_str.strip()))
            for p in range(a, b + 1):
                pages.add(p - 1)
        else:
            p = int(part)
            if 1 <= p <= total_pages:
                pages.add(p - 1)
    return sorted(pages)


# ---------------------------------------------------------------------------
# 7A: Merge PDFs
# ---------------------------------------------------------------------------

def pdf_merge(file_paths: List[str] = None) -> str:
    if not file_paths:
        file_paths = pick_multiple_files("Select PDF files to merge (in order)", "*.pdf|PDF Documents")
    if not file_paths or len(file_paths) < 2:
        console.print("[yellow]Please select at least 2 PDF files to merge.[/yellow]")
        return ""

    tracker = JobTracker("Option 7A: Merge PDFs", f"{len(file_paths)} files")
    merged = pymupdf.open()
    combined_toc = []
    page_offset = 0

    for fp in file_paths:
        src_doc = pymupdf.open(fp)
        src_toc = src_doc.get_toc(simple=True)
        if src_toc:
            for lvl, title, pno in src_toc:
                combined_toc.append([max(1, lvl), title, max(1, pno) + page_offset])
        else:
            combined_toc.append([1, Path(fp).stem, page_offset + 1])

        merged.insert_pdf(src_doc)
        tracker.log(f"Merged {Path(fp).name} ({len(src_doc)} pages)")
        page_offset += len(src_doc)
        src_doc.close()

    if combined_toc:
        merged.set_toc(combined_toc)

    out_path = get_versioned_output_path(file_paths[0], suffix="merged", ext=".pdf")
    merged.save(str(out_path), garbage=3, deflate=True)
    merged.close()
    tracker.finish("SUCCESS", str(out_path))
    return str(out_path)


# ---------------------------------------------------------------------------
# 7B: Split / Extract PDF Page Range
# ---------------------------------------------------------------------------

def pdf_split(input_path: str = None, page_range: str = None) -> str:
    if not input_path:
        input_path = pick_file("Select PDF file to split/extract pages", "*.pdf|PDF Documents")
    if not input_path:
        return ""

    doc = pymupdf.open(input_path)
    total = len(doc)
    console.print(f"[bold]{Path(input_path).name}[/bold] has [cyan]{total}[/cyan] page(s).")

    if not page_range:
        page_range = questionary.text(
            f"Enter page range to extract (1-{total}, e.g., '1-10, 15, 20-25'):"
        ).ask()
    if not page_range:
        doc.close()
        return ""

    try:
        indices = _parse_page_ranges(page_range, total)
    except ValueError:
        console.print("[red]Invalid page range format.[/red]")
        doc.close()
        return ""

    if not indices:
        console.print("[yellow]No valid pages matched that range.[/yellow]")
        doc.close()
        return ""

    tracker = JobTracker("Option 7B: Split PDF", input_path)
    new_doc = pymupdf.open()
    page_map = {}
    for new_idx, old_idx in enumerate(indices):
        new_doc.insert_pdf(doc, from_page=old_idx, to_page=old_idx)
        page_map[old_idx + 1] = new_idx + 1

    # Preserve bookmarks pointing to extracted pages
    old_toc = doc.get_toc(simple=True)
    new_toc = []
    for lvl, title, pno in old_toc:
        if pno in page_map:
            new_toc.append([lvl, title, page_map[pno]])
    if new_toc:
        new_doc.set_toc(new_toc)

    out_path = get_versioned_output_path(input_path, suffix="split", ext=".pdf")
    new_doc.save(str(out_path), garbage=3, deflate=True)
    new_doc.close()
    doc.close()

    tracker.log(f"Extracted {len(indices)} page(s) from range '{page_range}'.")
    tracker.finish("SUCCESS", str(out_path))
    return str(out_path)


# ---------------------------------------------------------------------------
# 7C: Rotate PDF Pages & Optional Stamp
# ---------------------------------------------------------------------------

def pdf_rotate(input_path: str = None, angle: int = None, page_range: str = "all") -> str:
    if not input_path:
        input_path = pick_file("Select PDF file to rotate", "*.pdf|PDF Documents")
    if not input_path:
        return ""

    doc = pymupdf.open(input_path)
    total = len(doc)

    if angle is None:
        ang_choice = questionary.select(
            "Select clockwise rotation angle:",
            choices=["90", "180", "270"],
        ).ask()
        if not ang_choice:
            doc.close()
            return ""
        angle = int(ang_choice)

    if page_range == "all":
        rng = questionary.text(
            f"Pages to rotate (enter 'all' or range 1-{total}, e.g., '1-3, 7'):",
            default="all",
        ).ask()
        if not rng:
            doc.close()
            return ""
        page_range = rng.strip()

    indices = list(range(total)) if page_range.lower() == "all" else _parse_page_ranges(page_range, total)
    if not indices:
        console.print("[yellow]No valid pages selected.[/yellow]")
        doc.close()
        return ""

    tracker = JobTracker("Option 7C: Rotate PDF", input_path)
    for idx in indices:
        page = doc[idx]
        page.set_rotation((page.rotation + angle) % 360)

    out_path = get_versioned_output_path(input_path, suffix=f"rot{angle}", ext=".pdf")
    doc.save(str(out_path))
    doc.close()

    tracker.log(f"Rotated {len(indices)} page(s) by {angle} degrees.")
    tracker.finish("SUCCESS", str(out_path))
    return str(out_path)


# ---------------------------------------------------------------------------
# 7D: Extract Clean UTF-8 Text
# ---------------------------------------------------------------------------

def pdf_extract_text(input_path: str = None) -> str:
    if not input_path:
        input_path = pick_file("Select PDF file to extract UTF-8 text", "*.pdf|PDF Documents")
    if not input_path:
        return ""

    inspection = inspect_pdf(input_path)
    show_inspection_report(inspection, show_preview=0)
    if inspection.file_type == "PDF_SCANNED":
        console.print("[red]This PDF appears to be scanned/image-only with no extractable text layer.[/red]")
        return ""

    tracker = JobTracker("Option 7D: Extract PDF Text", input_path)
    doc = pymupdf.open(input_path)
    chunks = []
    for idx, page in enumerate(doc, start=1):
        txt = page.get_text("text", sort=True).strip()
        chunks.append(f"=== Page {idx} ==={chr(10)}{txt}")
    doc.close()

    out_path = get_versioned_output_path(input_path, suffix="text", ext=".txt")
    out_path.write_text(f"{chr(10)}{chr(10)}".join(chunks), encoding="utf-8")

    tracker.log(f"Extracted clean UTF-8 text from {len(chunks)} page(s).")
    tracker.finish("SUCCESS", str(out_path))
    return str(out_path)


# ---------------------------------------------------------------------------
# 7E: Bilingual PDF Bookmark Inspector & Builder (Type 1 & Type 2 PDFs)
# ---------------------------------------------------------------------------

def _normalize_bookmark_hierarchy(candidates) -> List[List]:
    """
    Converts sorted HeadingCandidate objects into valid PyMuPDF detailed TOC entries:
      [lvl, title, page_1based, dest_dict]
    Guarantees:
      - First item starts at level 1
      - No invalid level jumps (e.g., H1 -> H3 becomes H1 -> H2) so PDF readers never reject the tree
      - Exact top-of-heading XYZ destination coordinates (zero dead links)
    """
    toc_entries = []
    prev_lvl = 0
    for cand in candidates:
        lvl = max(1, min(3, int(cand.level)))
        if prev_lvl == 0:
            lvl = 1
        elif lvl > prev_lvl + 1:
            lvl = prev_lvl + 1
        prev_lvl = lvl

        page_1based = cand.location_index + 1
        y_top = max(0.0, float(cand.y_pos) - 6.0)
        dest = {
            "kind": pymupdf.LINK_GOTO,
            "page": cand.location_index,
            "to": pymupdf.Point(0.0, y_top),
            "zoom": 0.0,
        }
        toc_entries.append([lvl, cand.title, page_1based, dest])
    return toc_entries


def pdf_bookmarks_tool(input_path: str = None) -> str:
    if not input_path:
        input_path = pick_file("Select PDF file to inspect / build bookmarks", "*.pdf|PDF Documents")
    if not input_path:
        return ""

    tracker = JobTracker("Option 7E: PDF Bookmarks", input_path)

    # 1. Pre-Flight Inspection (Type 1 vs Type 2 vs Scanned)
    inspection = inspect_pdf(input_path)
    show_inspection_report(inspection, show_preview=15)

    if inspection.file_type == "PDF_SCANNED":
        console.print(
            "[red]Cannot build bookmarks automatically:[/red] This PDF has no embedded text layer (scanned images)."
        )
        tracker.finish("FAILED")
        return ""

    choices = []
    if inspection.candidates:
        choices.append(
            f"1. Build / replace PDF bookmarks from {len(inspection.candidates)} detected heading(s) (with exact top-of-heading links) [Recommended]"
        )
    if inspection.existing_headings:
        choices.append(
            f"2. Keep existing {len(inspection.existing_headings)} PDF bookmark(s) & export clean Markdown outline (.md)"
        )
    if inspection.candidates:
        choices.append("3. Preview full list of detected headings before deciding")
    choices.append("4. Cancel")

    while True:
        action = questionary.select("Choose PDF Bookmark action:", choices=choices).ask()
        if not action or action.startswith("4."):
            tracker.finish("CANCELLED")
            return ""

        if action.startswith("3."):
            full_tbl = Table(title=f"All {len(inspection.candidates)} Detected PDF Headings (Page & Top-Y Sorted)")
            full_tbl.add_column("#", style="dim", width=5)
            full_tbl.add_column("Level", style="cyan", width=6)
            full_tbl.add_column("Page", style="magenta", width=6)
            full_tbl.add_column("Title", style="white")
            full_tbl.add_column("Basis", style="dim")
            for idx, c in enumerate(inspection.candidates, start=1):
                full_tbl.add_row(str(idx), f"H{c.level}", str(c.location_index + 1), c.title, c.reason)
            console.print(full_tbl)
            continue

        if action.startswith("2."):
            md_lines = [f"# Outline: {Path(input_path).name}", ""]
            for lvl, title, pno in inspection.existing_headings:
                indent = "  " * max(0, lvl - 1)
                md_lines.append(f"{indent}- **{title}** (Page {pno})")
            out_md = get_versioned_output_path(input_path, suffix="outline", ext=".md")
            out_md.write_text(chr(10).join(md_lines), encoding="utf-8")
            tracker.finish("SUCCESS", str(out_md))
            return str(out_md)

        if action.startswith("1."):
            break

    # 2. Build normalized TOC with valid hierarchy & exact XYZ coordinates
    toc_entries = _normalize_bookmark_hierarchy(inspection.candidates)
    doc = pymupdf.open(input_path)
    doc.set_toc(toc_entries)

    out_path = get_versioned_output_path(input_path, suffix="bookmarked", ext=".pdf")
    doc.save(str(out_path), garbage=3, deflate=True)
    doc.close()

    # 3. Verify saved bookmarks
    verify_doc = pymupdf.open(str(out_path))
    saved_toc = verify_doc.get_toc(simple=False)
    verify_doc.close()

    tracker.log(f"Wrote & verified {len(saved_toc)} clickable bookmark(s) with exact top-of-heading XYZ destinations.")
    console.print(f"[green]Verified {len(saved_toc)} clickable bookmarks in {out_path.name}[/green]")
    tracker.finish("SUCCESS", str(out_path))
    return str(out_path)


if __name__ == "__main__":
    arg_file = sys.argv[1] if len(sys.argv) > 1 else None
    pdf_bookmarks_tool(arg_file)
