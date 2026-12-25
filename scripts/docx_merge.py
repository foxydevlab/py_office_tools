#!/usr/bin/env python3
"""
docx_merge.py — Option 4: Structure-Safe DOCX Merger
Module: scripts/docx_merge.py

Features:
  1. Selects multiple .docx files in natural order (part1, part2, ..., part10)
  2. Preserves all existing Heading 1..3 styles and XML outline levels across merged parts
  3. Runs Post-Merge Structure Inspection (inspect_docx) on the combined document:
       - If the merged parts only had visual/semantic headings (no real Heading 1..3 tags),
         offers immediate 1-click promotion to genuine Heading 1..3 tags so downstream
         options (Option 6 PDF bookmarks, Option 8 TOC) work seamlessly in any order!
"""

import sys
from pathlib import Path
from typing import List

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import docx
import questionary
from docxcompose.composer import Composer

from doc_structure import inspect_docx, promote_docx_headings
from utils import (
    JobTracker,
    console,
    get_versioned_output_path,
    pick_multiple_files,
    prompt_structure_action,
    show_inspection_report,
)


def merge_docx_files(file_paths: List[str] = None, add_page_breaks: bool = None) -> str:
    if not file_paths:
        file_paths = pick_multiple_files(
            "Select DOCX files to merge (in order)",
            "*.docx|Word Documents",
        )
    if not file_paths or len(file_paths) < 2:
        console.print("[yellow]Please select at least 2 DOCX files to merge.[/yellow]")
        return ""

    tracker = JobTracker("Option 4: Merge DOCX", f"{len(file_paths)} files")

    console.print("[bold]Merge Order:[/bold]")
    for idx, fp in enumerate(file_paths, start=1):
        console.print(f"  {idx}. {Path(fp).name}")

    if add_page_breaks is None:
        pb_choice = questionary.select(
            "Page break between merged files?",
            choices=[
                "1. Yes — start each merged file on a new page [Recommended]",
                "2. No — append continuously",
            ],
        ).ask()
        if not pb_choice:
            tracker.finish("CANCELLED")
            return ""
        add_page_breaks = pb_choice.startswith("1.")

    # 1. Merge using docxcompose (preserves styles, tables, runs, and XML outline levels)
    master = docx.Document(file_paths[0])
    composer = Composer(master)

    for fp in file_paths[1:]:
        if add_page_breaks:
            master.add_page_break()
        sub_doc = docx.Document(fp)
        composer.append(sub_doc)
        tracker.log(f"Appended: {Path(fp).name}")

    out_path = get_versioned_output_path(file_paths[0], suffix="merged")
    composer.save(str(out_path))

    # 2. Post-Merge Structure Inspection so merged flat parts are never left unindexed
    inspection = inspect_docx(str(out_path))
    show_inspection_report(inspection, show_preview=8)

    if inspection.status in ("VISUAL_HEADINGS_ONLY", "MIXED_STRUCTURE"):
        action = prompt_structure_action(inspection)
        if action == "promote" and inspection.candidates:
            merged_doc = docx.Document(str(out_path))
            promoted = promote_docx_headings(merged_doc, inspection.candidates)
            merged_doc.save(str(out_path))
            tracker.log(f"Promoted {promoted} heading(s) in merged output to genuine Heading 1-3 tags.")

    tracker.finish("SUCCESS", str(out_path))
    return str(out_path)


if __name__ == "__main__":
    args = sys.argv[1:] if len(sys.argv) > 1 else None
    merge_docx_files(args)
