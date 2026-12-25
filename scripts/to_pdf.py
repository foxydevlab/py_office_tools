#!/usr/bin/env python3
"""
to_pdf.py — Option 6: Structure-Verified Office-to-PDF Exporter
Module: scripts/to_pdf.py

Workflow:
  1. Runs Pre-Flight Inspection (inspect_document) on the .docx or .odt input
  2. Warns clearly if real Heading 1..3 / text:h tags are missing (which would cause
     LibreOffice PDF bookmarks to be incomplete or missing), offering 1-click auto-promotion
     on a temporary copy before exporting so your original file stays untouched
  3. Converts via headless LibreOffice with explicit PDF bookmark/outline export enabled
  4. Verifies the resulting PDF's bookmark count and classifies it cleanly as a Type 1 PDF
"""

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

import docx
import questionary
from odf.opendocument import load as odf_load

from doc_structure import (
    inspect_document,
    inspect_pdf,
    promote_docx_headings,
    promote_odt_headings,
)
from utils import (
    JobTracker,
    OUTPUT_DIR,
    console,
    ensure_project_dirs,
    get_versioned_output_path,
    pick_file,
    show_inspection_report,
)


def _find_libreoffice() -> str:
    for candidate in ("/usr/bin/libreoffice", "libreoffice", "soffice"):
        found = shutil.which(candidate)
        if found:
            return found
    return ""


def convert_office_to_pdf(input_path: str = None, auto_promote_temp: bool = False) -> str:
    if not input_path:
        input_path = pick_file(
            "Select DOCX or ODT file to convert to PDF",
            "*.docx *.odt|Office Documents (*.docx, *.odt)",
        )
    if not input_path:
        console.print("[yellow]No file selected.[/yellow]")
        return ""

    lo_bin = _find_libreoffice()
    if not lo_bin:
        console.print("[red]LibreOffice binary not found. Please install libreoffice.[/red]")
        return ""

    tracker = JobTracker("Option 6: Office to PDF", input_path)
    src = Path(input_path).resolve()
    ext = src.suffix.lower()

    # 1. Pre-Flight Structure Check
    inspection = inspect_document(str(src))
    show_inspection_report(inspection, show_preview=8)

    promote_for_export = False
    if inspection.status in ("VISUAL_HEADINGS_ONLY", "MIXED_STRUCTURE"):
        if auto_promote_temp:
            promote_for_export = True
        else:
            choice = questionary.select(
                "This file lacks real Heading outline tags, so PDF bookmarks will be cut off unless promoted. How should we export?",
                choices=[
                    "1. Auto-promote detected headings for PDF export (builds full PDF bookmarks without altering original) [Recommended]",
                    "2. Export as-is without promoting headings",
                    "3. Cancel export",
                ],
            ).ask()
            if not choice or choice.startswith("3."):
                tracker.finish("CANCELLED")
                return ""
            promote_for_export = choice.startswith("1.")
    elif inspection.status == "NO_STRUCTURE_FOUND":
        cont = questionary.confirm(
            "No headings detected in this document—the exported PDF will have 0 bookmarks. Continue anyway?",
            default=True,
        ).ask()
        if not cont:
            tracker.finish("CANCELLED")
            return ""

    ensure_project_dirs()
    out_pdf = get_versioned_output_path(str(src), suffix="", ext=".pdf")

    # 2. Prepare conversion source (using temp copy if promoting headings on the fly)
    with tempfile.TemporaryDirectory(prefix="py_office_pdf_") as tmp_dir:
        tmp_dir_path = Path(tmp_dir)
        convert_src = tmp_dir_path / src.name
        shutil.copy2(src, convert_src)

        if promote_for_export and inspection.candidates:
            if ext == ".docx":
                d = docx.Document(str(convert_src))
                cnt = promote_docx_headings(d, inspection.candidates)
                d.save(str(convert_src))
                tracker.log(f"Auto-promoted {cnt} DOCX heading(s) in temp export copy for complete PDF bookmarks.")
            elif ext == ".odt":
                d = odf_load(str(convert_src))
                cnt = promote_odt_headings(d, inspection.candidates)
                d.save(str(convert_src))
                tracker.log(f"Auto-promoted {cnt} ODT heading(s) in temp export copy for complete PDF bookmarks.")

        # Isolated LibreOffice user profile avoids lock collisions if LibreOffice GUI is open
        lo_profile_uri = (tmp_dir_path / "lo_profile").as_uri()
        cmd = [
            lo_bin,
            f"-env:UserInstallation={lo_profile_uri}",
            "--headless",
            "--convert-to",
            "pdf:writer_pdf_Export",
            "--outdir",
            str(tmp_dir_path),
            str(convert_src),
        ]

        tracker.log("Running headless LibreOffice PDF export...")
        res = subprocess.run(cmd, capture_output=True, text=True, check=False)
        generated_pdf = tmp_dir_path / f"{convert_src.stem}.pdf"

        if res.returncode != 0 or not generated_pdf.exists():
            console.print(f"[red]LibreOffice conversion failed:[/red] {res.stderr.strip() or res.stdout.strip()}")
            tracker.finish("FAILED")
            return ""

        shutil.move(str(generated_pdf), str(out_pdf))

    # 3. Post-Export PDF Verification
    pdf_check = inspect_pdf(str(out_pdf))
    tracker.log(
        f"Export verified: {pdf_check.file_type} | {pdf_check.total_blocks} page(s) | "
        f"{len(pdf_check.existing_headings)} clickable PDF bookmark(s)."
    )
    console.print(
        f"[green]PDF Bookmarks Verified:[/green] {len(pdf_check.existing_headings)} bookmark(s) embedded in {out_pdf.name}"
    )

    tracker.finish("SUCCESS", str(out_pdf))
    return str(out_pdf)


if __name__ == "__main__":
    arg_file = sys.argv[1] if len(sys.argv) > 1 else None
    convert_office_to_pdf(arg_file)
