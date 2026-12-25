#!/usr/bin/env python3
"""
menu.py — Main Interactive Console Control Panel for PY_OFFICE_TOOLS (v2.0)
Entry Point: menu.py
"""

import json
import sys
from pathlib import Path

PROJECT_ROOT = Path(__file__).resolve().parent
SCRIPTS_DIR = PROJECT_ROOT / "scripts"
for _p in (str(PROJECT_ROOT), str(SCRIPTS_DIR)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

import questionary
from rich.panel import Panel
from rich.table import Table

from doc_enhance import run_doc_enhance_menu
from docx_bilingual import format_bilingual_docx
from docx_merge import merge_docx_files
from docx_style import style_docx_file
from docx_tables import style_docx_tables
from odt_style import style_odt_file
from pdf_tools import (
    pdf_bookmarks_tool,
    pdf_extract_text,
    pdf_merge,
    pdf_rotate,
    pdf_split,
)
from to_pdf import convert_office_to_pdf
from utils import (
    LOG_DIR,
    console,
    ensure_project_dirs,
    load_template_preset,
)

DEFAULT_PRESET = "standard_a4"


def _render_dashboard(active_preset_name: str) -> None:
    preset = load_template_preset(active_preset_name)
    pname = preset.get("name", active_preset_name)
    l_font = preset.get("latin_font", "Liberation Sans")
    a_font = preset.get("arabic_font", "Noto Naskh Arabic")
    b_pt = preset.get("body_size_pt", 11.0)
    ar_pt = round(float(b_pt) + float(preset.get("arabic_size_boost_pt", 1.5)), 1)
    m_top = preset.get("margin_top_cm", 2.0)
    m_bot = preset.get("margin_bottom_cm", 2.0)
    m_left = preset.get("margin_left_cm", 2.0)
    m_right = preset.get("margin_right_cm", 2.0)

    header_text = (
        f"[bold cyan]PY_OFFICE_TOOLS v2.0[/bold cyan]  |  "
        f"Active Preset: [bold green]{active_preset_name}.json[/bold green] ({pname})\n"
        f"Fonts: [white]{l_font} ({b_pt}pt) + {a_font} ({ar_pt}pt)[/white]  |  "
        f"Margins: [white]{m_top}cm / {m_bot}cm / {m_left}cm / {m_right}cm[/white]"
    )
    console.print(Panel(header_text, border_style="cyan"))

    tbl = Table(show_header=True, header_style="bold magenta", border_style="bright_black", expand=True)
    tbl.add_column("Option", justify="center", style="bold yellow", width=8)
    tbl.add_column("Task / Job", style="bold white", width=34)
    tbl.add_column("Format & Action", style="cyan")

    rows = [
        ("1", "Style & Typography Cleanup", ".docx -> Inspect headings, promote H1-H3, apply fonts, spacing & margins"),
        ("2", "Bilingual Direction Fix", ".docx -> Smart RTL/LTR dominant-script or uniform translation alignment"),
        ("3", "Bulk Table Formatting", ".docx -> Crisp borders, repeating headers, row protection & RTL tables"),
        ("4", "Merge Multiple Documents", ".docx -> Natural-order merge with page breaks & post-merge structure check"),
        ("5", "Native OpenDocument Styling", ".odt  -> Promote visual headings to text:h, CTL fonts & RTL/LTR styling"),
        ("6", "Convert to PDF", ".docx / .odt -> Structure-verified headless LibreOffice PDF export"),
        ("7", "PDF Tools (7A - 7E)", ".pdf  -> 7A Merge | 7B Split | 7C Rotate | 7D Text | 7E Bookmarks (Type 1/2)"),
        ("8", "Document Polish & Enhancements", ".docx / .odt -> 8A Headings | 8B TOC | 8C Headers/Numbers | 8D Cleanup"),
        ("9", "Switch / Inspect Style Preset", "Choose standard_a4 / compact_reference / screen_large"),
        ("10", "View Recent Job Logs", "Inspect latest execution history & outputs from logs/history.jsonl"),
        ("0", "Exit", "Close PY_OFFICE_TOOLS"),
    ]
    for opt, task, desc in rows:
        tbl.add_row(opt, task, desc)

    console.print(tbl)


def _select_preset(current_preset: str) -> str:
    choice = questionary.select(
        "Select active style preset:",
        choices=[
            "standard_a4 — Standard A4 (Balanced Print & Screen: 11pt EN / 12.5pt AR)",
            "compact_reference — Compact Reference (High Density: 10pt EN / 11pt AR)",
            "screen_large — Screen & Tablet Large (High Comfort: 12pt EN / 14pt AR)",
            "<- Keep current preset",
        ],
    ).ask()
    if not choice or choice.startswith("<-"):
        return current_preset
    selected = choice.split(" — ")[0].strip()
    console.print(f"[green]Active preset switched to:[/green] {selected}.json")
    return selected


def _show_recent_logs(limit: int = 8) -> None:
    log_path = LOG_DIR / "history.jsonl"
    if not log_path.exists():
        console.print("[yellow]No job logs recorded yet.[/yellow]")
        return

    lines = [ln for ln in log_path.read_text(encoding="utf-8").splitlines() if ln.strip()]
    recent = lines[-limit:]
    tbl = Table(title=f"Recent Job History (Last {len(recent)})", border_style="bright_black")
    tbl.add_column("Time", style="dim", width=19)
    tbl.add_column("Job", style="cyan")
    tbl.add_column("Status", style="green", width=10)
    tbl.add_column("Output", style="white")

    for raw in recent:
        try:
            rec = json.loads(raw)
            tbl.add_row(
                rec.get("timestamp", ""),
                rec.get("job", ""),
                rec.get("status", ""),
                Path(rec.get("output", "")).name if rec.get("output") else "-",
            )
        except json.JSONDecodeError:
            continue
    console.print(tbl)


def _run_pdf_submenu() -> None:
    choice = questionary.select(
        "Option 7 — PDF Tools:",
        choices=[
            "7A - Merge Multiple PDFs (preserves bookmarks)",
            "7B - Split / Extract PDF Page Range",
            "7C - Rotate PDF Pages",
            "7D - Extract Clean UTF-8 Text (logical Unicode order)",
            "7E - Inspect & Build PDF Bookmarks (Type 1 & Type 2 PDFs)",
            "<- Back to Main Menu",
        ],
    ).ask()

    if not choice or choice.startswith("<-"):
        return
    if choice.startswith("7A"):
        pdf_merge()
    elif choice.startswith("7B"):
        pdf_split()
    elif choice.startswith("7C"):
        pdf_rotate()
    elif choice.startswith("7D"):
        pdf_extract_text()
    elif choice.startswith("7E"):
        pdf_bookmarks_tool()


def main() -> None:
    ensure_project_dirs()
    active_preset = DEFAULT_PRESET

    while True:
        _render_dashboard(active_preset)
        choice = questionary.select(
            "Choose an action:",
            choices=[
                "1  - Style & Typography Cleanup (.docx)",
                "2  - Bilingual Direction Fix (.docx)",
                "3  - Bulk Table Formatting (.docx)",
                "4  - Merge Multiple Documents (.docx)",
                "5  - Native OpenDocument Styling (.odt)",
                "6  - Convert to PDF (.docx/.odt -> .pdf)",
                "7  - PDF Tools (7A Merge | 7B Split | 7C Rotate | 7D Text | 7E Bookmarks)",
                "8  - Document Polish & Enhancements (8A Headings | 8B TOC | 8C Numbers | 8D Cleanup)",
                "9  - Switch / Inspect Style Preset",
                "10 - View Recent Job Logs",
                "0  - Exit",
            ],
        ).ask()

        if not choice or choice.startswith("0 "):
            console.print("[cyan]Exiting PY_OFFICE_TOOLS. Goodbye![/cyan]")
            break

        try:
            if choice.startswith("1 "):
                style_docx_file(preset_name=active_preset)
            elif choice.startswith("2 "):
                format_bilingual_docx()
            elif choice.startswith("3 "):
                style_docx_tables()
            elif choice.startswith("4 "):
                merge_docx_files()
            elif choice.startswith("5 "):
                style_odt_file(preset_name=active_preset)
            elif choice.startswith("6 "):
                convert_office_to_pdf()
            elif choice.startswith("7 "):
                _run_pdf_submenu()
            elif choice.startswith("8 "):
                run_doc_enhance_menu()
            elif choice.startswith("9 "):
                active_preset = _select_preset(active_preset)
            elif choice.startswith("10"):
                _show_recent_logs()
        except KeyboardInterrupt:
            console.print("\n[yellow]Operation interrupted by user.[/yellow]")
        except Exception as exc:
            console.print(f"[red]Unexpected error:[/red] {exc}")


if __name__ == "__main__":
    main()
