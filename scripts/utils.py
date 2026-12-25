#!/usr/bin/env python3
"""
utils.py — Shared Helpers, Paths, Telemetry & Interactive Pre-Flight UI
Module: scripts/utils.py

Provides:
  - Consistent import path resolution whether launched from menu.py or standalone
  - Optional config.json user overrides (output_dir, logs_dir, default_browse_dir, default_template)
  - KDE kdialog / CLI file & folder selection + non-destructive _v2 output naming
  - JSON template loader & JobTracker execution telemetry
  - Standardized Pre-Flight Inspection display & interactive choice helper
"""

import json
import os
import re
import shutil
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import List, Optional

import questionary
from rich.console import Console
from rich.panel import Panel
from rich.table import Table

# Ensure scripts/ and project root are always importable regardless of launch CWD
SCRIPTS_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = SCRIPTS_DIR.parent
for _p in (str(SCRIPTS_DIR), str(PROJECT_ROOT)):
    if _p not in sys.path:
        sys.path.insert(0, _p)

CONFIG_PATH = PROJECT_ROOT / "config.json"


def load_user_config() -> dict:
    """Loads optional user overrides from config.json if present (falls back to defaults)."""
    if CONFIG_PATH.is_file():
        try:
            data = json.loads(CONFIG_PATH.read_text(encoding="utf-8"))
            if isinstance(data, dict):
                return data
        except (OSError, json.JSONDecodeError):
            pass
    return {}


_USER_CFG = load_user_config()


def _resolve_cfg_dir(key: str, default_name: str) -> Path:
    raw = str(_USER_CFG.get(key, "")).strip()
    if not raw:
        return PROJECT_ROOT / default_name
    p = Path(raw).expanduser()
    return p if p.is_absolute() else (PROJECT_ROOT / p)


TEMPLATES_DIR = PROJECT_ROOT / "templates"
OUTPUT_DIR = _resolve_cfg_dir("output_dir", "output")
LOG_DIR = _resolve_cfg_dir("logs_dir", "logs")
DEFAULT_BROWSE_DIR = str(_USER_CFG.get("default_browse_dir", "")).strip() or None
DEFAULT_TEMPLATE = str(_USER_CFG.get("default_template", "")).strip() or None

console = Console()


# ---------------------------------------------------------------------------
# Directory & File Path Helpers
# ---------------------------------------------------------------------------

def ensure_project_dirs() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    LOG_DIR.mkdir(parents=True, exist_ok=True)
    TEMPLATES_DIR.mkdir(parents=True, exist_ok=True)


def natural_sort_key(text: str):
    """Sorts filenames naturally (part1, part2, ..., part10)."""
    return [int(tok) if tok.isdigit() else tok.lower() for tok in re.split(r"(\d+)", str(text))]


def get_versioned_output_path(
    input_path: str,
    suffix: str = "",
    ext: Optional[str] = None,
    output_dir: Optional[Path] = None,
) -> Path:
    """
    Produces a non-destructive output path inside output/ (or specified folder).
    Example: report.docx -> output/report_v2.docx (or report_styled_v2.docx).
    """
    ensure_project_dirs()
    src = Path(input_path)
    target_dir = Path(output_dir) if output_dir else OUTPUT_DIR
    target_dir.mkdir(parents=True, exist_ok=True)

    target_ext = ext if ext else src.suffix
    if target_ext and not target_ext.startswith("."):
        target_ext = f".{target_ext}"

    stem = src.stem
    tag = f"_{suffix.strip('_')}" if suffix else ""
    candidate = target_dir / f"{stem}{tag}_v2{target_ext}"
    counter = 3
    while candidate.exists():
        candidate = target_dir / f"{stem}{tag}_v{counter}{target_ext}"
        counter += 1
    return candidate


def pick_file(
    title: str = "Select File",
    file_filter: str = "*|All Files",
    start_dir: Optional[str] = None,
) -> Optional[str]:
    """Opens KDE kdialog file picker when available, falling back to CLI prompt."""
    init_dir = start_dir or DEFAULT_BROWSE_DIR or str(Path.home())
    if shutil.which("kdialog") and os.environ.get("DISPLAY"):
        try:
            res = subprocess.run(
                ["kdialog", "--getopenfilename", init_dir, file_filter, "--title", title],
                capture_output=True,
                text=True,
                check=False,
            )
            chosen = res.stdout.strip()
            if res.returncode == 0 and chosen:
                return chosen
            return None
        except Exception:
            pass

    entered = questionary.text(f"{title} (enter full path, or blank to cancel):").ask()
    if not entered:
        return None
    p = Path(entered.strip().strip('"').strip("'")).expanduser()
    if not p.exists():
        console.print(f"[red]File not found:[/red] {p}")
        return None
    return str(p.resolve())


def pick_multiple_files(
    title: str = "Select Files",
    file_filter: str = "*.docx|Word Documents",
    start_dir: Optional[str] = None,
) -> List[str]:
    """Selects multiple files via kdialog --multiple or comma-separated CLI paths."""
    init_dir = start_dir or DEFAULT_BROWSE_DIR or str(Path.home())
    if shutil.which("kdialog") and os.environ.get("DISPLAY"):
        try:
            res = subprocess.run(
                [
                    "kdialog",
                    "--getopenfilename",
                    init_dir,
                    file_filter,
                    "--multiple",
                    "--separate-output",
                    "--title",
                    title,
                ],
                capture_output=True,
                text=True,
                check=False,
            )
            if res.returncode == 0 and res.stdout.strip():
                files = [line.strip() for line in res.stdout.splitlines() if line.strip()]
                return sorted(files, key=natural_sort_key)
            return []
        except Exception:
            pass

    entered = questionary.text(f"{title} (comma-separated paths, or blank to cancel):").ask()
    if not entered:
        return []
    paths = []
    for raw in entered.split(","):
        p = Path(raw.strip().strip('"').strip("'")).expanduser()
        if p.exists():
            paths.append(str(p.resolve()))
        else:
            console.print(f"[yellow]Skipping missing path:[/yellow] {p}")
    return sorted(paths, key=natural_sort_key)


# ---------------------------------------------------------------------------
# JSON Preset Loader
# ---------------------------------------------------------------------------

def load_template_preset(preset_name: Optional[str] = None) -> dict:
    """Loads a JSON preset from templates/ or prompts the user interactively."""
    ensure_project_dirs()
    presets = sorted(TEMPLATES_DIR.glob("*.json"))
    if not presets:
        return {
            "name": "Default Fallback",
            "latin_font": "Liberation Sans",
            "arabic_font": "Noto Naskh Arabic",
            "body_size_pt": 11.0,
            "arabic_size_boost_pt": 1.5,
            "line_spacing": 1.15,
            "space_after_pt": 6.0,
            "h1_size_pt": 18.0,
            "h2_size_pt": 15.0,
            "h3_size_pt": 13.0,
            "margin_top_cm": 2.0,
            "margin_bottom_cm": 2.0,
            "margin_left_cm": 2.0,
            "margin_right_cm": 2.0,
        }

    if preset_name:
        for p in presets:
            if p.stem == preset_name or p.name == preset_name:
                return json.loads(p.read_text(encoding="utf-8"))

    choices = []
    preset_map = {}
    default_choice = None
    for p in presets:
        data = json.loads(p.read_text(encoding="utf-8"))
        label = f"{data.get('name', p.stem)} ({p.name})"
        choices.append(label)
        preset_map[label] = data
        if DEFAULT_TEMPLATE and (p.stem == DEFAULT_TEMPLATE or p.name == DEFAULT_TEMPLATE):
            default_choice = label

    selected = questionary.select(
        "Choose formatting template preset:",
        choices=choices,
        default=default_choice,
    ).ask()
    if not selected:
        return preset_map[choices[0]]
    return preset_map[selected]


# ---------------------------------------------------------------------------
# Pre-Flight Inspection Display & Interactive Decision Prompt
# ---------------------------------------------------------------------------

def show_inspection_report(inspection, show_preview: int = 8) -> None:
    """Renders a clean Rich summary panel + optional heading preview table."""
    status_color = {
        "VALID_OUTLINE": "green",
        "VISUAL_HEADINGS_ONLY": "yellow",
        "MIXED_STRUCTURE": "yellow",
        "NO_STRUCTURE_FOUND": "red",
        "SCANNED_NO_TEXT": "red",
    }.get(inspection.status, "cyan")

    body_lines = [
        f"[bold]File:[/bold] {Path(inspection.file_path).name}",
        f"[bold]Category:[/bold] {inspection.file_type}",
        f"[bold]Structure Status:[/bold] [{status_color}]{inspection.status}[/{status_color}]",
        f"[bold]Explicit Outline Tags:[/bold] {len(inspection.existing_headings)}",
        f"[bold]Detected Headings Total:[/bold] {len(inspection.candidates)}",
    ]
    if inspection.candidates:
        h1 = sum(1 for c in inspection.candidates if c.level == 1)
        h2 = sum(1 for c in inspection.candidates if c.level == 2)
        h3 = sum(1 for c in inspection.candidates if c.level == 3)
        body_lines.append(f"[bold]Detected Hierarchy:[/bold] H1={h1} | H2={h2} | H3={h3}")

    for w in inspection.warnings:
        body_lines.append(f"[yellow]Note:[/yellow] {w}")

    panel_text = chr(10).join(body_lines)
    console.print(Panel(panel_text, title="Pre-Flight Document Inspection", border_style=status_color))

    if show_preview > 0 and inspection.candidates:
        tbl = Table(title=f"Detected Headings Preview (First {min(show_preview, len(inspection.candidates))} of {len(inspection.candidates)})")
        tbl.add_column("Level", style="cyan", width=7)
        tbl.add_column("Location", style="magenta", width=12)
        tbl.add_column("Title", style="white")
        tbl.add_column("Detection Basis", style="dim")

        is_pdf = inspection.file_type.startswith("PDF")
        for cand in inspection.candidates[:show_preview]:
            loc = f"Page {cand.location_index + 1}" if is_pdf else f"Para {cand.location_index + 1}"
            tbl.add_row(f"H{cand.level}", loc, cand.title, cand.reason)
        console.print(tbl)


def prompt_structure_action(inspection) -> str:
    """
    Implements the Inspect -> Report -> Choose contract:
      - Returns 'promote' (promote visual headings to real Heading 1..3 + proceed)
      - Returns 'keep_as_is' (proceed without modifying heading tags)
      - Returns 'cancel' (abort operation)
    """
    if inspection.status == "VALID_OUTLINE":
        console.print("[green]Document structure is valid (real Heading tags verified). Proceeding...[/green]")
        return "keep_as_is"

    if inspection.status in ("VISUAL_HEADINGS_ONLY", "MIXED_STRUCTURE"):
        choice = questionary.select(
            "How would you like to handle the detected headings?",
            choices=[
                "1. Promote detected headings to real Heading 1-3 tags & proceed [Recommended]",
                "2. Keep current paragraph styles as-is (visual styling only)",
                "3. Cancel operation",
            ],
        ).ask()
        if not choice or choice.startswith("3."):
            return "cancel"
        if choice.startswith("1."):
            return "promote"
        return "keep_as_is"

    # NO_STRUCTURE_FOUND
    choice = questionary.select(
        "No clear headings were detected in this document. How would you like to proceed?",
        choices=[
            "1. Proceed with formatting anyway (treat as flat body document)",
            "2. Cancel operation",
        ],
    ).ask()
    if not choice or choice.startswith("2."):
        return "cancel"
    return "keep_as_is"


# ---------------------------------------------------------------------------
# Job Telemetry Tracker
# ---------------------------------------------------------------------------

class JobTracker:
    """Records job execution status, timings, and notes to logs/history.jsonl."""

    def __init__(self, job_name: str, input_file: str = ""):
        ensure_project_dirs()
        self.job_name = job_name
        self.input_file = str(input_file)
        self.start_time = time.time()
        self.status = "RUNNING"
        self.output_file = ""
        self.notes: List[str] = []

    def log(self, message: str) -> None:
        self.notes.append(message)
        console.print(f"[dim]• {message}[/dim]")

    def finish(self, status: str = "SUCCESS", output_file: str = "") -> None:
        self.status = status
        self.output_file = str(output_file)
        elapsed = round(time.time() - self.start_time, 2)
        record = {
            "timestamp": datetime.now().isoformat(timespec="seconds"),
            "job": self.job_name,
            "status": self.status,
            "elapsed_sec": elapsed,
            "input": self.input_file,
            "output": self.output_file,
            "notes": self.notes,
        }
        log_path = LOG_DIR / "history.jsonl"
        with open(log_path, "a", encoding="utf-8") as f:
            f.write(json.dumps(record, ensure_ascii=False) + chr(10))

        color = "green" if status == "SUCCESS" else ("yellow" if status == "CANCELLED" else "red")
        console.print(f"[{color}]Job '{self.job_name}' finished: {status} ({elapsed}s)[/{color}]")
        if self.output_file:
            console.print(f"[bold]Saved to:[/bold] {self.output_file}")
