# `py_office_tools` (v2.0.0)

**A non-destructive, bilingual-aware (Arabic/English) Office & PDF document processing suite for the terminal.**

`py_office_tools` automates structural formatting, bilingual RTL/LTR typography, table styling, batch merging, table-of-contents generation, PDF manipulation, and LibreOffice PDF conversion—without ever overwriting original source files.
<img width="1911" height="919" alt="py_office_tools_20261225_231825" src="https://github.com/user-attachments/assets/04d2ec12-8b19-406a-b761-2cb0f76251f4" />

---

## Key Features

* **Non-Destructive Output Versioning:** Every processed file is saved in `output/` with a descriptive suffix (`_styled`, `_bilingual`, `_tables`, `_merged`, `_headings`, `_toc`, `_numbered`, `_cleaned`, `_split`, `_rot90`, `_text`, `_bookmarked`, `_outline`) and an automatic version counter (`_v2`, `_v3`, ...). Original input files are never modified.
* **Pre-Flight Document Inspection:** Before modifying DOCX, ODT, or PDF files, `scripts/doc_structure.py` inspects heading tags and visual typography (`VALID_OUTLINE`, `VISUAL_HEADINGS_ONLY`, `MIXED_STRUCTURE`, `NO_STRUCTURE_FOUND`, `SCANNED_NO_TEXT`) and lets you promote visual headings to real Heading 1–3 tags before proceeding.
* **Bilingual Arabic/English RTL Engine:** Automatically detects Arabic Unicode characters (`\u0600`–`\u06FF`), sets paragraph `bidi` direction and right alignment, and applies paired Latin and Complex Script (`w:cs`) fonts.
* **JSON Template Presets:** Separates visual styling rules (fonts, sizes, line spacing, margins) into editable JSON presets under `templates/`.
* **Interactive Menu & Standalone CLI Modes:** Run everything from the guided `menu.py` launcher or invoke any script directly with CLI flags for scripting and batch automation.
* **Execution Telemetry:** Logs job timestamps, durations, status, input/output paths, and step notes to `logs/history.jsonl`.

---

## Project Structure

```text
py_office_tools/
├── menu.py                     # Main 7-category interactive launcher
├── install.py                  # Cross-platform .venv & user launcher installer
├── run.sh                      # Linux/macOS launcher script
├── requirements.txt            # Direct Python dependencies
├── config.example.json         # Optional path & template override example
├── LICENSE                     # MIT License
├── VERSION                     # Current version (2.0.0)
├── CHANGELOG.md                # Release history
├── scripts/
│   ├── utils.py                # Shared paths, config loader, kdialog/CLI pickers, telemetry
│   ├── doc_structure.py        # Heading inspection, visual-to-heading promotion, TOC, numbering
│   ├── docx_style.py           # Template-driven DOCX styling & blank-line cleanup
│   ├── docx_bilingual.py       # Mixed Arabic/English RTL/LTR paragraph & run formatting
│   ├── docx_tables.py          # DOCX table inspection, auto-fit, borders, header shading
│   ├── docx_merge.py           # Natural-sorted multi-DOCX merging with page breaks
│   ├── doc_enhance.py          # Cover page, headers/footers, callout boxes, watermark text
│   ├── odt_style.py            # OpenDocument (.odt) paragraph & heading styling
│   ├── to_pdf.py               # Headless LibreOffice DOCX/ODT -> PDF conversion
│   └── pdf_tools.py            # PDF inspect, merge, split by page range, rotate, text/Markdown extract, outline
├── templates/
│   ├── standard_a4.json        # Balanced report preset (11 pt body, 2.0 cm margins)
│   ├── compact_reference.json  # Dense technical preset (10 pt body, 1.5 cm margins)
│   └── screen_large.json       # High-legibility reading preset (12.5 pt body, 2.5 cm margins)
├── output/                     # Auto-created versioned output folder (git-ignored)
└── logs/                       # Auto-created execution history logs (git-ignored)
```

---

## Requirements

* **Python:** 3.10 or newer
* **Python Packages (`requirements.txt`):**
  * `python-docx`, `docxcompose`, `odfpy` (DOCX & ODT processing)
  * `pymupdf`, `pymupdf4llm`, `pypdf`, `reportlab`, `Pillow` (PDF inspection, extraction & manipulation)
  * `arabic-reshaper`, `python-bidi` (Arabic text shaping & bidirectional layout)
  * `rich`, `questionary` (Terminal UI & interactive prompts)
* **Optional System Tools:**
  * **LibreOffice (`soffice` / `libreoffice`):** Required only for DOCX/ODT-to-PDF conversion (`scripts/to_pdf.py`).
  * **KDE `kdialog`:** Used on Linux desktops for graphical file-selection dialogs; falls back automatically to terminal path prompts when unavailable.

---

## Installation

1. Clone the repository and enter the project directory:
   ```bash
   git clone <repository-url>
   cd py_office_tools
   ```

2. Run the cross-platform installer (creates `.venv`, installs dependencies, and registers the `office-tools` user command):
   ```bash
   python3 install.py
   ```

---

## Usage

### Interactive Menu

Launch the main menu from anywhere (if `~/.local/bin` is in your `PATH`) or from the project folder:

```bash
office-tools
# or on Linux/macOS:
./run.sh
# or directly via the virtual environment:
.venv/bin/python menu.py
```

#### Menu Categories
1. **Inspect & Structure:** Inspect document headings, promote visual headings to Heading 1–3, insert Table of Contents, or add page numbers.
2. **Style & Bilingual:** Apply JSON template presets to DOCX, fix mixed Arabic/English RTL/LTR layout, clean excessive blank lines, or style ODT documents.
3. **Tables & Merge:** Style DOCX tables (auto-fit, header shading, borders) or merge multiple DOCX files in natural filename order.
4. **Enhance Document:** Insert a styled cover page, headers/footers, callout boxes, or text watermarks.
5. **Convert to PDF:** Convert single or batch DOCX/ODT files to PDF via headless LibreOffice.
6. **PDF Operations:** Inspect PDF structure, merge, split by page range, rotate pages, extract plain text/Markdown, or inject PDF bookmarks/outlines.
7. **History & Templates:** View recent execution logs from `logs/history.jsonl` or inspect template presets in `templates/`.

### Standalone CLI Examples

Every module in `scripts/` also supports direct CLI execution (`--help` lists all flags):

```bash
# Inspect heading structure of a DOCX or PDF
.venv/bin/python scripts/doc_structure.py --inspect input.docx

# Apply a formatting template preset to a DOCX
.venv/bin/python scripts/docx_style.py --input input.docx --template standard_a4

# Fix mixed Arabic/English RTL/LTR layout
.venv/bin/python scripts/docx_bilingual.py --input bilingual.docx

# Merge multiple DOCX files in natural order
.venv/bin/python scripts/docx_merge.py --inputs part1.docx part2.docx

# Convert DOCX or ODT to PDF via LibreOffice
.venv/bin/python scripts/to_pdf.py --input report.docx

# Extract Markdown from a PDF
.venv/bin/python scripts/pdf_tools.py --extract-md paper.pdf
```

---

## Optional Configuration (`config.json`)

To customize default folders or the default template preset without modifying code, copy `config.example.json` to `config.json` (which is ignored by Git) and edit any keys:

```json
{
  "output_dir": "output",
  "logs_dir": "logs",
  "default_browse_dir": "",
  "default_template": "standard_a4.json"
}
```

---

## Disclaimer & License

* **Use at Your Own Risk:** This software is provided "as is" without warranty of any kind. Always verify generated documents before official distribution.
* **License:** Released under the [MIT License](LICENSE) — `Copyright (c) 2026 foxydevlab`.
