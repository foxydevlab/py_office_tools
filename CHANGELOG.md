# Changelog

All notable changes to `py_office_tools` are documented in this file.

## [2.0.0] - 2026-12-25

### Added
- **Interactive Menu Launcher (`menu.py`):** Grouped 7-category terminal interface powered by `questionary` and `rich`.
- **Pre-Flight Document Inspection (`scripts/doc_structure.py`):** Structural analysis (`VALID_OUTLINE`, `VISUAL_HEADINGS_ONLY`, `MIXED_STRUCTURE`, `NO_STRUCTURE_FOUND`, `SCANNED_NO_TEXT`) with interactive heading promotion before modifying documents.
- **Bilingual RTL/LTR Engine (`scripts/docx_bilingual.py`):** Automatic Arabic script detection (`\u0600`–`\u06FF`), paragraph `bidi` flags, right alignment, and run-level `w:cs` complex-script font enforcement.
- **Formatting Presets (`templates/`):** JSON-driven typography and margin presets (`standard_a4.json`, `compact_reference.json`, `screen_large.json`).
- **Expanded Document & PDF Modules:** Added `scripts/docx_tables.py`, `scripts/docx_merge.py`, `scripts/doc_enhance.py`, `scripts/odt_style.py`, `scripts/to_pdf.py`, and `scripts/pdf_tools.py`.
- **Job Telemetry (`scripts/utils.py`):** Non-destructive `_v2` output versioning and JSONL execution logging to `logs/history.jsonl`.
- **Cross-Platform Packaging:** Added `install.py`, `requirements.txt`, `config.example.json` support, and MIT `LICENSE`.
