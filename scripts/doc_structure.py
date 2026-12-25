#!/usr/bin/env python3
"""
doc_structure.py — Shared Structure Inspection & Heading Detection Engine
Module: scripts/doc_structure.py

Provides human-like structure detection across .docx, .odt, and .pdf files:
  - Evaluates position & standalone boundaries (excludes tables, long blocks, sentence endings)
  - Measures relative visual hierarchy against the document's own body text
  - Uses optional start-of-line structural/numbering clues (EN + AR) without hardcoding words
  - Filters repeating lesson micro-labels (e.g. "1. Definition", "4. Summary Table")
  - Classifies PDFs honestly (PDF_TYPE_1, PDF_TYPE_2, PDF_SCANNED) with exact Y-coordinates
  - Promotes visual headings into genuine Heading 1..3 / text:h outline levels on demand
"""

import re
import statistics
from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Optional, Tuple

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn

try:
    import pymupdf
    HAS_PYMUPDF = True
except ImportError:
    HAS_PYMUPDF = False

from pypdf import PdfReader

from odf.opendocument import load as odf_load
from odf import text as odf_text
from odf.element import Element as OdfElement


# ---------------------------------------------------------------------------
# Data Models
# ---------------------------------------------------------------------------

@dataclass
class HeadingCandidate:
    level: int                     # 1, 2, or 3
    title: str                     # Clean normalized heading title (EN + AR preserved)
    location_index: int            # Paragraph index (DOCX/ODT) or 0-based page index (PDF)
    y_top: Optional[float] = None  # Top Y coordinate in PDF points (PDF only)
    font_size: float = 0.0         # Detected font size in pt
    is_bold: bool = False
    is_explicit: bool = False      # True if already tagged as Heading 1..3 / text:h / PDF outline
    reason: str = ""               # Human-readable explanation of why this was matched


@dataclass
class DocumentInspection:
    file_path: str
    file_type: str                 # "DOCX", "ODT", "PDF_TYPE_1", "PDF_TYPE_2", "PDF_SCANNED"
    status: str                    # "VALID_OUTLINE", "VISUAL_HEADINGS_ONLY", "MIXED_STRUCTURE", "NO_STRUCTURE_FOUND", "SCANNED_NO_TEXT"
    total_blocks: int = 0
    existing_headings: List[HeadingCandidate] = field(default_factory=list)
    candidates: List[HeadingCandidate] = field(default_factory=list)
    warnings: List[str] = field(default_factory=list)

    @property
    def has_valid_outline(self) -> bool:
        return self.status == "VALID_OUTLINE" and len(self.existing_headings) > 0

    def summary_lines(self) -> List[str]:
        lines = [
            f"File Type   : {self.file_type}",
            f"Status      : {self.status}",
            f"Real Tags   : {len(self.existing_headings)} explicit heading(s)",
            f"Detected    : {len(self.candidates)} structural heading(s) total",
        ]
        if self.candidates:
            c1 = sum(1 for c in self.candidates if c.level == 1)
            c2 = sum(1 for c in self.candidates if c.level == 2)
            c3 = sum(1 for c in self.candidates if c.level == 3)
            lines.append(f"Hierarchy   : H1={c1} | H2={c2} | H3={c3}")
        for w in self.warnings:
            lines.append(f"Note        : {w}")
        return lines


# ---------------------------------------------------------------------------
# Text & Semantic Pattern Helpers (Position-Aware, Never Body-Word Blind)
# ---------------------------------------------------------------------------

ARABIC_CHAR_RE = re.compile(r"[؀-ۿݐ-ݿࢠ-ࣿ]")
LATIN_CHAR_RE = re.compile(r"[A-Za-z]")
SENTENCE_END_RE = re.compile(r"[.،؛,;!?؟]\s*$")
DIVIDER_ONLY_RE = re.compile(r"^[\s\-_=~*•·—–]{3,}$")

# Optional start-of-line structural prefixes (EN + AR)
LEVEL1_PREFIX_RE = re.compile(
    r"^(?:part|chapter|unit|book|volume|appendix|module|"
    r"الجزء|الباب|الفصل|الوحدة|ملحق|المرفق)[\s:\-–—0-9A-Za-zء-ي]*[:\-–—]?\s*",
    re.IGNORECASE,
)
LEVEL2_PREFIX_RE = re.compile(
    r"^(?:section|division|comparison|category|group|"
    r"القسم|المبحث|مقارنة|المجموعة)[\s:\-–—0-9A-Za-zء-ي]*[:\-–—]?\s*",
    re.IGNORECASE,
)
LEVEL3_PREFIX_RE = re.compile(
    r"^(?:topic|lesson|subject|rule|case|item|point|"
    r"الموضوع|الدرس|القاعدة|الحالة)[\s:\-–—0-9A-Za-zء-ي]*[:\-–—]?\s*",
    re.IGNORECASE,
)

# Multi-level numeric prefixes like "1.2.3 Title" vs "1.2 Title" vs "1. Title"
MULTI_NUM_RE = re.compile(r"^(\d+(?:\.\d+)+)[\s:\-–—\)]+\S+")
SIMPLE_NUM_RE = re.compile(r"^(\d{1,2})[\.\)\-–—:]\s+(\S+)")

# Common repeating lesson micro-labels inside topic blocks (excluded from main TOC)
MICRO_LABEL_RE = re.compile(
    r"^(?:\d{1,2}[\.\)\-:]\s*)?"
    r"(?:definition|examples?|rules?\s*(?:&|and)?\s*notes?|summary\s*table|"
    r"notes?|usage|form|structure|exceptions?|exercises?|practice|key\s*points?|"
    r"التعريف|أمثلة|مثال|قواعد\s*وملاحظات|ملاحظات|جدول\s*ملخص|الخلاصة|تمارين)"
    r"\s*[:\-–—]?\s*$",
    re.IGNORECASE,
)


def normalize_whitespace(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip()


def dominant_direction(text: str) -> str:
    """Returns 'RTL' if Arabic letters outnumber Latin letters, else 'LTR'."""
    ar = len(ARABIC_CHAR_RE.findall(text))
    en = len(LATIN_CHAR_RE.findall(text))
    return "RTL" if ar > en else "LTR"


def is_plausible_heading_text(text: str) -> bool:
    """Filters out empty lines, dividers, long prose paragraphs, and sentence endings."""
    clean = normalize_whitespace(text)
    if not clean or len(clean) < 2:
        return False
    if DIVIDER_ONLY_RE.match(clean):
        return False
    # Headings are concise standalone titles, not multi-sentence body blocks
    if len(clean) > 130 or len(clean.split()) > 18:
        return False
    # Sentences ending in period/comma/semicolon are prose, not titles
    if SENTENCE_END_RE.search(clean):
        return False
    # Exclude repeating lesson micro-labels ("1. Definition", "4. Summary Table")
    if MICRO_LABEL_RE.match(clean):
        return False
    return True


def classify_prefix_level(text: str) -> Optional[int]:
    """Returns explicit semantic level (1, 2, 3) if line starts with a structural prefix."""
    clean = normalize_whitespace(text)
    if LEVEL1_PREFIX_RE.match(clean):
        return 1
    if LEVEL2_PREFIX_RE.match(clean):
        return 2
    if LEVEL3_PREFIX_RE.match(clean):
        return 3
    m_multi = MULTI_NUM_RE.match(clean)
    if m_multi:
        depth = m_multi.group(1).count(".") + 1
        return min(depth, 3)
    return None


def assign_relative_levels(raw_items: List[dict], body_font_size: float) -> List[HeadingCandidate]:
    """
    Combines semantic start-of-line clues with relative visual weight (font size + bold)
    to assign clean H1 / H2 / H3 levels across any document.
    """
    if not raw_items:
        return []

    # Collect distinct visual tiers above body text
    visual_sizes = sorted(
        {round(item["font_size"], 1) for item in raw_items if item["font_size"] > body_font_size + 0.4},
        reverse=True,
    )

    candidates: List[HeadingCandidate] = []
    for item in raw_items:
        title = item["title"]
        fsize = round(item["font_size"], 1)
        is_bold = item["is_bold"]
        explicit_lvl = item.get("explicit_level")
        prefix_lvl = classify_prefix_level(title)

        if explicit_lvl in (1, 2, 3):
            level = explicit_lvl
            reason = f"Explicit Heading {level}"
        elif prefix_lvl in (1, 2, 3):
            level = prefix_lvl
            reason = f"Structural prefix + standalone line ({fsize}pt)"
        else:
            # Purely visual/boundary heading (no keyword prefix)
            if visual_sizes:
                if fsize >= visual_sizes[0] - 0.2:
                    level = 1
                elif len(visual_sizes) >= 2 and fsize >= visual_sizes[1] - 0.2:
                    level = 2
                else:
                    level = 3
            else:
                level = 2 if is_bold else 3
            reason = f"Visual hierarchy ({fsize}pt{', bold' if is_bold else ''})"

        candidates.append(
            HeadingCandidate(
                level=level,
                title=title,
                location_index=item["location_index"],
                y_top=item.get("y_top"),
                font_size=fsize,
                is_bold=is_bold,
                is_explicit=bool(explicit_lvl in (1, 2, 3)),
                reason=reason,
            )
        )

    return candidates


# ---------------------------------------------------------------------------
# DOCX Inspection & Heading Promotion
# ---------------------------------------------------------------------------

def _docx_para_font_info(para, default_pt: float = 11.0) -> Tuple[float, bool]:
    sizes = []
    bold_flags = []
    for run in para.runs:
        if not run.text or not run.text.strip():
            continue
        if run.font and run.font.size:
            sizes.append(run.font.size.pt)
        bold_flags.append(bool(run.bold))
    if not sizes and para.style and para.style.font and para.style.font.size:
        sizes.append(para.style.font.size.pt)
    if not bold_flags and para.style and para.style.font and para.style.font.bold:
        bold_flags.append(True)

    fsize = max(sizes) if sizes else default_pt
    is_bold = any(bold_flags)
    return fsize, is_bold


def _docx_explicit_heading_level(para) -> Optional[int]:
    sname = (para.style.name or "").lower() if para.style else ""
    for lvl in (1, 2, 3):
        if f"heading {lvl}" in sname or f"عنوان {lvl}" in sname:
            return lvl
    # Also check XML outlineLvl directly
    pPr = para._p.find(qn("w:pPr"))
    if pPr is not None:
        out_el = pPr.find(qn("w:outlineLvl"))
        if out_el is not None:
            val = out_el.get(qn("w:val"))
            if val is not None and val.isdigit():
                lvl_num = int(val) + 1
                if 1 <= lvl_num <= 3:
                    return lvl_num
    return None


def inspect_docx(path: str) -> DocumentInspection:
    doc = docx.Document(path)
    total_blocks = len(doc.paragraphs)

    # 1. Estimate dominant body font size
    body_sizes = []
    for p in doc.paragraphs:
        txt = normalize_whitespace(p.text)
        if len(txt) > 60:
            sz, _ = _docx_para_font_info(p)
            body_sizes.append(sz)
    body_pt = statistics.median(body_sizes) if body_sizes else 11.0

    # 2. Scan standalone paragraphs (tables are automatically excluded because doc.paragraphs skips tables)
    raw_items = []
    explicit_list = []

    for idx, p in enumerate(doc.paragraphs):
        txt = normalize_whitespace(p.text)
        if not txt:
            continue

        exp_lvl = _docx_explicit_heading_level(p)
        fsize, is_bold = _docx_para_font_info(p, default_pt=body_pt)

        if exp_lvl is not None:
            cand = HeadingCandidate(
                level=exp_lvl,
                title=txt,
                location_index=idx,
                font_size=fsize,
                is_bold=is_bold,
                is_explicit=True,
                reason=f"Explicit Heading {exp_lvl}",
            )
            explicit_list.append(cand)
            raw_items.append(
                {
                    "title": txt,
                    "location_index": idx,
                    "font_size": fsize,
                    "is_bold": is_bold,
                    "explicit_level": exp_lvl,
                }
            )
            continue

        if not is_plausible_heading_text(txt):
            continue

        prefix_lvl = classify_prefix_level(txt)
        is_visually_elevated = (fsize >= body_pt + 1.0) or (is_bold and fsize >= body_pt and len(txt) <= 85)

        if prefix_lvl is not None or is_visually_elevated:
            raw_items.append(
                {
                    "title": txt,
                    "location_index": idx,
                    "font_size": fsize,
                    "is_bold": is_bold,
                    "explicit_level": None,
                }
            )

    candidates = assign_relative_levels(raw_items, body_pt)
    warnings = []

    if explicit_list and len(explicit_list) == len(candidates):
        status = "VALID_OUTLINE"
    elif explicit_list and len(candidates) > len(explicit_list):
        status = "MIXED_STRUCTURE"
        warnings.append(
            f"Found {len(explicit_list)} tagged heading(s), plus {len(candidates) - len(explicit_list)} untagged visual/semantic heading(s)."
        )
    elif candidates:
        status = "VISUAL_HEADINGS_ONLY"
        warnings.append(
            "Headings are visually formatted as Normal text (no Heading 1-3 styles). LibreOffice PDF export will miss or cut off bookmarks unless promoted."
        )
    else:
        status = "NO_STRUCTURE_FOUND"
        warnings.append("No clear headings detected; document appears to be flat body text.")

    return DocumentInspection(
        file_path=str(path),
        file_type="DOCX",
        status=status,
        total_blocks=total_blocks,
        existing_headings=explicit_list,
        candidates=candidates,
        warnings=warnings,
    )


def promote_docx_headings(doc: docx.Document, candidates: List[HeadingCandidate]) -> int:
    """
    Assigns genuine Word/LibreOffice Heading 1..3 styles AND XML outlineLvl
    to the specified paragraph indices without losing text or bilingual content.
    """
    promoted = 0
    cand_map = {c.location_index: c for c in candidates}

    for idx, para in enumerate(doc.paragraphs):
        if idx not in cand_map:
            continue
        lvl = max(1, min(3, cand_map[idx].level))
        style_name = f"Heading {lvl}"
        try:
            para.style = doc.styles[style_name]
        except KeyError:
            pass

        # Explicitly guarantee XML outlineLvl (0-based: H1=0, H2=1, H3=2)
        pPr = para._p.get_or_add_pPr()
        for old in pPr.findall(qn("w:outlineLvl")):
            pPr.remove(old)
        out_el = OxmlElement("w:outlineLvl")
        out_el.set(qn("w:val"), str(lvl - 1))
        pPr.append(out_el)
        promoted += 1

    return promoted


# ---------------------------------------------------------------------------
# ODT Inspection & Heading Promotion
# ---------------------------------------------------------------------------

def _odf_plain_text(elem: OdfElement) -> str:
    parts = []
    for node in elem.childNodes:
        if node.nodeType == node.TEXT_NODE:
            parts.append(node.data)
        elif hasattr(node, "childNodes"):
            parts.append(_odf_plain_text(node))
    return normalize_whitespace("".join(parts))


def inspect_odt(path: str) -> DocumentInspection:
    doc = odf_load(str(path))
    explicit_list: List[HeadingCandidate] = []
    raw_items = []
    idx = 0

    for node in doc.text.childNodes:
        tag = getattr(node, "qname", None)
        if not tag:
            continue
        local = tag[1]
        if local not in ("h", "p"):
            continue
        txt = _odf_plain_text(node)
        if not txt:
            idx += 1
            continue

        if local == "h":
            lvl_attr = node.getAttribute("outlinelevel") or "1"
            lvl = max(1, min(3, int(lvl_attr))) if str(lvl_attr).isdigit() else 1
            explicit_list.append(
                HeadingCandidate(
                    level=lvl,
                    title=txt,
                    location_index=idx,
                    is_explicit=True,
                    reason=f"Explicit ODT Heading {lvl}",
                )
            )
            raw_items.append(
                {
                    "title": txt,
                    "location_index": idx,
                    "font_size": 14.0 - lvl,
                    "is_bold": True,
                    "explicit_level": lvl,
                }
            )
        elif is_plausible_heading_text(txt):
            prefix_lvl = classify_prefix_level(txt)
            if prefix_lvl is not None:
                raw_items.append(
                    {
                        "title": txt,
                        "location_index": idx,
                        "font_size": 14.0 - prefix_lvl,
                        "is_bold": True,
                        "explicit_level": None,
                    }
                )
        idx += 1

    candidates = assign_relative_levels(raw_items, 11.0)
    warnings = []

    if explicit_list and len(explicit_list) == len(candidates):
        status = "VALID_OUTLINE"
    elif explicit_list and len(candidates) > len(explicit_list):
        status = "MIXED_STRUCTURE"
        warnings.append("Some headings use text:h tags while others are plain text:p paragraphs.")
    elif candidates:
        status = "VISUAL_HEADINGS_ONLY"
        warnings.append("Headings are plain text:p paragraphs (no text:h outline levels).")
    else:
        status = "NO_STRUCTURE_FOUND"
        warnings.append("No structural headings detected in ODT body.")

    return DocumentInspection(
        file_path=str(path),
        file_type="ODT",
        status=status,
        total_blocks=idx,
        existing_headings=explicit_list,
        candidates=candidates,
        warnings=warnings,
    )


def promote_odt_headings(doc, candidates: List[HeadingCandidate]) -> int:
    """Converts matched text:p nodes into genuine text:h outline nodes in-place."""
    cand_map = {c.location_index: c for c in candidates}
    promoted = 0
    idx = 0

    for node in list(doc.text.childNodes):
        tag = getattr(node, "qname", None)
        if not tag or tag[1] not in ("h", "p"):
            continue
        txt = _odf_plain_text(node)
        if not txt:
            idx += 1
            continue

        if idx in cand_map:
            lvl = max(1, min(3, cand_map[idx].level))
            if tag[1] == "h":
                node.setAttribute("outlinelevel", str(lvl))
            else:
                new_h = odf_text.H(outlinelevel=str(lvl))
                for child in list(node.childNodes):
                    new_h.addElement(child) if hasattr(child, "qname") else new_h.addText(child.data)
                doc.text.insertBefore(new_h, node)
                doc.text.removeChild(node)
            promoted += 1
        idx += 1

    return promoted


# ---------------------------------------------------------------------------
# PDF Inspection (Type 1 Project-Created vs. Type 2 External vs. Scanned)
# ---------------------------------------------------------------------------

def inspect_pdf(path: str) -> DocumentInspection:
    """
    Inspects any PDF using PyMuPDF (preferred) or pypdf fallback:
      - Classifies as PDF_TYPE_1 (LibreOffice/PY_OFFICE_TOOLS output), PDF_TYPE_2 (external text), or PDF_SCANNED
      - Extracts existing outline bookmarks
      - Detects visual/semantic heading candidates with exact page index & top Y coordinate
    """
    p_str = str(path)
    existing: List[HeadingCandidate] = []
    warnings: List[str] = []

    if HAS_PYMUPDF:
        doc = pymupdf.open(p_str)
        meta = doc.metadata or {}
        producer = f"{meta.get('producer', '')} {meta.get('creator', '')}".lower()
        is_type_1 = any(k in producer for k in ("libreoffice", "writer", "reportlab", "py_office_tools"))

        # Read existing TOC
        for entry in doc.get_toc(simple=True):
            lvl, title, page_1based = entry[0], normalize_whitespace(entry[1]), entry[2]
            existing.append(
                HeadingCandidate(
                    level=max(1, min(3, lvl)),
                    title=title,
                    location_index=max(0, page_1based - 1),
                    is_explicit=True,
                    reason="Existing PDF bookmark",
                )
            )

        # Scan text blocks across all pages with font sizes & bounding boxes
        all_body_sizes = []
        raw_lines = []
        total_chars = 0

        for page_idx in range(len(doc)):
            page = doc[page_idx]
            # Identify table bounding boxes if PyMuPDF table finder is available
            table_rects = []
            try:
                tabs = page.find_tables()
                if tabs and tabs.tables:
                    table_rects = [pymupdf.Rect(t.bbox) for t in tabs.tables]
            except Exception:
                table_rects = []

            page_dict = page.get_text("dict")
            for block in page_dict.get("blocks", []):
                if block.get("type") != 0:
                    continue
                b_rect = pymupdf.Rect(block["bbox"])
                # Skip lines inside tables
                if any(b_rect.intersects(tr) and (b_rect & tr).get_area() > 0.5 * b_rect.get_area() for tr in table_rects):
                    continue

                for line in block.get("lines", []):
                    spans = line.get("spans", [])
                    if not spans:
                        continue
                    line_text = normalize_whitespace("".join(s.get("text", "") for s in spans))
                    if not line_text:
                        continue
                    total_chars += len(line_text)
                    max_sz = max(s.get("size", 0.0) for s in spans)
                    is_bold = any(
                        bool(s.get("flags", 0) & 16) or "bold" in s.get("font", "").lower()
                        for s in spans
                    )
                    y_top = float(line["bbox"][1])

                    if len(line_text) > 55:
                        all_body_sizes.append(max_sz)

                    raw_lines.append(
                        {
                            "title": line_text,
                            "location_index": page_idx,
                            "y_top": y_top,
                            "font_size": max_sz,
                            "is_bold": is_bold,
                        }
                    )

        page_count = len(doc)
        doc.close()

        if total_chars < max(30, page_count * 10):
            return DocumentInspection(
                file_path=p_str,
                file_type="PDF_SCANNED",
                status="SCANNED_NO_TEXT",
                total_blocks=page_count,
                existing_headings=existing,
                candidates=[],
                warnings=["Scanned or image-only PDF detected (no selectable text layer). OCR is required before indexing."],
            )

        body_pt = statistics.median(all_body_sizes) if all_body_sizes else 11.0
        filtered_raw = []
        for item in raw_lines:
            txt = item["title"]
            if not is_plausible_heading_text(txt):
                continue
            prefix_lvl = classify_prefix_level(txt)
            is_elevated = (item["font_size"] >= body_pt + 1.0) or (
                item["is_bold"] and item["font_size"] >= body_pt - 0.1 and len(txt) <= 85
            )
            if prefix_lvl is not None or is_elevated:
                filtered_raw.append(item)

        # Sort strictly top-to-bottom per page
        filtered_raw.sort(key=lambda x: (x["location_index"], x["y_top"]))
        candidates = assign_relative_levels(filtered_raw, body_pt)

        file_type = "PDF_TYPE_1" if is_type_1 else "PDF_TYPE_2"
        if not is_type_1:
            warnings.append("External PDF (Type 2): heading detection relies on embedded text & font sizes; review preview before saving.")

        if existing and len(existing) >= max(3, int(len(candidates) * 0.75)):
            status = "VALID_OUTLINE"
        elif existing and candidates:
            status = "MIXED_STRUCTURE"
            warnings.append(
                f"Existing PDF bookmarks appear incomplete ({len(existing)} found vs. {len(candidates)} headings detected in document)."
            )
        elif candidates:
            status = "VISUAL_HEADINGS_ONLY"
            warnings.append("PDF has 0 bookmarks, but clear headings were detected in the text layer.")
        else:
            status = "NO_STRUCTURE_FOUND"
            warnings.append("Text layer exists, but no distinct heading hierarchy could be inferred.")

        return DocumentInspection(
            file_path=p_str,
            file_type=file_type,
            status=status,
            total_blocks=page_count,
            existing_headings=existing,
            candidates=candidates,
            warnings=warnings,
        )

    # Fallback if PyMuPDF were ever unavailable
    reader = PdfReader(p_str)
    warnings.append("PyMuPDF unavailable; running basic pypdf fallback without font-size/Y-coordinate precision.")
    return DocumentInspection(
        file_path=p_str,
        file_type="PDF_TYPE_2",
        status="NO_STRUCTURE_FOUND",
        total_blocks=len(reader.pages),
        warnings=warnings,
    )


# ---------------------------------------------------------------------------
# Unified Entry Point
# ---------------------------------------------------------------------------

def inspect_document(path: str) -> DocumentInspection:
    ext = Path(path).suffix.lower()
    if ext == ".docx":
        return inspect_docx(path)
    if ext == ".odt":
        return inspect_odt(path)
    if ext == ".pdf":
        return inspect_pdf(path)
    raise ValueError(f"Unsupported file type for structure inspection: {ext}")
