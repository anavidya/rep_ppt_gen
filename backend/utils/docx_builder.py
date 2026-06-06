"""
utils/docx_builder.py
Populates a .docx report template with AI-generated content.
All styling comes from the template — nothing is applied here.
"""
from pathlib import Path
import uuid
from docx import Document
from docx.oxml.ns import qn

OUTPUT_DIR = Path(__file__).parent.parent / "outputs"
OUTPUT_DIR.mkdir(exist_ok=True)


def _clear_body(doc: Document):
    """Remove all body content, keeping section properties (margins, header, footer)."""
    body = doc.element.body
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


# ── Section builders ──────────────────────────────────────────────────────────

def _build_title(doc: Document, tokens: dict):
    title = tokens.get("TITLE") or tokens.get("HEADING", "Report")
    doc.add_heading(title, level=0)

    subtitle = tokens.get("SUBTITLE", "")
    if subtitle:
        doc.add_paragraph(subtitle)

    meta_parts = [tokens.get("DATE", ""), tokens.get("AUTHOR", "")]
    meta = "  |  ".join(x for x in meta_parts if x)
    if meta:
        doc.add_paragraph(meta)

    doc.add_page_break()


def _build_executive_summary(doc: Document, tokens: dict):
    doc.add_heading(tokens.get("HEADING", "Executive Summary"), level=1)
    if tokens.get("SUMMARY"):
        doc.add_paragraph(tokens["SUMMARY"])
    for key in ("KEY_POINT_1", "KEY_POINT_2", "KEY_POINT_3"):
        if tokens.get(key):
            doc.add_paragraph(tokens[key], style="List Bullet")
    doc.add_paragraph()


def _build_content(doc: Document, tokens: dict):
    doc.add_heading(tokens.get("HEADING", ""), level=1)
    body = tokens.get("BODY") or tokens.get("SUMMARY", "")
    if body:
        doc.add_paragraph(body)
    for key in sorted(k for k in tokens if k.startswith("BULLET_")):
        if tokens.get(key):
            doc.add_paragraph(tokens[key], style="List Bullet")
    doc.add_paragraph()


def _build_methodology(doc: Document, tokens: dict):
    doc.add_heading(tokens.get("HEADING", "Methodology"), level=1)
    for key in sorted(k for k in tokens if k.startswith("STEP_")):
        if tokens.get(key):
            doc.add_paragraph(tokens[key], style="List Number")
    doc.add_paragraph()


def _build_stats(doc: Document, tokens: dict):
    doc.add_heading(tokens.get("HEADING", "Key Statistics"), level=1)
    for sk, lk in [("STAT_1", "STAT_LABEL_1"), ("STAT_2", "STAT_LABEL_2"), ("STAT_3", "STAT_LABEL_3")]:
        if tokens.get(sk):
            label = tokens.get(lk, "")
            text  = f"{tokens[sk]}  —  {label}" if label else tokens[sk]
            doc.add_paragraph(text)
    if tokens.get("DATA_SUMMARY"):
        doc.add_paragraph(tokens["DATA_SUMMARY"])
    doc.add_paragraph()


def _build_conclusion(doc: Document, tokens: dict):
    doc.add_heading(tokens.get("HEADING", "Conclusion"), level=1)
    if tokens.get("BODY"):
        doc.add_paragraph(tokens["BODY"])
    for key in ("TAKEAWAY_1", "TAKEAWAY_2"):
        if tokens.get(key):
            doc.add_paragraph(tokens[key])
    doc.add_paragraph()


SECTION_BUILDERS = {
    "title":             _build_title,
    "executive_summary": _build_executive_summary,
    "summary":           _build_executive_summary,
    "content":           _build_content,
    "results":           _build_content,
    "methodology":       _build_methodology,
    "stats":             _build_stats,
    "conclusion":        _build_conclusion,
}


def build_docx(structured: dict, template_path: str) -> str:
    doc = Document(template_path)
    _clear_body(doc)

    for section_def in structured.get("slides", []):
        if not section_def.get("tokens"):
            continue
        stype   = section_def.get("type", "content")
        tokens  = section_def.get("tokens", {})
        builder = SECTION_BUILDERS.get(stype, _build_content)
        builder(doc, tokens)

    filename = f"output_{uuid.uuid4().hex[:8]}.docx"
    doc.save(OUTPUT_DIR / filename)
    return filename
