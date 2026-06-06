"""
utils/infographic_builder.py
Builds a single-slide A4-portrait infographic (.pptx) with an ocean colour theme.
Stat callout boxes always appear; a column chart is added when values are numeric.
"""
import re
import uuid
from pathlib import Path

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE as ST
from pptx.chart.data import ChartData
from pptx.enum.chart import XL_CHART_TYPE

OUTPUT_DIR = Path(__file__).parent.parent / "outputs"
OUTPUT_DIR.mkdir(exist_ok=True)

# ── Ocean palette ──────────────────────────────────────────────────────────────
MIDNIGHT  = RGBColor(0x21, 0x29, 0x5C)  # title background
DEEP_BLUE = RGBColor(0x06, 0x5A, 0x82)  # headings, stat 1
TEAL      = RGBColor(0x1C, 0x72, 0x93)  # summary strip, stat 2
SEAFOAM   = RGBColor(0x00, 0xA8, 0x96)  # accent stripe, stat 3, footer
MINT      = RGBColor(0x02, 0xC3, 0x9A)  # dot 4
WHITE     = RGBColor(0xFF, 0xFF, 0xFF)
PALE      = RGBColor(0xEB, 0xF5, 0xF9)  # slide background
DARK      = RGBColor(0x2C, 0x3E, 0x50)  # body text
ICE       = RGBColor(0xBB, 0xDD, 0xEE)  # stat sub-label

STAT_COLORS = [DEEP_BLUE, TEAL, SEAFOAM]
DOT_COLORS  = [SEAFOAM, TEAL, DEEP_BLUE, MINT]

# Slide dimensions — A4 portrait
W = 7.48
H = 10.59


# ── Low-level helpers ──────────────────────────────────────────────────────────

def _rect(slide, x, y, w, h, color, shape=ST.RECTANGLE):
    s = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    s.fill.solid()
    s.fill.fore_color.rgb = color
    s.line.fill.background()
    return s


def _txt(slide, x, y, w, h, text, size, bold=False, italic=False,
         color=WHITE, align=PP_ALIGN.CENTER):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.size    = Pt(size)
    run.font.bold    = bold
    run.font.italic  = italic
    run.font.color.rgb = color
    return tb


def _try_numeric(val: str):
    """Extract a float from strings like '68%', '£1.2M', '3×', '4,500'."""
    cleaned = re.sub(r"[£$€,×xX%\s]", "", val)
    mult = 1
    if cleaned.upper().endswith("M"):
        cleaned, mult = cleaned[:-1], 1_000_000
    elif cleaned.upper().endswith("K"):
        cleaned, mult = cleaned[:-1], 1_000
    try:
        return float(cleaned) * mult
    except ValueError:
        return None


# ── Section renderers ──────────────────────────────────────────────────────────

def _header(slide, title, subtitle):
    _rect(slide, 0, 0, W, 1.45, MIDNIGHT)
    _txt(slide, 0.25, 0.1, W - 0.5, 0.8, title, 24, bold=True, color=WHITE)
    if subtitle:
        _txt(slide, 0.25, 0.9, W - 0.5, 0.44, subtitle, 11,
             italic=True, color=ICE)
    # Seafoam accent stripe
    _rect(slide, 0, 1.45, W, 0.08, SEAFOAM)
    return 1.53


def _summary_strip(slide, y, text):
    if not text:
        return y
    _rect(slide, 0, y, W, 0.68, TEAL)
    _txt(slide, 0.28, y + 0.07, W - 0.56, 0.56, text, 9.5,
         italic=True, color=WHITE, align=PP_ALIGN.LEFT)
    return y + 0.68


def _stat_boxes(slide, y, stat_pairs):
    n     = len(stat_pairs)
    box_w = (W - 0.5) / n
    box_h = 1.7
    gap   = 0.12

    for i, (val, label) in enumerate(stat_pairs):
        bx  = 0.25 + i * box_w
        col = STAT_COLORS[i % len(STAT_COLORS)]
        _rect(slide, bx + gap / 2, y, box_w - gap, box_h, col,
              ST.ROUNDED_RECTANGLE)
        # Big number
        _txt(slide, bx + gap / 2, y + 0.15, box_w - gap, 0.95,
             val, 34, bold=True, color=WHITE)
        # Label
        _txt(slide, bx + gap / 2, y + 1.1, box_w - gap, 0.48,
             label, 9, color=ICE)

    return y + box_h + 0.18


def _column_chart(slide, y, stat_pairs):
    numeric = [(lbl, _try_numeric(val)) for val, lbl in stat_pairs]
    numeric = [(lbl, n) for lbl, n in numeric if n is not None]

    if len(numeric) < 2:
        return y  # not enough numeric values — skip chart

    chart_h = 2.2
    cd = ChartData()
    cd.categories = [lbl for lbl, _ in numeric]
    cd.add_series("", [n for _, n in numeric])

    chart = slide.shapes.add_chart(
        XL_CHART_TYPE.COLUMN_CLUSTERED,
        Inches(0.4), Inches(y),
        Inches(W - 0.8), Inches(chart_h),
        cd,
    ).chart

    chart.has_legend = False
    chart.has_title  = False

    # Ocean blue bars
    series = chart.series[0]
    series.format.fill.solid()
    series.format.fill.fore_color.rgb = DEEP_BLUE

    # Clean axis styling
    try:
        va = chart.value_axis
        va.has_major_gridlines = True
        va.major_gridlines.format.line.color.rgb = RGBColor(0xCC, 0xDD, 0xEE)
        ca = chart.category_axis
        ca.tick_labels.font.size = Pt(8)
        ca.tick_labels.font.color.rgb = DARK
        va.tick_labels.font.size = Pt(8)
        va.tick_labels.font.color.rgb = DARK
        chart.plot_area.format.fill.background()
        chart.chart_area.format.fill.background()
    except Exception:
        pass

    return y + chart_h + 0.15


def _findings(slide, y, heading, body, bullets):
    # Heading bar
    _rect(slide, 0.25, y, W - 0.5, 0.36, DEEP_BLUE)
    _txt(slide, 0.35, y + 0.04, W - 0.7, 0.3,
         heading, 11, bold=True, color=WHITE, align=PP_ALIGN.LEFT)
    y += 0.44

    if body:
        _txt(slide, 0.35, y, W - 0.7, 0.4, body, 9,
             color=DARK, align=PP_ALIGN.LEFT)
        y += 0.42

    for i, bullet in enumerate(bullets):
        if not bullet:
            continue
        dot = slide.shapes.add_shape(
            ST.OVAL,
            Inches(0.28), Inches(y + 0.07),
            Inches(0.16), Inches(0.16),
        )
        dot.fill.solid()
        dot.fill.fore_color.rgb = DOT_COLORS[i % len(DOT_COLORS)]
        dot.line.fill.background()

        _txt(slide, 0.52, y, W - 0.77, 0.32, bullet, 9,
             color=DARK, align=PP_ALIGN.LEFT)
        y += 0.34

    return y


def _footer(slide, conclusion_body, takeaways, org_date):
    footer_y = H - 0.62
    # Conclusion strip just above footer
    if conclusion_body or takeaways:
        parts = [conclusion_body] + takeaways
        text  = "  ·  ".join(p for p in parts if p)
        _rect(slide, 0, footer_y - 0.65, W, 0.65, MIDNIGHT)
        _txt(slide, 0.25, footer_y - 0.6, W - 0.5, 0.55, text, 8.5, color=WHITE)
    # Seafoam footer band
    _rect(slide, 0, footer_y, W, 0.62, SEAFOAM)
    _txt(slide, 0.25, footer_y + 0.12, W - 0.5, 0.38, org_date, 8.5, color=WHITE)


# ── Public entry point ─────────────────────────────────────────────────────────

def build_infographic(structured: dict) -> str:
    """Generate a one-slide ocean-themed infographic and return the filename."""
    # Index sections by type (first occurrence wins)
    secs: dict = {}
    for s in structured.get("slides", []):
        secs.setdefault(s["type"], s.get("tokens", {}))

    title_t   = secs.get("title",   {})
    stats_t   = secs.get("stats",   {})
    content_t = secs.get("content") or secs.get("results") or {}
    concl_t   = secs.get("conclusion", {})

    # ── Create blank A4-portrait slide ─────────────────────────────────────────
    prs = Presentation()
    prs.slide_width  = Inches(W)
    prs.slide_height = Inches(H)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Pale background
    bg = slide.shapes.add_shape(ST.RECTANGLE, Inches(0), Inches(0), Inches(W), Inches(H))
    bg.fill.solid(); bg.fill.fore_color.rgb = PALE; bg.line.fill.background()

    # ── Layout ─────────────────────────────────────────────────────────────────
    title    = title_t.get("TITLE")    or structured.get("title", "Infographic")
    subtitle = title_t.get("SUBTITLE", "")
    summary  = stats_t.get("DATA_SUMMARY", "")

    y = _header(slide, title, subtitle)
    y = _summary_strip(slide, y, summary)
    y += 0.18  # breathing room

    stat_pairs = [
        (stats_t.get(f"STAT_{i}", ""), stats_t.get(f"STAT_LABEL_{i}", ""))
        for i in range(1, 4)
        if stats_t.get(f"STAT_{i}")
    ]
    if stat_pairs:
        y = _stat_boxes(slide, y, stat_pairs)
        y = _column_chart(slide, y, stat_pairs)

    bullets = [content_t.get(f"BULLET_{i}", "") for i in range(1, 5)]
    _findings(slide, y,
              content_t.get("HEADING", "Key Findings"),
              content_t.get("BODY",    ""),
              bullets)

    org_date = "  |  ".join(filter(None, [
        structured.get("org_name", ""),
        title_t.get("DATE",   ""),
        title_t.get("AUTHOR", ""),
    ]))
    takeaways = [t for t in [concl_t.get("TAKEAWAY_1", ""),
                              concl_t.get("TAKEAWAY_2", "")] if t]
    _footer(slide, concl_t.get("BODY", ""), takeaways, org_date)

    filename = f"output_{uuid.uuid4().hex[:8]}.pptx"
    prs.save(OUTPUT_DIR / filename)
    return filename
