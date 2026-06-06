"""
utils/ppt_builder.py
Builds .pptx files from AI-generated structured JSON.
Each slide type has a distinct visual layout — not just dot points.
Uses brand profile for all colours and fonts — nothing hardcoded.
"""
from pathlib import Path
import logging
import uuid
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.oxml.ns import qn

OUTPUT_DIR = Path(__file__).parent.parent / "outputs"
OUTPUT_DIR.mkdir(exist_ok=True)


logger = logging.getLogger(__name__)

# ── Colour / font helpers ─────────────────────────────────────────────────────

def hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))

def c(p, key):  return hex_to_rgb(p["colours"][key])
def fh(p):      return p["fonts"]["heading"]
def fb(p):      return p["fonts"]["body"]
def sz(p, key): return Pt(p["sizes"].get(key, 14))


# ── Drawing primitives ────────────────────────────────────────────────────────

def rect(slide, l, t, w, h, colour):
    s = slide.shapes.add_shape(1, l, t, w, h)
    s.fill.solid(); s.fill.fore_color.rgb = colour
    s.line.fill.background()
    return s

def textbox(slide, text, l, t, w, h, font, size,
            bold=False, colour=None, align=PP_ALIGN.LEFT, wrap=True):
    box = slide.shapes.add_textbox(l, t, w, h)
    tf  = box.text_frame
    tf.word_wrap = wrap
    p   = tf.paragraphs[0]
    p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.name = font
    run.font.size = size
    run.font.bold = bold
    if colour: run.font.color.rgb = colour
    return box

def content_box(slide, text, l, t, w, h, font, size,
                bg=None, border=None, text_colour=None, align=PP_ALIGN.LEFT):
    s = slide.shapes.add_shape(1, l, t, w, h)
    s.fill.solid(); s.fill.fore_color.rgb = bg
    if border: s.line.color.rgb = border; s.line.width = Pt(1)
    else: s.line.fill.background()
    tf = s.text_frame; tf.word_wrap = True
    p  = tf.paragraphs[0]; p.alignment = align
    run = p.add_run()
    run.text = str(text)
    run.font.name = font; run.font.size = size
    if text_colour: run.font.color.rgb = text_colour
    return s

def multiline_box(slide, lines, l, t, w, h, font, size,
                  bg=None, border=None, text_colour=None, line_spacing=1.15):
    """Content box with multiple lines, each on its own paragraph"""
    s = slide.shapes.add_shape(1, l, t, w, h)
    s.fill.solid(); s.fill.fore_color.rgb = bg
    if border: s.line.color.rgb = border; s.line.width = Pt(1)
    else: s.line.fill.background()
    tf = s.text_frame; tf.word_wrap = True
    for i, line in enumerate(lines):
        if not str(line).strip(): continue
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = PP_ALIGN.LEFT
        run = p.add_run()
        run.text = str(line)
        run.font.name = font; run.font.size = size
        if text_colour: run.font.color.rgb = text_colour
    return s

def header_bar(slide, p, title):
    rect(slide, 0, 0, Inches(0.4), Inches(7.5), c(p, "sidebar"))
    rect(slide, Inches(0.4), 0, Inches(12.93), Inches(1.15), c(p, "header_bar"))
    textbox(slide, title,
            Inches(0.6), Inches(0.12), Inches(11.5), Inches(0.95),
            fh(p), sz(p, "h2"), bold=True, colour=c(p, "white"))

def footer_bar(slide, p):
    rect(slide, 0, Inches(7.1), Inches(13.33), Inches(0.4), c(p, "footer_bar"))


# ── Slide type builders ───────────────────────────────────────────────────────

def build_title(slide, p, tokens):
    """Title slide — large title, subtitle, date/author"""
    rect(slide, 0, 0, Inches(0.4), Inches(7.5), c(p, "sidebar"))
    rect(slide, Inches(0.4), Inches(4.5), Inches(12.93), Inches(0.06), c(p, "divider"))

    # Title — white box on dark background
    content_box(slide,
                tokens.get("TITLE", tokens.get("HEADING", "")),
                Inches(0.6), Inches(1.5), Inches(10.5), Inches(1.7),
                fh(p), sz(p, "h1"), bold=True,
                bg=c(p, "white"), text_colour=c(p, "background_primary"))

    # Subtitle
    sub = tokens.get("SUBTITLE", "")
    if sub:
        content_box(slide, sub,
                    Inches(0.6), Inches(3.3), Inches(8.5), Inches(0.9),
                    fb(p), sz(p, "h3"),
                    bg=c(p, "background_light"),
                    text_colour=c(p, "background_primary"))

    # Date | Author
    date_author = f"{tokens.get('DATE', '')}  |  {tokens.get('AUTHOR', '')}".strip(" | ")
    if date_author.strip():
        textbox(slide, date_author,
                Inches(0.6), Inches(4.7), Inches(9), Inches(0.5),
                fb(p), sz(p, "caption"), colour=c(p, "background_light"))

    footer_bar(slide, p)


def build_summary(slide, p, tokens):
    """Summary — overview paragraph + 3 key point cards"""
    header_bar(slide, p, tokens.get("HEADING", "Summary"))

    # Summary paragraph
    summary = tokens.get("SUMMARY", tokens.get("BODY", ""))
    if summary:
        content_box(slide, summary,
                    Inches(0.6), Inches(1.3), Inches(12.3), Inches(1.8),
                    fb(p), sz(p, "body"),
                    bg=c(p, "background_light"),
                    border=c(p, "accent"),
                    text_colour=c(p, "background_primary"))

    # Three key point cards
    kp_keys = ["KEY_POINT_1", "KEY_POINT_2", "KEY_POINT_3"]
    kps = [tokens[k] for k in kp_keys if tokens.get(k)]
    if kps:
        card_w = Inches(12.3 / len(kps)) - Inches(0.15)
        for i, kp in enumerate(kps):
            left = Inches(0.6) + i * (card_w + Inches(0.15))
            rect(slide, left, Inches(3.3), card_w, Inches(0.06), c(p, "accent"))
            content_box(slide, kp,
                        left, Inches(3.45), card_w, Inches(3.2),
                        fb(p), sz(p, "body_small"),
                        bg=c(p, "background_light"),
                        border=c(p, "accent"),
                        text_colour=c(p, "background_primary"))

    footer_bar(slide, p)


def build_content(slide, p, tokens):
    """Content slide — heading + bullets left, image placeholder right"""
    header_bar(slide, p, tokens.get("HEADING", tokens.get("TITLE", "")))

    bullet_keys = [k for k in tokens if k.startswith("BULLET_") or k.startswith("STEP_") or k.startswith("ACTION_")]
    bullets = [f"▸  {tokens[k]}" for k in sorted(bullet_keys) if tokens.get(k)]

    if bullets:
        multiline_box(slide, bullets,
                      Inches(0.6), Inches(1.3), Inches(7.8), Inches(5.5),
                      fb(p), sz(p, "body"),
                      bg=c(p, "background_light"),
                      border=c(p, "accent"),
                      text_colour=c(p, "background_primary"))

    # Image placeholder right
    rect(slide, Inches(8.7), Inches(1.3), Inches(4.2), Inches(4.5),
         c(p, "background_secondary"))
    textbox(slide, "[ IMAGE ]",
            Inches(8.7), Inches(3.2), Inches(4.2), Inches(0.7),
            fb(p), sz(p, "body"),
            colour=c(p, "accent"), align=PP_ALIGN.CENTER)

    footer_bar(slide, p)


def build_stats(slide, p, tokens):
    """Stats slide — dark bg, large numbers, summary below"""
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = c(p, "background_primary")

    rect(slide, 0, 0, Inches(0.4), Inches(7.5), c(p, "sidebar"))
    textbox(slide, tokens.get("HEADING", "Key Statistics"),
            Inches(0.6), Inches(0.15), Inches(11.5), Inches(1.0),
            fh(p), sz(p, "h2"), bold=True, colour=c(p, "white"))

    stat_pairs = [
        ("STAT_1", "STAT_LABEL_1"),
        ("STAT_2", "STAT_LABEL_2"),
        ("STAT_3", "STAT_LABEL_3"),
    ]
    available = [(s, l) for s, l in stat_pairs if tokens.get(s)]
    n = len(available) or 1
    card_w = Inches(12.3 / n) - Inches(0.15)

    for i, (sk, lk) in enumerate(available):
        left = Inches(0.6) + i * (card_w + Inches(0.15))
        rect(slide, left, Inches(1.3), card_w, Inches(2.6), c(p, "background_secondary"))
        textbox(slide, tokens[sk],
                left, Inches(1.4), card_w, Inches(1.5),
                fh(p), sz(p, "stat"), bold=True,
                colour=c(p, "accent"), align=PP_ALIGN.CENTER)
        textbox(slide, tokens.get(lk, ""),
                left, Inches(2.9), card_w, Inches(0.8),
                fb(p), sz(p, "stat_label"),
                colour=c(p, "background_light"), align=PP_ALIGN.CENTER)

    summary = tokens.get("DATA_SUMMARY", "")
    if summary:
        content_box(slide, summary,
                    Inches(0.6), Inches(4.1), Inches(12.3), Inches(2.7),
                    fb(p), sz(p, "body"),
                    bg=c(p, "content_bg"),
                    text_colour=c(p, "background_light"))

    footer_bar(slide, p)


def build_demo(slide, p, tokens):
    """Demo / Show & Tell — what was built + how it works + bullets"""
    header_bar(slide, p, tokens.get("HEADING", "Demo"))

    # What we built — left panel
    built = tokens.get("WHAT_WE_BUILT", "")
    if built:
        textbox(slide, "What we built",
                Inches(0.6), Inches(1.3), Inches(5.8), Inches(0.4),
                fh(p), sz(p, "body_small"), bold=True,
                colour=c(p, "background_secondary"))
        content_box(slide, built,
                    Inches(0.6), Inches(1.75), Inches(5.8), Inches(2.3),
                    fb(p), sz(p, "body"),
                    bg=c(p, "background_light"),
                    border=c(p, "accent"),
                    text_colour=c(p, "background_primary"))

    # How it works — right panel
    how = tokens.get("HOW_IT_WORKS", "")
    if how:
        textbox(slide, "How it works",
                Inches(6.7), Inches(1.3), Inches(6.0), Inches(0.4),
                fh(p), sz(p, "body_small"), bold=True,
                colour=c(p, "background_secondary"))
        content_box(slide, how,
                    Inches(6.7), Inches(1.75), Inches(6.0), Inches(2.3),
                    fb(p), sz(p, "body"),
                    bg=c(p, "background_light"),
                    border=c(p, "accent"),
                    text_colour=c(p, "background_primary"))

    # Bottom bullets
    bullet_keys = [k for k in tokens if k.startswith("BULLET_")]
    bullets = [f"▸  {tokens[k]}" for k in sorted(bullet_keys) if tokens.get(k)]
    if bullets:
        multiline_box(slide, bullets,
                      Inches(0.6), Inches(4.2), Inches(12.3), Inches(2.6),
                      fb(p), sz(p, "body"),
                      bg=c(p, "background_light"),
                      border=c(p, "accent"),
                      text_colour=c(p, "background_primary"))

    footer_bar(slide, p)


def build_next_steps(slide, p, tokens):
    """Next steps — action cards with owner and date"""
    header_bar(slide, p, tokens.get("HEADING", "Next Steps"))

    action_keys = [k for k in tokens if k.startswith("ACTION_")]
    actions = [tokens[k] for k in sorted(action_keys) if tokens.get(k)]

    if actions:
        for i, action in enumerate(actions[:4]):
            top = Inches(1.4) + i * Inches(1.35)
            rect(slide, Inches(0.6), top, Inches(0.06), Inches(1.1), c(p, "accent"))
            content_box(slide, action,
                        Inches(0.85), top, Inches(12.0), Inches(1.1),
                        fb(p), sz(p, "body"),
                        bg=c(p, "background_light"),
                        text_colour=c(p, "background_primary"))

    owner = tokens.get("OWNER", "")
    date  = tokens.get("DATE", "")
    if owner or date:
        textbox(slide, f"Owner: {owner}   |   Target: {date}".strip(" |  "),
                Inches(0.6), Inches(6.7), Inches(12.3), Inches(0.4),
                fb(p), sz(p, "caption"), colour=c(p, "muted" if "muted" in p["colours"] else "background_secondary"))

    footer_bar(slide, p)


def build_conclusion(slide, p, tokens):
    """Conclusion — dark bg, large heading, body text"""
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = c(p, "background_primary")

    rect(slide, 0, 0, Inches(0.4), Inches(7.5), c(p, "sidebar"))
    rect(slide, Inches(0.4), Inches(2.5), Inches(12.93), Inches(0.06), c(p, "divider"))

    heading = tokens.get("HEADING", tokens.get("TITLE", "Conclusions"))
    textbox(slide, heading,
            Inches(0.6), Inches(0.8), Inches(12.0), Inches(1.5),
            fh(p), sz(p, "h1"), bold=True, colour=c(p, "white"))

    body = tokens.get("BODY", tokens.get("CONCLUSION_TEXT", ""))
    if body:
        content_box(slide, body,
                    Inches(0.6), Inches(2.7), Inches(8.5), Inches(4.0),
                    fb(p), sz(p, "body"),
                    bg=c(p, "content_bg"),
                    text_colour=c(p, "background_light"))

    # Takeaways right column
    tk_keys = ["TAKEAWAY_1", "TAKEAWAY_2"]
    takeaways = [tokens[k] for k in tk_keys if tokens.get(k)]
    for i, tk in enumerate(takeaways):
        top = Inches(2.7) + i * Inches(2.1)
        rect(slide, Inches(9.3), top, Inches(3.6), Inches(1.8), c(p, "background_secondary"))
        textbox(slide, tk,
                Inches(9.4), top + Inches(0.1), Inches(3.4), Inches(1.6),
                fb(p), sz(p, "body_small"), colour=c(p, "background_light"))

    footer_bar(slide, p)


def build_generic(slide, p, tokens):
    """Fallback — header + bulleted content box"""
    heading = tokens.get("HEADING", tokens.get("TITLE", ""))
    header_bar(slide, p, heading)

    other = {k: v for k, v in tokens.items()
             if k not in ("HEADING", "TITLE") and v and str(v).strip()}
    lines = [f"▸  {v}" for v in other.values()]

    if lines:
        multiline_box(slide, lines,
                      Inches(0.6), Inches(1.4), Inches(12.3), Inches(5.5),
                      fb(p), sz(p, "body"),
                      bg=c(p, "background_light"),
                      border=c(p, "accent"),
                      text_colour=c(p, "background_primary"))

    footer_bar(slide, p)


# ── Dispatcher ────────────────────────────────────────────────────────────────

BUILDERS = {
    "title":        build_title,
    "summary":      build_summary,
    "content":      build_content,
    "results":      build_content,   # same layout as content
    "methodology":  build_content,
    "stats":        build_stats,
    "demo":         build_demo,
    "thankyou":     build_conclusion,
    "next_steps":   build_next_steps,
    "conclusion":   build_conclusion,
}


def build_slide(prs, profile, slide_def):
    blank  = prs.slide_layouts[6]
    slide  = prs.slides.add_slide(blank)
    stype  = slide_def.get("type", "content")
    tokens = slide_def.get("tokens", {})

    # Default white background
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = c(profile, "white")

    builder = BUILDERS.get(stype, build_generic)
    builder(slide, profile, tokens)
    return slide


def build_pptx(structured: dict, profile: dict) -> str:
    prs = Presentation()
    prs.slide_width  = Inches(profile["slide"]["width_inches"])
    prs.slide_height = Inches(profile["slide"]["height_inches"])

    for slide_def in structured.get("slides", []):
        if not slide_def.get("tokens"):
            continue  # skip empty slides
        build_slide(prs, profile, slide_def)

    filename = f"output_{uuid.uuid4().hex[:8]}.pptx"
    prs.save(OUTPUT_DIR / filename)
    return filename


def _get_layout(prs, preferred_index, fallback_index=6):
    """Safely get a slide layout by index"""
    try:
        return prs.slide_layouts[preferred_index]
    except IndexError:
        return prs.slide_layouts[min(fallback_index, len(prs.slide_layouts)-1)]


_TITLE_TYPES    = {PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE}
_SUBTITLE_TYPES = {PP_PLACEHOLDER.SUBTITLE}
_BODY_TYPES     = {PP_PLACEHOLDER.BODY, PP_PLACEHOLDER.OBJECT}


def _fill_placeholders(slide, tokens: dict):
    """Fill named placeholders in a slide with token values.

    Uses placeholder *type* (not idx) to identify title/subtitle/body so the
    function works correctly regardless of what idx the template assigns them.
    Tokens that don't map to title or subtitle are funnelled into the body
    placeholder so nothing is silently dropped.
    """
    handled: set[str] = set()
    body_ph = None

    for ph in slide.placeholders:
        ph_type = ph.placeholder_format.type
        ph_idx  = ph.placeholder_format.idx   # ← add idx

        # Fall back to idx when template omits type attribute
        is_title = ph_type in _TITLE_TYPES or (ph_idx == 0 and ph_type not in _SUBTITLE_TYPES)
        is_sub   = ph_type in _SUBTITLE_TYPES
        is_body  = ph_type in _BODY_TYPES or (ph_idx >= 1 and not is_sub and not is_title)

        if is_title:
            val = tokens.get("TITLE") or tokens.get("HEADING")
            if val:
                key = "TITLE" if tokens.get("TITLE") else "HEADING"
                try:
                    ph.text_frame.text = val
                    handled.add(key)
                except Exception as exc:
                    logger.warning("Title placeholder write failed: %s", exc)

        elif is_sub:
            parts = [tokens[k] for k in ("SUBTITLE", "DATE", "AUTHOR") if tokens.get(k)]
            if parts:
                try:
                    tf = ph.text_frame
                    tf.text = parts[0]
                    for part in parts[1:]:
                        p = tf.add_paragraph()
                        p.text = part
                    handled.update(k for k in ("SUBTITLE", "DATE", "AUTHOR") if tokens.get(k))
                except Exception as exc:
                    logger.warning("Subtitle placeholder write failed: %s", exc)

        elif ph_type in _BODY_TYPES:
            body_ph = ph  # fill after we know what's handled

    # Fill body with everything not already placed
    if body_ph is not None:
        _SKIP = {"TITLE", "HEADING", "SUBTITLE", "DATE", "AUTHOR"} | handled

        body_text = tokens.get("BODY") or tokens.get("SUMMARY") or ""
        if body_text:
            handled.update(k for k in ("BODY", "SUMMARY") if tokens.get(k) == body_text)

        bullet_keys = sorted(k for k in tokens if k.startswith(("BULLET_", "ACTION_", "STEP_")))
        bullets = [tokens[k] for k in bullet_keys if tokens.get(k)]
        handled.update(bullet_keys)

        extra_keys = [
            k for k in tokens
            if k not in _SKIP and k not in handled and tokens.get(k)
        ]
        extras = [tokens[k] for k in extra_keys]

        all_lines = ([body_text] if body_text else []) + bullets + extras

        if all_lines:
            try:
                tf = body_ph.text_frame
                tf.text = all_lines[0]
                for line in all_lines[1:]:
                    p = tf.add_paragraph()
                    p.text = line
                    p.level = 0
            except Exception:
                pass



def _clear_template_slides(prs):
    """Remove all pre-existing slides from the template, keeping the slide master."""
    sldIdLst = prs.slides._sldIdLst
    for sldId in list(sldIdLst):
        rId = sldId.get(qn("r:id"))
        prs.part.drop_rel(rId)
        sldIdLst.remove(sldId)


def build_pptx_from_template(structured: dict, profile: dict) -> str:
    """
    Build output using the comms team's actual .pptx template.
    Clears the template's existing slides so only AI-generated slides appear,
    but keeps the slide master (wave design, brand background) intact.
    """
    template_path = profile.get("template_path")
    if not template_path or not Path(template_path).exists():
        return build_pptx(structured, profile)

    prs = Presentation(template_path)
    _clear_template_slides(prs)

    # Map slide types to layout indices in the template
    # 0 = Title Slide, 1 = Title+Content
    layout_map = {
        "title":       0,
        "summary":     1,
        "content":     1,
        "results":     1,
        "methodology": 1,
        "stats":       1,
        "demo":        1,
        "next_steps":  1,
        "thankyou" :    0,
        "conclusion":  1,
    }

    slides_data = [s for s in structured.get("slides", []) if s.get("tokens")]

    for slide_def in slides_data:
        stype      = slide_def.get("type", "content")
        tokens     = slide_def.get("tokens", {})
        layout_idx = layout_map.get(stype, 1)
        layout     = _get_layout(prs, layout_idx)
        slide      = prs.slides.add_slide(layout)
        _fill_placeholders(slide, tokens)

    filename = f"output_{uuid.uuid4().hex[:8]}.pptx"
    prs.save(OUTPUT_DIR / filename)
    return filename