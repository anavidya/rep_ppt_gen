"""
utils/brand_extractor.py
Reads a comms team's .pptx and extracts brand profile automatically.
Colours, fonts, logo — no manual config needed.
"""
from pathlib import Path
from collections import Counter
import io
import yaml
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE_TYPE

ASSETS_DIR = Path(__file__).parent.parent / "assets"
ASSETS_DIR.mkdir(exist_ok=True)


def rgb_to_hex(rgb: RGBColor) -> str:
    return f"#{rgb.r:02x}{rgb.g:02x}{rgb.b:02x}"


def hex_to_rgb(hex_str: str) -> RGBColor:
    h = hex_str.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))


def _extract_theme_colours(prs: Presentation) -> dict:
    colours = {}
    try:
        from pptx.oxml.ns import qn
        clr_scheme = prs.slide_master.element.find(".//" + qn("a:clrScheme"))
        if clr_scheme is not None:
            for child in clr_scheme:
                tag = child.tag.split("}")[-1]
                srgb    = child.find(qn("a:srgbClr"))
                sys_clr = child.find(qn("a:sysClr"))
                if srgb is not None:
                    colours[tag] = "#" + srgb.get("val", "000000")
                elif sys_clr is not None:
                    colours[tag] = "#" + sys_clr.get("lastClr", "000000")
    except Exception:
        pass
    return colours


def _extract_fonts(prs: Presentation) -> tuple[str, str]:
    """Returns (heading_font, body_font)"""
    all_fonts = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        if run.font.name:
                            all_fonts.append(run.font.name)

    # Try slide master theme fonts first
    heading_font = body_font = None
    try:
        from pptx.oxml.ns import qn
        font_scheme = prs.slide_master.element.find(".//" + qn("a:fontScheme"))
        if font_scheme is not None:
            for role, attr in [("major", "heading"), ("minor", "body")]:
                el = font_scheme.find(f".//" + qn(f"a:{role}Font"))
                if el is not None:
                    latin = el.find(qn("a:latin"))
                    if latin is not None and latin.get("typeface"):
                        if attr == "heading":
                            heading_font = latin.get("typeface")
                        else:
                            body_font = latin.get("typeface")
    except Exception:
        pass

    # Fall back to most common fonts in slides
    counter = Counter(all_fonts)
    common = [f for f, _ in counter.most_common(3) if f]
    if not heading_font:
        heading_font = common[0] if common else "Calibri"
    if not body_font:
        body_font = common[1] if len(common) > 1 else heading_font

    return heading_font, body_font


def _extract_sizes(prs: Presentation) -> dict:
    all_sizes = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if shape.has_text_frame:
                for para in shape.text_frame.paragraphs:
                    for run in para.runs:
                        if run.font.size:
                            all_sizes.append(run.font.size)

    distinct = sorted(set(all_sizes), reverse=True)

    def pt(idx, default):
        if idx < len(distinct):
            return int(distinct[idx] / 12700)
        return default

    return {
        "h1":         pt(0, 32),
        "h2":         pt(1, 28),
        "h3":         pt(2, 18),
        "body":       pt(3, 14),
        "body_small": pt(4, 12),
        "stat":       42,
        "stat_label": 12,
        "caption":    11,
        "footer":     9,
        "watermark":  9,
    }


def _extract_logo(prs: Presentation, template_name: str) -> str | None:
    try:
        for shape in prs.slides[0].shapes:
            if shape.shape_type == MSO_SHAPE_TYPE.PICTURE:
                image = shape.image
                ext = image.ext or "png"
                safe_name = template_name.replace(" ", "_").lower()
                logo_path = ASSETS_DIR / f"logo_{safe_name}.{ext}"
                logo_path.write_bytes(image.blob)
                return str(logo_path)
    except Exception:
        pass
    return None


def _map_colour_roles(theme: dict, bg_colours: list) -> dict:
    return {
        "background_primary":   theme.get("dk1") or (bg_colours[0] if bg_colours else "#0a2342"),
        "background_secondary": theme.get("accent2") or theme.get("dk2") or "#1a6b8a",
        "background_light":     theme.get("lt1") or "#f5f5f5",
        "accent":               theme.get("accent1") or "#00c4b4",
        "content_bg":           theme.get("dk2") or "#0d2d52",
        "white":                "#ffffff",
        "header_bar":           theme.get("dk1") or "#0a2342",
        "footer_bar":           theme.get("accent2") or "#1a6b8a",
        "sidebar":              theme.get("accent1") or "#00c4b4",
        "divider":              theme.get("accent1") or "#00c4b4",
    }


def extract_brand(pptx_bytes: bytes, template_name: str) -> dict:
    """Extract brand profile from a .pptx file"""
    prs = Presentation(io.BytesIO(pptx_bytes))

    theme_colours = _extract_theme_colours(prs)
    bg_colours = []
    for slide in prs.slides:
        try:
            fill = slide.background.fill
            if fill.type is not None:
                bg_colours.append(rgb_to_hex(fill.fore_color.rgb))
        except Exception:
            pass

    heading_font, body_font = _extract_fonts(prs)

    return {
        "name":      template_name,
        "colours":   _map_colour_roles(theme_colours, bg_colours),
        "fonts":     {"heading": heading_font, "body": body_font},
        "sizes":     _extract_sizes(prs),
        "slide":     {
            "width_inches":  round(prs.slide_width  / 914400, 2),
            "height_inches": round(prs.slide_height / 914400, 2),
        },
        "logo_path": _extract_logo(prs, template_name),
    }
