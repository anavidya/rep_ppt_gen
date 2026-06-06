"""
api/generate.py
POST /api/generate — transforms content into a branded .pptx or .docx
"""
from pathlib import Path
from fastapi import APIRouter, UploadFile, File, Form, HTTPException
from fastapi.responses import JSONResponse

from ai_generator import generate
from utils.config_loader import (
    get_brand_profiles, get_output_type_by_id,
    get_layout_rules, get_slide_types
)
from utils.file_reader import extract_text
from utils.prompt_builder import build_system_prompt, build_user_message
from utils.ppt_builder import build_pptx_from_template as build_pptx
from utils.docx_builder import build_docx
from utils.infographic_builder import build_infographic

TEMPLATES_DIR = Path(__file__).parent.parent / "templates"

router = APIRouter()


@router.post("/generate")
async def generate_output(
    output_type:   str = Form(...),
    audience:      str = Form(...),
    n_slides:      int = Form(...),
    brand_name:    str = Form(...),
    content_text:  str = Form(default=""),
    file: UploadFile = File(default=None),
    guidelines:    str = Form(default=""),
):
    # ── Get content ───────────────────────────────────────────────────────────
    content = content_text.strip()
    if file and file.filename:
        try:
            content = extract_text(await file.read(), file.filename)
        except ValueError as e:
            raise HTTPException(400, str(e))

    if not content:
        raise HTTPException(400, "Please provide content — type it or upload a file.")

    if len(content) > 8000:
        content = content[:8000]

    # ── Resolve template / profile ────────────────────────────────────────────
    is_report      = output_type == "report"
    is_infographic = output_type == "infographic"
    is_docx        = is_report   # only report uses .docx

    if is_report:
        # Report: .docx template from templates/ folder
        template_path = TEMPLATES_DIR / f"{brand_name}.docx"
        if not template_path.exists():
            raise HTTPException(400, f"Report template '{brand_name}' not found.")
        org_name = "Our Organisation"
        profile  = None

    elif is_infographic:
        # Infographic: built-in ocean theme, no external template needed
        org_name      = "Our Organisation"
        profile       = None
        template_path = None

    else:
        # Presentation / Show & Tell: branded .pptx template
        profiles = get_brand_profiles()
        profile  = profiles.get(brand_name)
        if not profile:
            raise HTTPException(400, f"Brand profile '{brand_name}' not found. "
                                      "Upload a template via the admin page first.")
        org_name = profile.get("org_name", "Our Organisation")

    # ── Get output type config ────────────────────────────────────────────────
    output_type_config = get_output_type_by_id(output_type)
    if not output_type_config:
        raise HTTPException(400, f"Unknown output type: {output_type}")

    # Only clamp slide count for types that use it
    if not is_report and not is_infographic:
        slide_range = output_type_config.get("slide_range", {})
        n_slides    = max(slide_range.get("min", 1), min(n_slides, slide_range.get("max", 20)))

    audiences    = {a["id"]: a for a in output_type_config.get("audiences", [])}
    audience_obj = audiences.get(audience, {"name": audience, "description": audience})

    # ── Get available section/slide types ─────────────────────────────────────
    layout_rules = get_layout_rules(output_type)
    available = list(dict.fromkeys(
        [layout_rules.get("first", "title")]
        + layout_rules.get("always_include", [])
        + layout_rules.get("flexible", ["content"])
        + [layout_rules.get("last", "conclusion")]
    ))

    # ── Build prompt ──────────────────────────────────────────────────────────
    no_slide_count = is_report or is_infographic
    system_prompt = build_system_prompt(
        output_type_id=output_type,
        audience_id=audience,
        audience_description=audience_obj["description"],
        available_slide_types=available,
        brand_guidelines=guidelines,
        org_name=org_name,
        tone="professional" if audience == "stakeholder" else "clear and direct",
        **({} if no_slide_count else {"n_slides": n_slides}),
    )
    user_message = build_user_message(content)

    # ── Generate ──────────────────────────────────────────────────────────────
    try:
        structured = generate(system_prompt, user_message)
    except Exception as e:
        raise HTTPException(500, f"AI generation failed: {str(e)}")

    # ── Build file ────────────────────────────────────────────────────────────
    try:
        if is_infographic:
            filename = build_infographic(structured)
        elif is_docx:
            filename = build_docx(structured, str(template_path))
        else:
            filename = build_pptx(structured, profile)
    except Exception as e:
        raise HTTPException(500, f"File generation failed: {str(e)}")

    section_count = len(structured.get("slides", []))
    label = "Infographic" if is_infographic else ("Report" if is_report else "Presentation")
    return JSONResponse({
        "success":      True,
        "filename":     filename,
        "title":        structured.get("title", label),
        "slides":       section_count,
        "is_report":    is_report or is_infographic,
        "download_url": f"/api/download/{filename}",
    })
