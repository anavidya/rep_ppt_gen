"""
api/admin.py
Admin endpoints for comms team to upload branded templates.
"""
import requests as _requests
from pathlib import Path
from fastapi import APIRouter, UploadFile, File, Form, HTTPException
from fastapi.responses import JSONResponse

from utils.brand_extractor import extract_brand
from utils.config_loader import get_brand_profiles, save_brand_profile, get_output_types, get_app_config

router = APIRouter()

TEMPLATES_DIR = Path(__file__).parent.parent / "templates"
TEMPLATES_DIR.mkdir(exist_ok=True)


@router.post("/admin/upload-template")
async def upload_template(
    name:     str = Form(...),
    org_name: str = Form(default="Our Organisation"),
    file: UploadFile = File(...),
):
    """
    Comms team uploads their branded .pptx.
    File is saved to templates/ and its path stored in brand profile.
    Brand (colours, fonts) extracted automatically.
    """
    if not file.filename.lower().endswith(".pptx"):
        raise HTTPException(400, "Please upload a .pptx file")

    # Save the file to templates/ using a safe filename
    safe_name = name.replace(" ", "_").lower()
    template_path = TEMPLATES_DIR / f"{safe_name}.pptx"

    file_bytes = await file.read()
    template_path.write_bytes(file_bytes)

    try:
        profile = extract_brand(file_bytes, name)
        profile["org_name"]      = org_name
        profile["template_path"] = str(template_path)   # ← stored here
        save_brand_profile(name, profile)
    except Exception as e:
        raise HTTPException(500, f"Could not extract brand: {e}")

    return JSONResponse({
        "success":       True,
        "name":          name,
        "template_path": str(template_path),
        "fonts":         profile["fonts"],
        "colours":       profile["colours"],
        "logo_found":    profile["logo_path"] is not None,
    })


@router.get("/admin/templates")
def list_templates():
    """List all uploaded brand templates"""
    profiles = get_brand_profiles()
    return {
        "templates": [
            {
                "name":           name,
                "org_name":       p.get("org_name", ""),
                "fonts":          p["fonts"],
                "primary_colour": p["colours"].get("background_primary"),
                "accent_colour":  p["colours"].get("accent"),
            }
            for name, p in profiles.items()
        ]
    }


@router.get("/config")
def get_config():
    """Return output types and app config for frontend"""
    pptx_templates = [
        {**t, "doc_type": "pptx"}
        for t in list_templates()["templates"]
    ]
    docx_templates = [
        {"name": p.stem, "doc_type": "docx", "for": "report"}
        for p in TEMPLATES_DIR.glob("*report*.docx")
    ]
    return {
        "app":          get_app_config()["app"],
        "output_types": get_output_types()["output_types"],
        "templates":    pptx_templates + docx_templates,
    }


@router.get("/debug/config")
def debug_config():
    """Dump the active config so you can verify the container is reading the right YAMLs."""
    from utils.config_loader import get_slide_types, get_output_types
    config     = get_app_config()
    slide_cfg  = get_slide_types()
    output_cfg = get_output_types()
    profiles   = get_brand_profiles()
    return {
        "app":           config.get("app"),
        "ai":            config.get("ai"),
        "slide_types":   [t["id"] for t in slide_cfg.get("slide_types", [])],
        "layout_rules":  list(slide_cfg.get("layout_rules", {}).keys()),
        "output_types":  [t["id"] for t in output_cfg.get("output_types", [])],
        "brand_profiles": {
            name: {
                "template_path": p.get("template_path"),
                "template_exists": bool(p.get("template_path") and __import__("pathlib").Path(p["template_path"]).exists()),
            }
            for name, p in profiles.items()
        },
    }


@router.get("/debug/ollama")
def debug_ollama():
    """
    Ping Ollama with a minimal prompt and return the raw response.
    Use this to verify Ollama is reachable and the model is loaded.
    """
    config = get_app_config()
    ai = config["ai"]
    url = f"{ai['ollama_url']}/api/generate"

    try:
        resp = _requests.post(
            url,
            json={
                "model":  ai["ollama_model"],
                "prompt": 'Return this exact JSON: {"slides":[{"type":"title","tokens":{"TITLE":"Test","SUBTITLE":"OK"}}]}',
                "stream": False,
                "format": "json",
                "options": {"num_predict": 200, "temperature": 0},
            },
            timeout=60,
        )
        resp.raise_for_status()
        data = resp.json()
        raw  = data.get("response", "")
        return {
            "status":      "ok",
            "model":       ai["ollama_model"],
            "ollama_url":  url,
            "done_reason": data.get("done_reason"),
            "response_len": len(raw),
            "raw_response": raw,
        }
    except _requests.exceptions.ConnectionError as exc:
        return {"status": "error", "error": f"Cannot reach Ollama at {url}: {exc}"}
    except Exception as exc:
        return {"status": "error", "error": str(exc)}