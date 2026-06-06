"""
main.py
OceanForge Comms Tool — FastAPI entry point
"""
import logging
from pathlib import Path
from contextlib import asynccontextmanager
from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
)

from api.generate import router as generate_router
from api.admin    import router as admin_router
from api.download import router as download_router
from utils.brand_extractor import extract_brand
from utils.config_loader import get_brand_profiles, save_brand_profile

TEMPLATES_DIR = Path(__file__).parent / "templates"


def seed_templates():
    """
    On startup, scan templates/ for .pptx files.
    Auto-extract brand for any not already in brand_profile.yml.
    Template name = filename without extension.
    """
    if not TEMPLATES_DIR.exists():
        return

    existing = get_brand_profiles()

    for pptx_path in TEMPLATES_DIR.glob("*.pptx"):
        name = pptx_path.stem
        if name in existing:
            print(f"✅ Template already loaded: {name}")
            continue
        try:
            profile = extract_brand(pptx_path.read_bytes(), name)
            profile["org_name"] = "Our Organisation"
            profile["template_path"] = str(pptx_path)
            save_brand_profile(name, profile)
            print(f"✅ Auto-seeded template: {name}")
        except Exception as e:
            print(f"⚠️  Could not load {pptx_path.name}: {e}")


@asynccontextmanager
async def lifespan(app: FastAPI):
    seed_templates()
    yield


app = FastAPI(
    title="OceanForge Comms Tool",
    version="2.0.0",
    description="AI-powered branded content generator",
    lifespan=lifespan,
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)

app.include_router(generate_router, prefix="/api")
app.include_router(admin_router,    prefix="/api")
app.include_router(download_router, prefix="/api")


@app.get("/health")
def health():
    return {"status": "ok", "version": "2.0.0"}