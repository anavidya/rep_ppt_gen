"""
api/download.py
GET /api/download/{filename} — serve generated files
"""
from pathlib import Path
from fastapi import APIRouter, HTTPException
from fastapi.responses import FileResponse

router = APIRouter()

OUTPUT_DIR = Path(__file__).parent.parent / "outputs"


@router.get("/download/{filename}")
def download(filename: str):
    if ".." in filename or "/" in filename or "\\" in filename:
        raise HTTPException(400, "Invalid filename")

    path = OUTPUT_DIR / filename
    if not path.exists():
        raise HTTPException(404, "File not found")

    media_types = {
        ".pptx": "application/vnd.openxmlformats-officedocument.presentationml.presentation",
        ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    }
    media_type = media_types.get(path.suffix, "application/octet-stream")

    return FileResponse(path, media_type=media_type, filename=filename)
