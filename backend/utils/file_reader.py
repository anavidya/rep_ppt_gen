"""
utils/file_reader.py
Extracts text content from uploaded files.
Supports .txt .md .docx .pdf
"""
from pathlib import Path
import io


def extract_text(file_bytes: bytes, filename: str) -> str:
    """Extract plain text from uploaded file bytes"""
    suffix = Path(filename).suffix.lower()

    if suffix in (".txt", ".md"):
        return file_bytes.decode("utf-8", errors="ignore").strip()

    if suffix == ".docx":
        return _read_docx(file_bytes)

    if suffix == ".pdf":
        return _read_pdf(file_bytes)

    raise ValueError(f"Unsupported file type: {suffix}. "
                     f"Supported types: .txt, .md, .docx, .pdf")


def _read_docx(file_bytes: bytes) -> str:
    try:
        from docx import Document
        doc = Document(io.BytesIO(file_bytes))
        return "\n".join(
            p.text for p in doc.paragraphs if p.text.strip()
        )
    except ImportError:
        raise ImportError("python-docx is required to read .docx files")


def _read_pdf(file_bytes: bytes) -> str:
    try:
        from pypdf import PdfReader
        reader = PdfReader(io.BytesIO(file_bytes))
        return "\n".join(
            page.extract_text() for page in reader.pages
            if page.extract_text()
        )
    except ImportError:
        raise ImportError("pypdf is required to read .pdf files")
