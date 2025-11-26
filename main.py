# main.py

import os
import io
import re
from typing import Optional, Any, Dict

import httpx
from fastapi import FastAPI, Request, HTTPException
from pydantic import BaseModel

API_KEY = os.getenv("API_KEY", "")  # your Action API key

app = FastAPI(title="OneDrive Document Reader")

# ==========
# Models
# ==========

class AnalyzeDocumentRequest(BaseModel):
    downloadUrl: Optional[str] = None
    itemId: Optional[str] = None  # optional, for future use if you want to call Graph directly
    userQuery: Optional[str] = None  # e.g. "summarize", "extract key points"


class AnalyzeDocumentResponse(BaseModel):
    text: str
    summary: Optional[str] = ""
    metadata: Dict[str, Any] = {}


# ==========
# Helpers
# ==========

@app.get("/health")
def health():
    return {"ok": True}


def _check_api_key(req: Request):
    auth = req.headers.get("authorization") or ""
    expected = f"Bearer {API_KEY}"
    if not API_KEY:
        # If you forgot to set API_KEY in Render, fail loudly.
        raise HTTPException(status_code=500, detail="Server API_KEY not configured")
    if auth.strip() != expected:
        raise HTTPException(status_code=403, detail="Forbidden")


def _guess_filename_from_headers(headers: Dict[str, str]) -> Optional[str]:
    """
    Try to extract filename from Content-Disposition header if present.
    """
    cd = headers.get("content-disposition") or headers.get("Content-Disposition")
    if not cd:
        return None
    # crude parse: look for filename="..."
    m = re.search(r'filename\*?=(?:UTF-8\'\')?"?([^";]+)"?', cd)
    if m:
        return m.group(1)
    return None


def _guess_extension(filename: Optional[str]) -> str:
    if not filename:
        return ""
    filename = filename.lower()
    if "." in filename:
        return filename.split(".")[-1]
    return ""


def _extract_text_pdf(file_bytes: bytes) -> str:
    """
    Try multiple PDF libraries; you can pick one and remove the other
    if you prefer.
    """
    # Try pdfplumber first
    try:
        import pdfplumber  # type: ignore

        text_parts = []
        with pdfplumber.open(io.BytesIO(file_bytes)) as pdf:
            for page in pdf.pages:
                text_parts.append(page.extract_text() or "")
        return "\n".join(text_parts).strip()
    except ImportError:
        pass
    except Exception as e:
        # pdfplumber present but failed; fallback to PyPDF2
        pass

    # Fallback to PyPDF2 if available
    try:
        from PyPDF2 import PdfReader  # type: ignore

        text_parts = []
        reader = PdfReader(io.BytesIO(file_bytes))
        for page in reader.pages:
            text_parts.append(page.extract_text() or "")
        return "\n".join(text_parts).strip()
    except ImportError:
        raise HTTPException(
            status_code=500,
            detail="No PDF text extraction library installed. "
                   "Install 'pdfplumber' or 'PyPDF2' in the backend."
        )
    except Exception as e:
        raise HTTPException(
            status_code=500,
            detail=f"PDF extraction failed: {e}"
        )


def _extract_text_docx(file_bytes: bytes) -> str:
    try:
        import docx  # python-docx  # type: ignore
    except ImportError:
        raise HTTPException(
            status_code=500,
            detail="DOCX extraction requires 'python-docx' to be installed."
        )

    doc = docx.Document(io.BytesIO(file_bytes))
    return "\n".join(p.text for p in doc.paragraphs).strip()


def _extract_text_pptx(file_bytes: bytes) -> str:
    try:
        from pptx import Presentation  # python-pptx  # type: ignore
    except ImportError:
        raise HTTPException(
            status_code=500,
            detail="PPTX extraction requires 'python-pptx' to be installed."
        )

    prs = Presentation(io.BytesIO(file_bytes))
    texts = []
    for slide in prs.slides:
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                texts.append(shape.text)
    return "\n".join(texts).strip()


def _extract_text_generic(file_bytes: bytes, content_type: str) -> str:
    """
    Fallback for text-like content.
    """
    # If the content type is text/*, assume UTF-8 text
    if content_type.startswith("text/"):
        try:
            return file_bytes.decode("utf-8", errors="replace").strip()
        except Exception:
            pass

    # Last-resort attempt: decode as UTF-8 anyway
    try:
        return file_bytes.decode("utf-8", errors="replace").strip()
    except Exception:
        return ""


def _extract_text_from_bytes(
    file_bytes: bytes,
    content_type: str,
    filename: Optional[str]
) -> (str, Dict[str, Any]):
    """
    Decide which extractor to use based on filename extension and/or content type.
    Returns (text, metadata).
    """
    ext = _guess_extension(filename)
    metadata: Dict[str, Any] = {
        "contentType": content_type,
        "filename": filename or "",
        "extension": ext,
    }

    # Normalize extension
    ext = ext.lower()

    if ext == "pdf" or "pdf" in content_type.lower():
        text = _extract_text_pdf(file_bytes)
    elif ext == "docx":
        text = _extract_text_docx(file_bytes)
    elif ext == "pptx":
        text = _extract_text_pptx(file_bytes)
    elif ext in ("txt", "csv", "md", "log") or content_type.startswith("text/"):
        text = _extract_text_generic(file_bytes, content_type)
    else:
        # Unknown type, try generic text decode
        text = _extract_text_generic(file_bytes, content_type)

    metadata["textLength"] = len(text)
    return text, metadata


def _make_naive_summary(text: str, max_chars: int = 600) -> str:
    """
    Optional: a simple naive summary. You can remove this and let
    the GPT do all summarization if you prefer.
    """
    if not text:
        return ""
    if len(text) <= max_chars:
        return text
    return text[:max_chars].rsplit("\n", 1)[0] + "\n..."


# ==========
# Main endpoint
# ==========

@app.post("/analyze-onedrive-document", response_model=AnalyzeDocumentResponse)
async def analyze_onedrive_document(payload: AnalyzeDocumentRequest, req: Request):
    """
    Main endpoint the GPT will call.

    Expected usage:
    - GPT gets @microsoft.graph.downloadUrl from the DriveItem.
    - GPT calls this endpoint with:
        {
          "downloadUrl": "<that url>",
          "userQuery": "Summarize this document for me"
        }
    """
    _check_api_key(req)

    if not payload.downloadUrl and not payload.itemId:
        raise HTTPException(
            status_code=400,
            detail="You must provide either 'downloadUrl' or 'itemId'. "
                   "For GPT use, 'downloadUrl' is recommended."
        )

    # For now, we support only downloadUrl directly.
    # If you want to support itemId, add Graph calls here.
    if not payload.downloadUrl:
        raise HTTPException(
            status_code=501,
            detail="Support for 'itemId' is not implemented in this backend. "
                   "Please provide 'downloadUrl'."
        )

    # 1) Fetch file bytes from OneDrive pre-authenticated URL
    async with httpx.AsyncClient(timeout=120) as client:
        resp = await client.get(payload.downloadUrl)
        if resp.status_code != 200:
            raise HTTPException(
                status_code=404,
                detail=f"Failed to fetch file from OneDrive (status {resp.status_code})"
            )
        file_bytes = resp.content
        content_type = resp.headers.get("content-type", "application/octet-stream")
        filename = _guess_filename_from_headers(resp.headers)

    # 2) Extract text
    text, metadata = _extract_text_from_bytes(file_bytes, content_type, filename)

    # 3) Optional: naive summary (or leave empty and let GPT do it)
    summary = _make_naive_summary(text)

    # You can optionally use payload.userQuery in the future (e.g., different processing paths)
    # For now, we just ignore it and return raw text + naive summary.

    return AnalyzeDocumentResponse(
        text=text,
        summary=summary,
        metadata=metadata,
    )
