import os
from pathlib import Path
from fastapi import APIRouter, UploadFile, File, HTTPException
from typing import List

from app.config import settings
from app.services.ingestion import ingest_document, list_documents, delete_document
from app.models.schemas import DocumentInfo, DeleteResponse

router = APIRouter(prefix="/api/documents", tags=["documents"])

ALLOWED_EXTENSIONS = {".pdf", ".docx", ".doc", ".txt"}


@router.post("/upload", response_model=DocumentInfo)
async def upload_document(file: UploadFile = File(...)):
    ext = Path(file.filename).suffix.lower()
    if ext not in ALLOWED_EXTENSIONS:
        raise HTTPException(
            status_code=400,
            detail=f"Unsupported file type '{ext}'. Allowed: {', '.join(ALLOWED_EXTENSIONS)}",
        )

    upload_dir = Path(settings.UPLOAD_DIR)
    upload_dir.mkdir(parents=True, exist_ok=True)
    file_path = upload_dir / file.filename

    with open(file_path, "wb") as f:
        content = await file.read()
        f.write(content)

    try:
        result = ingest_document(str(file_path), file.filename)
    except Exception as e:
        file_path.unlink(missing_ok=True)
        raise HTTPException(status_code=500, detail=f"Ingestion failed: {str(e)}")

    return DocumentInfo(**result)


@router.get("/", response_model=List[DocumentInfo])
def get_documents():
    return list_documents()


@router.delete("/{doc_id}", response_model=DeleteResponse)
def remove_document(doc_id: str):
    success = delete_document(doc_id)
    if not success:
        raise HTTPException(status_code=404, detail="Document not found.")
    return DeleteResponse(message="Document deleted successfully.", doc_id=doc_id)
