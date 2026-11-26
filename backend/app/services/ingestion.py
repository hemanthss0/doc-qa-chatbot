import os
import uuid
import json
from pathlib import Path
from typing import List, Tuple

import pdfplumber
from docx import Document as DocxDocument
from langchain.text_splitter import RecursiveCharacterTextSplitter
import chromadb
from chromadb.config import Settings as ChromaSettings
import google.generativeai as genai

from app.config import settings

# ── Gemini embedding setup ────────────────────────────────────────────────────
genai.configure(api_key=settings.GEMINI_API_KEY)

# ── ChromaDB client (persistent) ──────────────────────────────────────────────
chroma_client = chromadb.PersistentClient(path=settings.CHROMA_PERSIST_DIR)
collection = chroma_client.get_or_create_collection(
    name="documents",
    metadata={"hnsw:space": "cosine"},
)

# ── Metadata store (simple JSON file per session) ────────────────────────────
META_FILE = Path(settings.CHROMA_PERSIST_DIR) / "doc_meta.json"

def _load_meta() -> dict:
    if META_FILE.exists():
        return json.loads(META_FILE.read_text())
    return {}

def _save_meta(meta: dict):
    META_FILE.parent.mkdir(parents=True, exist_ok=True)
    META_FILE.write_text(json.dumps(meta, indent=2))


# ── Text extraction ───────────────────────────────────────────────────────────
def _extract_text(file_path: str) -> List[Tuple[str, int]]:
    """Returns list of (text, page_number) tuples."""
    ext = Path(file_path).suffix.lower()

    if ext == ".pdf":
        pages = []
        with pdfplumber.open(file_path) as pdf:
            for i, page in enumerate(pdf.pages, start=1):
                text = page.extract_text() or ""
                if text.strip():
                    pages.append((text, i))
        return pages

    elif ext in (".docx", ".doc"):
        doc = DocxDocument(file_path)
        full_text = "\n".join(p.text for p in doc.paragraphs if p.text.strip())
        return [(full_text, 1)]

    elif ext == ".txt":
        text = Path(file_path).read_text(encoding="utf-8", errors="ignore")
        return [(text, 1)]

    else:
        raise ValueError(f"Unsupported file type: {ext}")


# ── Embedding ─────────────────────────────────────────────────────────────────
def _embed_texts(texts: List[str]) -> List[List[float]]:
    embeddings = []
    for text in texts:
        result = genai.embed_content(
            model=settings.EMBEDDING_MODEL,
            content=text,
            task_type="retrieval_document",
        )
        embeddings.append(result["embedding"])
    return embeddings


# ── Main ingest function ──────────────────────────────────────────────────────
def ingest_document(file_path: str, filename: str) -> dict:
    doc_id = str(uuid.uuid4())

    # 1. Extract text
    pages = _extract_text(file_path)
    full_texts = [t for t, _ in pages]
    full_text = "\n\n".join(full_texts)

    # 2. Chunk
    splitter = RecursiveCharacterTextSplitter(
        chunk_size=settings.CHUNK_SIZE,
        chunk_overlap=settings.CHUNK_OVERLAP,
    )
    chunks = splitter.split_text(full_text)

    if not chunks:
        raise ValueError("No text could be extracted from the document.")

    # 3. Embed
    embeddings = _embed_texts(chunks)

    # 4. Store in ChromaDB
    ids = [f"{doc_id}_{i}" for i in range(len(chunks))]
    metadatas = [{"doc_id": doc_id, "filename": filename, "chunk_index": i} for i in range(len(chunks))]
    collection.add(
        ids=ids,
        embeddings=embeddings,
        documents=chunks,
        metadatas=metadatas,
    )

    # 5. Save metadata
    meta = _load_meta()
    meta[doc_id] = {"filename": filename, "num_chunks": len(chunks), "file_path": file_path}
    _save_meta(meta)

    return {"doc_id": doc_id, "filename": filename, "num_chunks": len(chunks)}


def list_documents() -> List[dict]:
    meta = _load_meta()
    return [{"doc_id": k, **v} for k, v in meta.items()]


def delete_document(doc_id: str) -> bool:
    meta = _load_meta()
    if doc_id not in meta:
        return False

    # Remove all chunks from ChromaDB
    results = collection.get(where={"doc_id": doc_id})
    if results["ids"]:
        collection.delete(ids=results["ids"])

    # Remove uploaded file
    file_path = meta[doc_id].get("file_path", "")
    if file_path and Path(file_path).exists():
        Path(file_path).unlink()

    del meta[doc_id]
    _save_meta(meta)
    return True
