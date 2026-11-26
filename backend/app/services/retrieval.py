from typing import List, Optional
import google.generativeai as genai

from app.config import settings
from app.services.ingestion import collection
from app.models.schemas import SourceChunk

genai.configure(api_key=settings.GEMINI_API_KEY)


def _embed_query(query: str) -> List[float]:
    result = genai.embed_content(
        model=settings.EMBEDDING_MODEL,
        content=query,
        task_type="retrieval_query",
    )
    return result["embedding"]


def retrieve_chunks(query: str, doc_ids: Optional[List[str]] = None) -> List[SourceChunk]:
    query_embedding = _embed_query(query)

    where_filter = None
    if doc_ids:
        if len(doc_ids) == 1:
            where_filter = {"doc_id": {"$eq": doc_ids[0]}}
        else:
            where_filter = {"doc_id": {"$in": doc_ids}}

    query_kwargs = dict(
        query_embeddings=[query_embedding],
        n_results=settings.TOP_K_RESULTS,
        include=["documents", "metadatas", "distances"],
    )
    if where_filter:
        query_kwargs["where"] = where_filter

    results = collection.query(**query_kwargs)

    chunks = []
    for doc, meta in zip(results["documents"][0], results["metadatas"][0]):
        chunks.append(
            SourceChunk(
                doc_id=meta.get("doc_id", ""),
                filename=meta.get("filename", ""),
                chunk_text=doc,
                page=meta.get("page"),
            )
        )
    return chunks
