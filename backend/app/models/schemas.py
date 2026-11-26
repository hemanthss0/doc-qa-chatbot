from pydantic import BaseModel
from typing import List, Optional

class DocumentInfo(BaseModel):
    doc_id: str
    filename: str
    num_chunks: int

class ChatRequest(BaseModel):
    question: str
    doc_ids: Optional[List[str]] = None   # None = search across ALL docs

class SourceChunk(BaseModel):
    doc_id: str
    filename: str
    chunk_text: str
    page: Optional[int] = None

class ChatResponse(BaseModel):
    answer: str
    sources: List[SourceChunk]

class DeleteResponse(BaseModel):
    message: str
    doc_id: str
