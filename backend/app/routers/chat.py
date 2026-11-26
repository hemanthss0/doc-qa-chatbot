from fastapi import APIRouter, HTTPException
from app.models.schemas import ChatRequest, ChatResponse
from app.services.retrieval import retrieve_chunks
from app.services.llm import generate_answer

router = APIRouter(prefix="/api/chat", tags=["chat"])


@router.post("/", response_model=ChatResponse)
def chat(request: ChatRequest):
    if not request.question.strip():
        raise HTTPException(status_code=400, detail="Question cannot be empty.")

    chunks = retrieve_chunks(request.question, doc_ids=request.doc_ids)
    answer = generate_answer(request.question, chunks)

    return ChatResponse(answer=answer, sources=chunks)
