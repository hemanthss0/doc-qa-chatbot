from typing import List
import google.generativeai as genai
import logging

from app.config import settings
from app.models.schemas import SourceChunk

logger = logging.getLogger(__name__)

genai.configure(api_key=settings.GEMINI_API_KEY)

PROMPT_TEMPLATE = """You are a helpful assistant that answers questions based strictly on the provided document context.

Rules:
- Answer ONLY from the context below.
- If the answer is not in the context, say: "I couldn't find the answer in the uploaded documents."
- Be concise and accurate.
- Cite which document the info came from when possible.

Context from documents:
{context}

Question: {question}

Answer:"""

# Fallback sequence in case primary model hits rate limit / quota
MODEL_CASCADE = [
    settings.LLM_MODEL,
    "gemini-3.5-flash-lite",
    "gemini-3.1-flash-lite",
    "gemini-flash-lite-latest",
]


def build_context(chunks: List[SourceChunk]) -> str:
    parts = []
    for i, chunk in enumerate(chunks, 1):
        parts.append(f"[{i}] From '{chunk.filename}':\n{chunk.chunk_text}")
    return "\n\n".join(parts)


def generate_answer(question: str, chunks: List[SourceChunk]) -> str:
    if not chunks:
        return "I couldn't find any relevant content in the uploaded documents."

    context = build_context(chunks)
    prompt = PROMPT_TEMPLATE.format(context=context, question=question)

    last_error = None
    # Deduplicate while preserving order
    models_to_try = []
    for m in MODEL_CASCADE:
        if m and m not in models_to_try:
            models_to_try.append(m)

    for model_name in models_to_try:
        try:
            logger.info(f"Attempting generation with model: {model_name}")
            model = genai.GenerativeModel(model_name)
            # 15s timeout prevents UI from hanging indefinitely
            response = model.generate_content(prompt, request_options={"timeout": 15})
            if response and response.text:
                return response.text.strip()
        except Exception as e:
            logger.warning(f"Model {model_name} failed: {type(e).__name__} - {e}")
            last_error = e
            continue

    # If all models in the cascade failed
    error_msg = str(last_error) if last_error else "Unknown error"
    if "RESOURCE_EXHAUSTED" in error_msg or "429" in error_msg:
        return "⚠️ Google Gemini Free Tier rate limit reached. Please wait 30 seconds and try again, or check your API quota at aistudio.google.com."
    
    return f"⚠️ Unable to generate answer due to an AI service error: {error_msg}"
