# Document Q&A Chatbot (LLM + RAG)

> Ask questions across multiple documents. Powered by **Gemini** (LLM + Embeddings) and **ChromaDB** (vector store).

---

## 🗂️ Project Structure

```
doc-qa-chatbot/
├── backend/          # FastAPI + LangChain + Gemini + ChromaDB
└── frontend/         # React + TypeScript + Vite + Tailwind
```

---

## ⚡ Quick Start

### 1. Backend

```bash
cd backend

# Copy env file and add your Gemini API key
cp .env.example .env
# Edit .env → set GEMINI_API_KEY=your_key_here

# Create virtual environment
python -m venv venv
venv\Scripts\activate        # Windows
# source venv/bin/activate   # macOS/Linux

# Install dependencies
pip install -r requirements.txt

# Run the API
uvicorn app.main:app --reload --port 8000
```

API docs available at: http://localhost:8000/docs

### 2. Frontend

```bash
cd frontend

# Install dependencies
pnpm install   # or: npm install

# Start dev server
pnpm dev       # or: npm run dev
```

App runs at: http://localhost:5173

---

## 🔑 Get a Gemini API Key

1. Go to https://aistudio.google.com/app/apikey
2. Create an API key
3. Paste it in `backend/.env` as `GEMINI_API_KEY=...`

---

## 🚀 Features

- **Multi-document upload** — PDF, DOCX, TXT
- **Select specific docs** to search, or query all at once
- **Source citations** — see which chunk answered your question
- **ChromaDB** — persistent local vector store (data survives restarts)
- **Gemini Flash** — fast and cost-effective LLM

---

## 🌐 API Endpoints

| Method | Endpoint | Description |
|---|---|---|
| `POST` | `/api/documents/upload` | Upload & ingest a document |
| `GET` | `/api/documents/` | List all documents |
| `DELETE` | `/api/documents/{doc_id}` | Delete a document |
| `POST` | `/api/chat/` | Ask a question |
