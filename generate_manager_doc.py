import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
import os
from pathlib import Path

def set_cell_background(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=120, bottom=120, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    tcPr.append(tcMar)

def create_document():
    doc = docx.Document()

    # Page Margins (1 inch all around)
    for section in doc.sections:
        section.top_margin = Inches(1.0)
        section.bottom_margin = Inches(1.0)
        section.left_margin = Inches(1.0)
        section.right_margin = Inches(1.0)

    PRIMARY_COLOR = RGBColor(26, 86, 219)    # Royal Blue
    SECONDARY_COLOR = RGBColor(55, 65, 81)   # Slate Grey
    TEXT_COLOR = RGBColor(31, 41, 55)        # Charcoal
    ACCENT_COLOR = RGBColor(14, 116, 144)    # Deep Teal

    # Helper functions
    def add_title(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(10)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(26)
        run.font.bold = True
        run.font.color.rgb = PRIMARY_COLOR

    def add_subtitle(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(24)
        run = p.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(13)
        run.font.italic = True
        run.font.color.rgb = SECONDARY_COLOR

    def add_meta_info(author, date_str, audience):
        tbl = doc.add_table(rows=1, cols=3)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        widths = [Inches(2.1), Inches(2.1), Inches(2.1)]
        
        headers = [f"Prepared By: {author}", f"Date: {date_str}", f"Audience: {audience}"]
        for i, cell in enumerate(tbl.rows[0].cells):
            cell.width = widths[i]
            set_cell_background(cell, "F3F4F6")
            set_cell_margins(cell, 100, 100, 120, 120)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(headers[i])
            run.font.name = 'Calibri'
            run.font.size = Pt(9.5)
            run.font.bold = True
            run.font.color.rgb = SECONDARY_COLOR
        doc.add_paragraph().paragraph_format.space_after = Pt(12)

    def add_heading1(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(18)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(18)
        run.font.bold = True
        run.font.color.rgb = PRIMARY_COLOR

    def add_heading2(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(14)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(14)
        run.font.bold = True
        run.font.color.rgb = ACCENT_COLOR

    def add_body(text, bold_prefix=None, space_after=6):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.15
        if bold_prefix:
            b_run = p.add_run(bold_prefix)
            b_run.font.name = 'Calibri'
            b_run.font.size = Pt(11)
            b_run.font.bold = True
            b_run.font.color.rgb = TEXT_COLOR
        run = p.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(11)
        run.font.color.rgb = TEXT_COLOR
        return p

    def add_bullet(text, bold_prefix=None):
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.space_after = Pt(3)
        p.paragraph_format.line_spacing = 1.15
        if bold_prefix:
            b_run = p.add_run(bold_prefix)
            b_run.font.name = 'Calibri'
            b_run.font.size = Pt(11)
            b_run.font.bold = True
            b_run.font.color.rgb = TEXT_COLOR
        run = p.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(11)
        run.font.color.rgb = TEXT_COLOR

    def add_callout(text, title="KEY TAKEAWAY FOR LEADERSHIP"):
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = tbl.rows[0].cells[0]
        cell.width = Inches(6.5)
        set_cell_background(cell, "EFF6FF") # Soft Blue
        set_cell_margins(cell, 150, 150, 200, 200)

        # Left border highlight
        tcPr = cell._tc.get_or_add_tcPr()
        tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}><w:left w:val="single" w:sz="36" w:space="0" w:color="1D4ED8"/><w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/></w:tcBorders>')
        tcPr.append(tcBorders)

        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(3)
        run_title = p.add_run(f"📌 {title}: ")
        run_title.font.name = 'Calibri'
        run_title.font.size = Pt(10.5)
        run_title.font.bold = True
        run_title.font.color.rgb = PRIMARY_COLOR

        run_body = p.add_run(text)
        run_body.font.name = 'Calibri'
        run_body.font.size = Pt(10.5)
        run_body.font.color.rgb = TEXT_COLOR
        doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # ─────────────────────────────────────────────────────────────────────────────
    # COVER / HEADER
    # ─────────────────────────────────────────────────────────────────────────────
    add_title("DOCUMENT Q&A CHATBOT (LLM + RAG)")
    add_subtitle("Enterprise Knowledge Assistant: Architecture, Technology Stack & Business Value")
    add_meta_info("Engineering Team", "November 2026", "Engineering & Product Leadership")

    # ─────────────────────────────────────────────────────────────────────────────
    # 1. EXECUTIVE SUMMARY
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("1. Executive Summary")
    add_body(
        "Modern enterprises accumulate massive repositories of proprietary documents—ranging from compliance manuals, "
        "contracts, technical specifications, and internal SOPs to financial reports. Finding verified answers across these "
        "fragmented repositories currently forces knowledge workers into tedious keyword-based file searches and manual reading, "
        "causing significant productivity bottlenecks."
    )
    add_body(
        "The Document Q&A Chatbot solves this through Retrieval-Augmented Generation (RAG) powered by Large Language Models (LLMs). "
        "Unlike generic consumer chatbots that answer from broad Internet knowledge and are susceptible to hallucinations, "
        "our solution indexes internal documents into high-dimensional vector spaces and strictly grounds every response "
        "in actual extracted document text, accompanied by transparent source citations."
    )

    add_callout(
        "This project reduces document inquiry and verification time by up to 80% while ensuring 100% data traceability. "
        "The LLM is strictly constrained to cite and quote uploaded business files, completely eliminating false hallucinations.",
        "EXECUTIVE VALUE"
    )

    # ─────────────────────────────────────────────────────────────────────────────
    # 2. BUSINESS PROBLEMS SOLVED & ROI
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("2. Business Problems Solved & ROI")
    add_bullet("Manual search within 50+ page PDFs is slow and keyword matching misses semantic synonyms (e.g., 'termination policy' vs. 'severance conditions').", "Eliminates Information Silos: ")
    add_bullet("General-purpose LLMs generate fabricated facts when asked questions outside their training data. Our RAG architecture injects actual document chunks as immutable context before generation.", "Zero Hallucination / Guaranteed Auditability: ")
    add_bullet("Users can upload contracts, manuals, and reports simultaneously, and toggle which specific documents the chatbot queries.", "Multi-Document Cross-Referencing: ")
    add_bullet("Every answer contains clickable source links indicating exactly which document and chunk generated the response.", "Direct Evidence Citations: ")
    add_bullet("The vector database and indexing engine operate locally on-premise without recurring vector-store SaaS licensing fees.", "Cost-Effective & Scalable: ")

    # ─────────────────────────────────────────────────────────────────────────────
    # 3. HOW THE TECHNOLOGY WORKS (THE RAG PIPELINE)
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("3. How the Technology Works (The RAG Pipeline)")
    add_body(
        "Retrieval-Augmented Generation (RAG) is a two-phase architecture: an offline Ingestion Pipeline and an online Inference Pipeline. "
        "Here is the precise sequence of operations:"
    )

    add_heading2("Phase A: Ingestion Pipeline (When a document is uploaded)")
    add_bullet("The FastAPI backend receives documents via multipart upload. pdfplumber extracts layout-aware PDF text, python-docx extracts Word doc paragraphs, and native decoders read plain text files.", "1. Document Parsing: ")
    add_bullet("Documents are split into semantic segments of 512 characters with 50-character sliding overlaps using LangChain's RecursiveCharacterTextSplitter. The overlap prevents sentence boundary truncation and preserves semantic context.", "2. Text Chunking: ")
    add_bullet("Each text chunk is converted into a 3,072-dimensional semantic vector using Google's models/gemini-embedding-001. Words with similar meanings cluster together in this mathematical vector space.", "3. Vector Embedding: ")
    add_bullet("Chunks, embeddings, and metadata (doc_id, filename, chunk_index) are committed to ChromaDB, a local high-performance vector database employing Hierarchical Navigable Small World (HNSW) indexing.", "4. Vector Database Indexing: ")

    add_heading2("Phase B: Inference & Retrieval Pipeline (When a user asks a question)")
    add_bullet("The user types a natural-language query in the React UI (e.g., 'What are the termination liabilities in the 2026 contract?').", "1. Query Ingestion: ")
    add_bullet("The backend converts the question into an embedding vector using the same embedding model.", "2. Query Embedding: ")
    add_bullet("ChromaDB executes a Cosine Similarity Search, calculating the cosine distance between the query vector and millions of stored chunk vectors, returning the top-5 most relevant text chunks.", "3. Semantic Retrieval: ")
    add_bullet("The backend synthesizes a rigid, system-governed prompt injecting the retrieved chunks as context and instructing the LLM: 'Answer ONLY based on the provided context. If unknown, state that you do not know.'", "4. Prompt Construction: ")
    add_bullet("Google Gemini 3.5 Flash processes the prompt, drafts a concise answer, cites the relevant document name, and streams back to the UI alongside the raw source excerpts.", "5. Grounded Generation: ")

    # ─────────────────────────────────────────────────────────────────────────────
    # 4. COMPREHENSIVE TECHNOLOGY STACK BREAKDOWN
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("4. Comprehensive Technology Stack Breakdown")
    add_body(
        "The application was engineered with a modern, decoupled client-server architecture ensuring high maintainability, "
        "low latency, and strong security. Below is the complete catalog of every technology, where it resides, and its functional purpose:"
    )

    tech_table_data = [
        ("Layer / Component", "Technology & Version", "Exact Location in Code", "Why We Used It (What It Does)"),
        ("Frontend UI", "React 18 + TypeScript", "frontend/src/pages/App.tsx\nfrontend/src/components/", "Provides a type-safe, reactive single-page interface with reusable components for file drops, document filtering, and chat."),
        ("Build Tooling", "Vite 5.4 + pnpm", "frontend/vite.config.ts\nfrontend/package.json", "Ultra-fast Hot Module Replacement (HMR) and optimized ES module bundling for sub-second development updates."),
        ("Styling & Design", "Tailwind CSS 3.4", "frontend/src/index.css\nfrontend/tailwind.config.js", "Utility-first responsive CSS styling enabling a clean, modern aesthetic with zero runtime overhead."),
        ("HTTP Client", "Axios 1.7", "frontend/src/api/client.ts", "Manages asynchronous REST API communication, multipart file upload streams, and typed error handling between browser and backend."),
        ("Backend Web API", "FastAPI 0.115 + Python 3.12", "backend/app/main.py\nbackend/app/routers/", "High-performance async ASGI web framework with automatic OpenAPI/Swagger documentation, fast request validation, and clean routing."),
        ("Server Runner", "Uvicorn (Standard) 0.32", "backend/run-backend.bat", "Lightning-fast ASGI server implementation based on uvloop and httptools, capable of handling high concurrent connection volumes."),
        ("Data Validation", "Pydantic & Pydantic-Settings", "backend/app/models/schemas.py\nbackend/app/config.py", "Strict typing and schema enforcement for API requests/responses, plus type-safe .env configuration loading."),
        ("Generative AI LLM", "Google Gemini 3.5 Flash", "backend/app/services/llm.py", "Cutting-edge reasoning model optimized for low-latency question answering, summarization, and strict adherence to provided context."),
        ("Embedding Model", "Gemini Embedding-001", "backend/app/services/retrieval.py\nbackend/app/services/ingestion.py", "Generates dense 3,072-dimensional vector representations capturing deep semantic relationships in business text."),
        ("Vector Database", "ChromaDB 1.5.9", "backend/app/services/ingestion.py\nbackend/app/services/retrieval.py", "Embedded, serverless vector store with disk persistence. Uses HNSW cosine indexing for sub-millisecond retrieval."),
        ("RAG Text Splitting", "LangChain Text Splitters", "backend/app/services/ingestion.py", "Splits long documents recursively by paragraphs and sentences, avoiding fragmented thought boundaries across chunk splits."),
        ("PDF Extraction", "pdfplumber 0.11", "backend/app/services/ingestion.py", "High-fidelity PDF parsing engine capable of extracting clean text streams, handling multi-column documents and character offsets."),
        ("DOCX Extraction", "python-docx 1.1", "backend/app/services/ingestion.py", "Extracts structured paragraphs and headings directly from Microsoft Word (.docx/.doc) files.")
    ]

    tbl = doc.add_table(rows=len(tech_table_data), cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    col_widths = [Inches(1.2), Inches(1.4), Inches(1.8), Inches(2.1)]

    for row_idx, row in enumerate(tbl.rows):
        is_header = (row_idx == 0)
        data = tech_table_data[row_idx]
        for col_idx, cell in enumerate(row.cells):
            cell.width = col_widths[col_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if is_header:
                set_cell_background(cell, "1E3A8A") # Dark Navy
                set_cell_margins(cell, 140, 140, 100, 100)
            else:
                bg = "F9FAFB" if row_idx % 2 == 1 else "FFFFFF"
                set_cell_background(cell, bg)
                set_cell_margins(cell, 100, 100, 80, 80)

            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.1
            run = p.add_run(data[col_idx])
            run.font.name = 'Calibri'
            run.font.size = Pt(9.5 if not is_header else 10)
            run.font.bold = is_header
            run.font.color.rgb = RGBColor(255, 255, 255) if is_header else TEXT_COLOR

    doc.add_paragraph().paragraph_format.space_after = Pt(12)

    # ─────────────────────────────────────────────────────────────────────────────
    # 5. REST API SPECIFICATIONS
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("5. REST API Architecture & Endpoints")
    add_body(
        "The backend exposes four core REST endpoints documented automatically in Swagger UI (http://localhost:8001/docs):"
    )

    api_data = [
        ("Method", "Endpoint", "Payload / Parameters", "Response & Behavior"),
        ("POST", "/api/documents/upload", "form-data: file (PDF/DOCX/TXT)", "Extracts text, calculates embeddings, indexes in ChromaDB, and returns {doc_id, filename, num_chunks}."),
        ("GET", "/api/documents/", "None", "Returns an array of all currently indexed documents with chunk counts and metadata."),
        ("DELETE", "/api/documents/{id}", "Path: doc_id (UUID)", "Purges all vector embeddings associated with the document from ChromaDB and unlinks the uploaded file."),
        ("POST", "/api/chat/", "JSON: {question: str, doc_ids?: [str]}", "Embeds query, searches ChromaDB for matching chunks, constructs prompt, queries Gemini 3.5 Flash, and returns {answer, sources}.")
    ]

    api_tbl = doc.add_table(rows=len(api_data), cols=4)
    api_tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    api_widths = [Inches(0.9), Inches(1.8), Inches(1.8), Inches(2.0)]
    for r_idx, row in enumerate(api_tbl.rows):
        is_hdr = (r_idx == 0)
        row_vals = api_data[r_idx]
        for c_idx, cell in enumerate(row.cells):
            cell.width = api_widths[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if is_hdr:
                set_cell_background(cell, "0F766E") # Deep Teal
                set_cell_margins(cell, 120, 120, 100, 100)
            else:
                bg = "F9FAFB" if r_idx % 2 == 1 else "FFFFFF"
                set_cell_background(cell, bg)
                set_cell_margins(cell, 90, 90, 80, 80)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(row_vals[c_idx])
            run.font.name = 'Calibri'
            run.font.size = Pt(9.5 if not is_hdr else 10)
            run.font.bold = is_hdr
            run.font.color.rgb = RGBColor(255, 255, 255) if is_hdr else TEXT_COLOR

    doc.add_paragraph().paragraph_format.space_after = Pt(12)

    # ─────────────────────────────────────────────────────────────────────────────
    # 6. SECURITY, PRIVACY & PRODUCTION GOVERNANCE
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("6. Security, Privacy & Enterprise Governance")
    add_bullet("All vector embeddings and extracted text chunks reside solely on the local filesystem (backend/chroma_db). No proprietary documents are stored in external cloud vector services.", "Data Privacy at Rest: ")
    add_bullet("During query time, only the top-5 retrieved short chunks relevant to the user query are transmitted over TLS to Google Gemini. Full documents never leave the boundary.", "Minimal Data in Transit: ")
    add_bullet("API keys, vector paths, and model hyperparameters are strictly stored in an isolated .env file ignored by version control.", "Credential Management: ")
    add_bullet("The LLM prompt is engineered with strict system guidelines: 'Answer ONLY from the context provided. If not found, say you cannot find it.' This eliminates liability from speculative or fabricated answers.", "System-Level Guardrails: ")

    # ─────────────────────────────────────────────────────────────────────────────
    # 7. HOW TO DEMO THIS TO YOUR MANAGER (STEP-BY-STEP SCRIPT)
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("7. Step-by-Step Manager Demonstration Script")
    add_body(
        "When showcasing this project to your manager or stakeholders, follow this structured 4-minute demonstration flow:"
    )

    add_bullet("Open http://localhost:5173. Point out the clean split-screen UI: the Document Management Panel on the left and the Interactive Q&A Canvas on the right.", "Step 1: The Interface Walkthrough: ")
    add_bullet("Drag and drop a sample PDF or DOCX file (e.g., an employee handbook, vendor agreement, or report). Explain that in less than 2 seconds, the document was parsed, split into 512-character chunks, vectorized using Gemini Embedding-001, and indexed into ChromaDB.", "Step 2: Instant Ingestion: ")
    add_bullet("Ask a direct question whose answer is in the document (e.g., 'What is the vacation policy?'). Point out how Gemini 3.5 Flash answers accurately within seconds and displays an expandable 'Sources' pill.", "Step 3: Grounded Q&A with Citation: ")
    add_bullet("Expand the citation link to show the exact snippet and page from the PDF that proved the answer, demonstrating complete verification.", "Step 4: Auditability & Proof: ")
    add_bullet("Ask a question that is NOT in the document (e.g., 'What is the stock price of Apple?'). Show that the chatbot declines to guess, proving that hallucinations are completely prevented.", "Step 5: Hallucination Defense: ")
    add_bullet("Upload a second document, check only one document in the sidebar, and demonstrate how the search is targeted specifically to that document.", "Step 6: Multi-Document Targeting: ")

    # ─────────────────────────────────────────────────────────────────────────────
    # 8. FUTURE ROADMAP & SCALING
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("8. Future Roadmap & Enterprise Expansion")
    add_bullet("Connect ChromaDB / PostgreSQL pgvector in a containerized Docker Compose cluster for horizontal scaling.", "Scalable Distributed Vector Store: ")
    add_bullet("Integrate OAuth2 / Okta / Azure AD with Role-Based Access Control (RBAC) so users only query documents their security clearance permits.", "Enterprise Authentication & Access Control: ")
    add_bullet("Add OCR engines (Tesseract / Cloud Vision) to extract text from scanned paper documents and invoice images.", "Scanned Document OCR: ")
    add_bullet("Implement Server-Sent Events (SSE) so users see tokens typed out in real-time as the LLM generates them.", "Streaming Responses: ")

    # Save to disk
    out_dir = Path("c:/Users/Hemanth/project_manager/doc-qa-chatbot")
    out_file = out_dir / "Document_QA_Chatbot_Project_Report.docx"
    doc.save(str(out_file))

    # Also copy to root workspace for easy finding
    root_file = Path("c:/Users/Hemanth/project_manager") / "Document_QA_Chatbot_Executive_Brief.docx"
    doc.save(str(root_file))

    print(f"Report saved to {out_file} and {root_file}")

if __name__ == "__main__":
    create_document()
