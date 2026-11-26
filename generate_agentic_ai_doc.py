import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from pathlib import Path

def set_cell_background(cell, hex_color):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    tcPr.append(shd)

def set_cell_margins(cell, top=120, bottom=120, left=150, right=150):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = parse_xml(f'<w:tcMar {nsdecls("w")}><w:top w:w="{top}" w:type="dxa"/><w:bottom w:w="{bottom}" w:type="dxa"/><w:left w:w="{left}" w:type="dxa"/><w:right w:w="{right}" w:type="dxa"/></w:tcMar>')
    tcPr.append(tcMar)

def generate_doc():
    doc = docx.Document()

    # 1-inch margins
    for s in doc.sections:
        s.top_margin = Inches(1.0)
        s.bottom_margin = Inches(1.0)
        s.left_margin = Inches(1.0)
        s.right_margin = Inches(1.0)

    # Palette
    C_NAVY = RGBColor(15, 23, 42)        # #0F172A
    C_BLUE = RGBColor(37, 99, 235)       # #2563EB
    C_TEAL = RGBColor(14, 116, 144)      # #0E7490
    C_DARK = RGBColor(31, 41, 55)        # #1F2937
    C_MUTED = RGBColor(100, 116, 139)    # #64748B

    def add_title(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(8)
        p.paragraph_format.space_after = Pt(4)
        run = p.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(25)
        run.font.bold = True
        run.font.color.rgb = C_NAVY

    def add_subtitle(text):
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.space_before = Pt(0)
        p.paragraph_format.space_after = Pt(20)
        run = p.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(13)
        run.font.italic = True
        run.font.color.rgb = C_MUTED

    def add_meta_info(author, date_str, audience):
        tbl = doc.add_table(rows=1, cols=3)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        tbl.autofit = False
        widths = [Inches(2.1), Inches(2.1), Inches(2.1)]
        headers = [f"Prepared By: {author}", f"Date: {date_str}", f"Audience: {audience}"]
        for i, cell in enumerate(tbl.rows[0].cells):
            cell.width = widths[i]
            set_cell_background(cell, "F1F5F9")
            set_cell_margins(cell, 100, 100, 120, 120)
            p = cell.paragraphs[0]
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            run = p.add_run(headers[i])
            run.font.name = 'Calibri'
            run.font.size = Pt(9.5)
            run.font.bold = True
            run.font.color.rgb = C_DARK
        doc.add_paragraph().paragraph_format.space_after = Pt(10)

    def add_heading1(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(18)
        p.paragraph_format.space_after = Pt(6)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(17)
        run.font.bold = True
        run.font.color.rgb = C_BLUE

    def add_heading2(text):
        p = doc.add_paragraph()
        p.paragraph_format.space_before = Pt(12)
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.keep_with_next = True
        run = p.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(13.5)
        run.font.bold = True
        run.font.color.rgb = C_TEAL

    def add_body(text, bold_prefix=None, space_after=6):
        p = doc.add_paragraph()
        p.paragraph_format.space_after = Pt(space_after)
        p.paragraph_format.line_spacing = 1.15
        if bold_prefix:
            b_run = p.add_run(bold_prefix)
            b_run.font.name = 'Calibri'
            b_run.font.size = Pt(11)
            b_run.font.bold = True
            b_run.font.color.rgb = C_DARK
        run = p.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(11)
        run.font.color.rgb = C_DARK
        return p

    def add_bullet(text, bold_prefix=None):
        p = doc.add_paragraph(style='List Bullet')
        p.paragraph_format.space_after = Pt(4)
        p.paragraph_format.line_spacing = 1.15
        if bold_prefix:
            b_run = p.add_run(bold_prefix)
            b_run.font.name = 'Calibri'
            b_run.font.size = Pt(11)
            b_run.font.bold = True
            b_run.font.color.rgb = C_DARK
        run = p.add_run(text)
        run.font.name = 'Calibri'
        run.font.size = Pt(11)
        run.font.color.rgb = C_DARK

    def add_callout(text, title="EXECUTIVE PERSPECTIVE"):
        tbl = doc.add_table(rows=1, cols=1)
        tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
        cell = tbl.rows[0].cells[0]
        cell.width = Inches(6.5)
        set_cell_background(cell, "EFF6FF")
        set_cell_margins(cell, 140, 140, 180, 180)

        tcPr = cell._tc.get_or_add_tcPr()
        tcBorders = parse_xml(f'<w:tcBorders {nsdecls("w")}><w:left w:val="single" w:sz="36" w:space="0" w:color="2563EB"/><w:top w:val="none"/><w:right w:val="none"/><w:bottom w:val="none"/></w:tcBorders>')
        tcPr.append(tcBorders)

        p = cell.paragraphs[0]
        p.paragraph_format.space_after = Pt(2)
        r_title = p.add_run(f"📌 {title}: ")
        r_title.font.name = 'Calibri'
        r_title.font.size = Pt(10.5)
        r_title.font.bold = True
        r_title.font.color.rgb = C_BLUE

        r_body = p.add_run(text)
        r_body.font.name = 'Calibri'
        r_body.font.size = Pt(10.5)
        r_body.font.color.rgb = C_DARK
        doc.add_paragraph().paragraph_format.space_after = Pt(8)

    # ─────────────────────────────────────────────────────────────────────────────
    # COVER / HEADER
    # ─────────────────────────────────────────────────────────────────────────────
    add_title("AI Tools & Agentic AI Capabilities: Strategic Brief")
    add_subtitle("Current Stack Breakdown, Agentic Architecture Patterns & Enterprise Roadmap")
    add_meta_info("Engineering Team", "November 2026", "Engineering & Product Leadership")

    # ─────────────────────────────────────────────────────────────────────────────
    # SECTION 1: AI TOOLS & TECHNOLOGIES USED
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("1. AI Tools & Technologies Used in the Document Q&A System")
    add_body(
        "In our recent Document Q&A implementation, we designed and deployed an end-to-end Retrieval-Augmented Generation (RAG) "
        "platform. The system uses a production-ready stack where each technology was selected for low latency, high reasoning quality, "
        "and strict data privacy."
    )

    tools_data = [
        ("Layer / Component", "Technology / Model", "Role in Architecture", "Why Selected / Business Impact"),
        ("Reasoning LLM", "Google Gemini 3.5 Flash-Lite", "Generates final synthesized answers from retrieved context.", "Sub-2-second latency, low token cost, and strict adherence to provided context without hallucinations."),
        ("Embedding Engine", "Gemini Embedding-001", "Converts raw document chunks into 3,072-dimensional vectors.", "Captures deep semantic meaning (intent and concepts) rather than rigid keyword matching."),
        ("Vector Database", "ChromaDB 1.5.9 (Local)", "Stores dense vector embeddings with persistent on-disk index.", "Sub-millisecond cosine similarity search using HNSW indexing. 100% on-premise privacy with $0 cloud SaaS fees."),
        ("RAG Text Splitting", "LangChain Recursive Splitters", "Chunks long documents into 512-character overlapping segments.", "Sliding 50-character window prevents sentence truncation and preserves continuity across chunk boundaries."),
        ("Document Parsing", "pdfplumber & python-docx", "Extracts structured text and layout data from PDFs and Word docs.", "Extracts clean text, ignores artifacts, and preserves page numbering for audit-proof citations."),
        ("REST API Layer", "FastAPI + Pydantic (Python 3.12)", "Exposes async endpoints (/upload, /chat, /documents).", "High-concurrency async throughput, type-safe data validation, and built-in interactive Swagger UI."),
        ("Frontend UI", "React 18 + Vite + Tailwind CSS", "Modern single-page application for document drops and chat.", "Clean drag-and-drop ingestion, multi-document selection, and collapsible citation evidence pills.")
    ]

    tbl = doc.add_table(rows=len(tools_data), cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl.autofit = False
    col_widths = [Inches(1.2), Inches(1.5), Inches(1.8), Inches(2.0)]

    for r_idx, row in enumerate(tbl.rows):
        is_hdr = (r_idx == 0)
        data = tools_data[r_idx]
        for c_idx, cell in enumerate(row.cells):
            cell.width = col_widths[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if is_hdr:
                set_cell_background(cell, "1E3A8A")
                set_cell_margins(cell, 120, 120, 100, 100)
            else:
                bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
                set_cell_background(cell, bg)
                set_cell_margins(cell, 90, 90, 80, 80)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.1
            run = p.add_run(data[c_idx])
            run.font.name = 'Calibri'
            run.font.size = Pt(9.5 if not is_hdr else 10)
            run.font.bold = is_hdr
            run.font.color.rgb = RGBColor(255, 255, 255) if is_hdr else C_DARK

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # ─────────────────────────────────────────────────────────────────────────────
    # SECTION 2: WHAT IS AGENTIC AI?
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("2. Understanding Agentic AI vs. Traditional AI / Basic RAG")
    add_body(
        "To position our AI roadmap effectively for executive leadership, it is essential to distinguish between "
        "traditional LLM systems and true Agentic AI."
    )

    add_callout(
        "Traditional AI is reactive: it answers a question once and stops (like a calculator). "
        "Agentic AI is proactive and goal-driven: given a complex objective, it autonomously breaks the problem into steps, "
        "uses tools (databases, APIs, web scraping), evaluates its intermediate outputs, and takes corrective action until the goal is fully accomplished.",
        "THE ESSENTIAL DISTINCTION"
    )

    add_body(
        "Here is a side-by-side comparison across key dimensions:", bold_prefix="Key Architectural Differences: "
    )

    comp_data = [
        ("Dimension", "Traditional LLM / Basic RAG", "Agentic AI System"),
        ("Execution Flow", "Single-turn: Prompt In → Context Injected → Answer Out.", "Multi-turn iterative loop: Reason → Select Tool → Observe → Refine → Complete."),
        ("Autonomy", "Zero autonomy. Relies entirely on the human to guide every step.", "High autonomy. Determines its own sequence of sub-tasks to achieve the goal."),
        ("Tool Usage", "None or static search only.", "Dynamic: Runs SQL queries, calls REST APIs, writes files, triggers external webhooks."),
        ("Error Correction", "None. If retrieved chunks miss the point, it fails or gives up.", "Self-Reflection: Checks its answer against constraints; if inadequate, it queries again with alternate parameters."),
        ("Analogy", "A high-speed search bar with summarization.", "An autonomous digital research assistant or junior engineer.")
    ]

    tbl_comp = doc.add_table(rows=len(comp_data), cols=3)
    tbl_comp.alignment = WD_TABLE_ALIGNMENT.CENTER
    tbl_comp.autofit = False
    c_widths = [Inches(1.3), Inches(2.5), Inches(2.7)]

    for r_idx, row in enumerate(tbl_comp.rows):
        is_hdr = (r_idx == 0)
        vals = comp_data[r_idx]
        for c_idx, cell in enumerate(row.cells):
            cell.width = c_widths[c_idx]
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            if is_hdr:
                set_cell_background(cell, "0F766E")
                set_cell_margins(cell, 120, 120, 100, 100)
            else:
                bg = "F8FAFC" if r_idx % 2 == 1 else "FFFFFF"
                set_cell_background(cell, bg)
                set_cell_margins(cell, 90, 90, 80, 80)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            run = p.add_run(vals[c_idx])
            run.font.name = 'Calibri'
            run.font.size = Pt(9.5 if not is_hdr else 10)
            run.font.bold = is_hdr
            run.font.color.rgb = RGBColor(255, 255, 255) if is_hdr else C_DARK

    doc.add_paragraph().paragraph_format.space_after = Pt(10)

    # ─────────────────────────────────────────────────────────────────────────────
    # SECTION 3: CORE ARCHITECTURAL PATTERNS OF AGENTIC AI
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("3. Core Architectural Patterns of Agentic AI")
    add_body(
        "Our engineering exposure encompasses the five fundamental design patterns that power production-grade agentic systems:"
    )

    patterns = [
        ("1. The ReAct Pattern (Reason + Act + Observe): ", "The core execution loop where the agent articulates its internal reasoning ('Thought'), executes an action via a tool ('Act'), observes the environmental feedback ('Observation'), and repeats until the goal is satisfied."),
        ("2. Dynamic Tool Calling & Function Execution: ", "Giving language models 'hands and eyes' by equipping them with typed interfaces to call external systems—such as querying internal PostgreSQL/MySQL databases via SQL, executing Python data-science sandboxes, or invoking corporate REST APIs."),
        ("3. Evaluator-Optimizer (Self-Reflection) Loops: ", "Instead of displaying raw first drafts, a dual-agent or dual-prompt architecture critiques intermediate outputs against ground-truth rules, detects contradictions or incomplete answers, and iterates automatically before responding to the user."),
        ("4. Multi-Agent Swarms & Role Specialization: ", "Decomposing monolithic prompts into a coordinated team of lightweight specialist agents (e.g., a 'Researcher Agent' that gathers documents, an 'Auditor Agent' that tests compliance, and a 'Synthesizer Agent' that formats the report)."),
        ("5. Human-in-the-Loop (HITL) Safety Gates: ", "Establishing definitive approval checkpoints where agents operate autonomously for read-only research, but securely pause for explicit managerial authorization before performing irreversible actions (e.g., sending emails, modifying ERP records, or releasing payments).")
    ]
    for b_prefix, desc in patterns:
        add_bullet(desc, b_prefix)

    # ─────────────────────────────────────────────────────────────────────────────
    # SECTION 4: FOUR ENTERPRISE AGENTIC AI PROPOSALS
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("4. Enterprise Agentic AI Opportunities to Propose to Leadership")
    add_body(
        "Leveraging our current RAG foundation, we can expand into the following high-ROI agentic business workflows:"
    )

    ideas = [
        ("Opportunity 1: Autonomous Document Compliance & Contract Risk Agent",
         "Workflow: When a vendor agreement or legal NDA is uploaded, an agent autonomously compares every clause against corporate legal playbooks. It highlights liability caps, indemnification pitfalls, and missing SLA terms, automatically drafts a redline summary Word report, and emails the legal team for final review.",
         "Business Impact: Reduces legal review turnaround time by 75% and ensures zero non-compliant agreements slip through."),

        ("Opportunity 2: Multi-Agent Customer Support & Auto-Remediation System",
         "Workflow: A multi-agent swarm handles incoming support tickets. Agent A (Triage) determines severity and intent; Agent B (Knowledge Specialist) extracts troubleshooting steps from internal SOPs; Agent C (Execution Specialist) calls internal APIs to reset tokens, re-trigger failed syncs, or issue refunds under $50. Unresolved edge cases are escalated to human supervisors.",
         "Business Impact: Deflects 40-60% of routine Tier-1 support tickets with zero human intervention."),

        ("Opportunity 3: Financial Reconciliation & Invoice Auditing Agent",
         "Workflow: The agent ingests multi-format vendor invoices (PDF/Scanned images), extracts line items and amounts, executes a SQL tool query against the internal ERP database to verify the corresponding Purchase Order (PO) approval, checks pricing math, and flags billing discrepancies before releasing payment.",
         "Business Impact: Eliminates overbilling, prevents duplicate invoices, and saves finance teams dozens of manual auditing hours per week."),

        ("Opportunity 4: Self-Healing Knowledge Base & Policy Conflict Detector",
         "Workflow: An agent continuously scans internal documentation drives (Google Drive, SharePoint, Confluence). It detects conflicting, obsolete, or duplicate policies across departments and proactively notifies document owners with discrepancy alerts (e.g., 'Warning: Expense Policy in Document A specifies a $75 per diem, conflicting with Document B which specifies $100. Which is authoritative?').",
         "Business Impact: Keeps institutional knowledge continuously synchronized, clean, and reliable across departments.")
    ]

    for title, wf, impact in ideas:
        add_heading2(title)
        add_body(wf, bold_prefix="Operational Workflow: ")
        add_body(impact, bold_prefix="Estimated Business Impact: ", space_after=8)

    # ─────────────────────────────────────────────────────────────────────────────
    # SECTION 5: RECOMMENDED IMPLEMENTATION FRAMEWORKS
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("5. Recommended Implementation Frameworks & Tooling")
    add_body(
        "To operationalize these agentic workflows efficiently, we recommend the following industry-standard toolchain:"
    )

    frameworks = [
        ("LangGraph / LangChain: ", "Provides stateful, cyclic multi-agent graph orchestration. Crucial for building complex branching logic, self-correction loops, and state persistence."),
        ("CrewAI / AutoGen: ", "Ideal for role-based multi-agent collaboration where distinct agents (e.g., Researcher, Critic, Writer) delegate sub-tasks and hold structured discussions."),
        ("Model Context Protocol (MCP): ", "Open standard enabling agents to securely connect to external data sources, enterprise databases, and business tools via standardized interfaces."),
        ("Function Calling / Tool Use: ", "Supported natively by Google Gemini, OpenAI, and Anthropic models to trigger typed API endpoints and structured database operations reliably.")
    ]
    for b_lbl, val in frameworks:
        add_bullet(val, b_lbl)

    # ─────────────────────────────────────────────────────────────────────────────
    # SECTION 6: EXECUTIVE SPEAKING SCRIPT (FOR MANAGER DISCUSSIONS)
    # ─────────────────────────────────────────────────────────────────────────────
    add_heading1("6. Executive 60-Second Speaking Script for Leadership Meetings")
    add_body(
        "When explaining this to your manager or stakeholders, use this concise, confidence-inspiring verbal overview:"
    )

    add_callout(
        '"In our Document Q&A project, we engineered a production-grade RAG stack combining FastAPI, ChromaDB for on-premise local vector indexing, '
        'and Google Gemini 3.5 for fast, fact-grounded reasoning with transparent source citations.\n\n'
        'Beyond simple search, my key focus is on Agentic AI—transitioning our AI systems from passive question-answering to autonomous goal execution. '
        'Instead of merely reporting what a document states, an Agentic AI system can plan multi-step workflows, call tools like SQL databases and APIs, '
        'critique and correct its own answers, and collaborate as a multi-agent team (such as a Researcher, Auditor, and Synthesizer working in parallel).\n\n'
        'I see clear, immediate opportunities to expand our current RAG foundation into high-impact agentic workflows—such as automated contract compliance auditing, '
        'customer support ticket auto-remediation, or financial invoice reconciliation."',
        "60-SECOND TALKING SCRIPT"
    )

    # Save to disk
    out_dir = Path("c:/Users/Hemanth/project_manager/doc-qa-chatbot")
    doc_path1 = out_dir / "AI_Tools_and_Agentic_AI_Strategy_Brief.docx"
    doc.save(str(doc_path1))

    root_path = Path("c:/Users/Hemanth/project_manager") / "AI_Tools_and_Agentic_AI_Strategy_Brief.docx"
    doc.save(str(root_path))

    print(f"Document created successfully at {doc_path1} and {root_path}")

if __name__ == "__main__":
    generate_doc()
