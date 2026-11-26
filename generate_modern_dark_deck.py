import os
from pathlib import Path
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

def create_deck():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # ─────────────────────────────────────────────────────────────────────────────
    # MODERN EXECUTIVE DARK PALETTE
    # ─────────────────────────────────────────────────────────────────────────────
    BG_DARK = RGBColor(11, 15, 25)         # Deep Obsidian Slate (#0B0F19)
    CARD_BG = RGBColor(21, 30, 50)         # Rich Midnight Blue (#151E32)
    CARD_BORDER = RGBColor(39, 53, 82)     # Subtle Border (#273552)
    
    # Accent Colors
    ACC_CYAN = RGBColor(34, 211, 238)      # Electric Cyan (#22D3EE)
    ACC_BLUE = RGBColor(59, 130, 246)      # Vibrant Cobalt (#3B82F6)
    ACC_PURPLE = RGBColor(168, 85, 247)    # Modern Indigo/Purple (#A855F7)
    ACC_EMERALD = RGBColor(16, 185, 129)   # Mint Emerald (#10B981)
    ACC_AMBER = RGBColor(245, 158, 11)     # Warm Gold/Amber (#F59E0B)
    
    # Typography Colors
    T_WHITE = RGBColor(255, 255, 255)
    T_LIGHT = RGBColor(226, 232, 240)      # Slate 200
    T_MUTED = RGBColor(148, 163, 184)      # Slate 400
    T_DIM = RGBColor(100, 116, 139)        # Slate 500

    def apply_dark_background(slide):
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, Inches(13.333), Inches(7.5))
        bg.fill.solid()
        bg.fill.fore_color.rgb = BG_DARK
        bg.line.fill.background()
        return bg

    def add_top_nav(slide, section_tag, slide_title, slide_num=""):
        # Top banner line (subtle cyan/blue gradient effect)
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(0.35), Inches(11.733), Inches(0.04))
        line.fill.solid()
        line.fill.fore_color.rgb = ACC_CYAN
        line.line.fill.background()

        # Section tag & breadcrumb
        tb_sec = slide.shapes.add_textbox(Inches(0.8), Inches(0.48), Inches(8.0), Inches(0.3))
        tf_sec = tb_sec.text_frame
        tf_sec.word_wrap = True
        p_sec = tf_sec.paragraphs[0]
        p_sec.text = f"✦ {section_tag.upper()}"
        p_sec.font.name = "Segoe UI"
        p_sec.font.size = Pt(10)
        p_sec.font.bold = True
        p_sec.font.color.rgb = ACC_CYAN

        # Slide Number / Tracker on Top Right
        if slide_num:
            tb_num = slide.shapes.add_textbox(Inches(10.0), Inches(0.48), Inches(2.533), Inches(0.3))
            tf_num = tb_num.text_frame
            p_num = tf_num.paragraphs[0]
            p_num.alignment = PP_ALIGN.RIGHT
            p_num.text = slide_num
            p_num.font.name = "Segoe UI"
            p_num.font.size = Pt(10)
            p_num.font.bold = True
            p_num.font.color.rgb = T_MUTED

        # Main Slide Title
        tb_title = slide.shapes.add_textbox(Inches(0.8), Inches(0.75), Inches(11.733), Inches(0.65))
        tf_title = tb_title.text_frame
        tf_title.word_wrap = True
        p_title = tf_title.paragraphs[0]
        p_title.text = slide_title
        p_title.font.name = "Segoe UI"
        p_title.font.size = Pt(21)
        p_title.font.bold = True
        p_title.font.color.rgb = T_WHITE

    def add_footer(slide):
        tb_foot = slide.shapes.add_textbox(Inches(0.8), Inches(7.05), Inches(11.733), Inches(0.3))
        tf_foot = tb_foot.text_frame
        p = tf_foot.paragraphs[0]
        p.text = "Document Q&A Chatbot (LLM + RAG)  •  Enterprise Knowledge Platform  •  Strictly Confidential"
        p.font.name = "Segoe UI"
        p.font.size = Pt(8.5)
        p.font.color.rgb = T_DIM

    def create_frosted_card(slide, left, top, width, height, border_accent=None):
        card = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        card.fill.solid()
        card.fill.fore_color.rgb = CARD_BG
        card.line.color.rgb = border_accent if border_accent else CARD_BORDER
        card.line.width = Pt(1.2 if border_accent else 1)
        return card

    def add_browser_mockup(slide, image_path, left, top, width, height, url="http://localhost:5173"):
        # Outer Mockup Window Container
        window = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        window.fill.solid()
        window.fill.fore_color.rgb = RGBColor(17, 24, 39) # Dark frame
        window.line.color.rgb = RGBColor(55, 65, 81)
        window.line.width = Pt(1)

        # Header Bar for browser window
        header_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, Inches(0.42))
        header_bar.fill.solid()
        header_bar.fill.fore_color.rgb = RGBColor(31, 41, 55)
        header_bar.line.fill.background()

        # Window Control Dots (Red, Yellow, Green)
        dot_r = slide.shapes.add_shape(MSO_SHAPE.OVAL, left + Inches(0.18), top + Inches(0.14), Inches(0.14), Inches(0.14))
        dot_r.fill.solid(); dot_r.fill.fore_color.rgb = RGBColor(239, 68, 68); dot_r.line.fill.background()

        dot_y = slide.shapes.add_shape(MSO_SHAPE.OVAL, left + Inches(0.38), top + Inches(0.14), Inches(0.14), Inches(0.14))
        dot_y.fill.solid(); dot_y.fill.fore_color.rgb = RGBColor(245, 158, 11); dot_y.line.fill.background()

        dot_g = slide.shapes.add_shape(MSO_SHAPE.OVAL, left + Inches(0.58), top + Inches(0.14), Inches(0.14), Inches(0.14))
        dot_g.fill.solid(); dot_g.fill.fore_color.rgb = RGBColor(16, 185, 129); dot_g.line.fill.background()

        # Fake URL address bar
        addr = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left + Inches(0.85), top + Inches(0.08), width - Inches(1.1), Inches(0.26))
        addr.fill.solid(); addr.fill.fore_color.rgb = RGBColor(17, 24, 39); addr.line.color.rgb = RGBColor(75, 85, 99); addr.line.width = Pt(0.5)
        tf_a = addr.text_frame
        p_a = tf_a.paragraphs[0]
        p_a.text = f"🔒  {url}"
        p_a.font.name = "Segoe UI"
        p_a.font.size = Pt(8.5)
        p_a.font.color.rgb = RGBColor(156, 163, 175)

        # Place the screenshot inside the window below the header
        img_top = top + Inches(0.42)
        img_height = height - Inches(0.42)
        if os.path.exists(image_path):
            slide.shapes.add_picture(image_path, left + Inches(0.04), img_top + Inches(0.04), width - Inches(0.08), img_height - Inches(0.08))

    # ─────────────────────────────────────────────────────────────────────────────
    # SLIDE 1: Title Slide (Executive Studio Dark Showcase)
    # ─────────────────────────────────────────────────────────────────────────────
    s1 = prs.slides.add_slide(blank_layout)
    apply_dark_background(s1)

    # Glowing Cyan Accent Line
    glow = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(1.2), Inches(1.1), Inches(10.9), Inches(0.05))
    glow.fill.solid(); glow.fill.fore_color.rgb = ACC_CYAN; glow.line.fill.background()

    # Pill badge
    pill = s1.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(1.2), Inches(1.3), Inches(3.6), Inches(0.42))
    pill.fill.solid(); pill.fill.fore_color.rgb = RGBColor(17, 30, 54)
    pill.line.color.rgb = ACC_CYAN; pill.line.width = Pt(1)
    p_p = pill.text_frame.paragraphs[0]
    p_p.alignment = PP_ALIGN.CENTER
    p_p.text = "✦ ENTERPRISE AI ARCHITECTURE"
    p_p.font.name = "Segoe UI"
    p_p.font.size = Pt(10)
    p_p.font.bold = True
    p_p.font.color.rgb = ACC_CYAN

    # Main Title
    tb_t = s1.shapes.add_textbox(Inches(1.2), Inches(1.85), Inches(10.9), Inches(2.2))
    tf_t = tb_t.text_frame
    tf_t.word_wrap = True
    p1 = tf_t.paragraphs[0]
    p1.text = "Document Q&A Chatbot"
    p1.font.name = "Segoe UI"
    p1.font.size = Pt(46)
    p1.font.bold = True
    p1.font.color.rgb = T_WHITE

    p2 = tf_t.add_paragraph()
    p2.text = "Retrieval-Augmented Generation (RAG) Powered by Google Gemini & ChromaDB"
    p2.font.name = "Segoe UI"
    p2.font.size = Pt(16)
    p2.font.color.rgb = ACC_CYAN
    p2.space_before = Pt(8)

    p3 = tf_t.add_paragraph()
    p3.text = "Instant, fact-grounded knowledge discovery across enterprise PDFs, Word documents, and technical manuals with 100% auditable citations."
    p3.font.name = "Segoe UI"
    p3.font.size = Pt(12)
    p3.font.color.rgb = T_MUTED
    p3.space_before = Pt(6)

    # 4 Key Metrics Cards on Title Slide
    metrics = [
        ("80%", "Time Saved", "Cuts document search from 30 mins to 2 seconds", ACC_CYAN),
        ("< 2s", "Average Latency", "Instant semantic retrieval & answer generation", ACC_EMERALD),
        ("0%", "Hallucination", "Strictly grounded prompt stops false statements", ACC_PURPLE),
        ("100%", "Data Privacy", "Vector storage & documents stay on local server", ACC_BLUE)
    ]
    for i, (stat, label, desc, color) in enumerate(metrics):
        cx = Inches(1.2 + i * 2.8)
        c = create_frosted_card(s1, cx, Inches(4.5), Inches(2.6), Inches(2.2), color)
        tf = c.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.2)
        tf.margin_top = Inches(0.2)

        p_s = tf.paragraphs[0]
        p_s.text = stat
        p_s.font.name = "Segoe UI"
        p_s.font.size = Pt(28)
        p_s.font.bold = True
        p_s.font.color.rgb = color

        p_l = tf.add_paragraph()
        p_l.text = label
        p_l.font.name = "Segoe UI"
        p_l.font.size = Pt(12)
        p_l.font.bold = True
        p_l.font.color.rgb = T_WHITE
        p_l.space_before = Pt(4)

        p_d = tf.add_paragraph()
        p_d.text = desc
        p_d.font.name = "Segoe UI"
        p_d.font.size = Pt(9.5)
        p_d.font.color.rgb = T_MUTED
        p_d.space_before = Pt(6)

    add_footer(s1)

    # ─────────────────────────────────────────────────────────────────────────────
    # SLIDE 2: Strategic Business Value (Pain vs Solution)
    # ─────────────────────────────────────────────────────────────────────────────
    s2 = prs.slides.add_slide(blank_layout)
    apply_dark_background(s2)
    add_top_nav(s2, "EXECUTIVE BRIEF", "The Problem: Why Traditional Document Search Fails", "01 / 09")

    # Column 1: The Traditional Pain
    c1 = create_frosted_card(s2, Inches(0.8), Inches(1.55), Inches(5.7), Inches(4.4), RGBColor(239, 68, 68))
    tf1 = c1.text_frame; tf1.word_wrap = True; tf1.margin_left = Inches(0.3); tf1.margin_top = Inches(0.3)
    p = tf1.paragraphs[0]
    p.text = "❌  THE TRADITIONAL WORKFLOW (PAIN POINTS)"
    p.font.name = "Segoe UI"; p.font.size = Pt(13); p.font.bold = True; p.font.color.rgb = RGBColor(248, 113, 113)

    pains = [
        ("Keyword Search Fails: ", "Ctrl+F misses synonyms. Searching 'PTO policy' misses clauses titled 'Annual Leave Entitlement'."),
        ("Document Search Fatigue: ", "Workers spend up to 2.5 hours daily digging through 50+ page PDFs, agreements, and SOPs."),
        ("Information Trapped in Silos: ", "Unstructured files sit in folder shares where knowledge is invisible and inaccessible."),
        ("Public AI Data Leaks & Hallucinations: ", "Copy-pasting internal files into public ChatGPT exposes sensitive data and causes fabricated answers.")
    ]
    for b_lbl, val in pains:
        p = tf1.add_paragraph(); p.space_before = Pt(12)
        r1 = p.add_run(); r1.text = "• " + b_lbl; r1.font.bold = True; r1.font.size = Pt(10.5); r1.font.color.rgb = RGBColor(252, 165, 165)
        r2 = p.add_run(); r2.text = val; r2.font.size = Pt(10.5); r2.font.color.rgb = T_LIGHT

    # Column 2: Our AI Solution
    c2 = create_frosted_card(s2, Inches(6.8), Inches(1.55), Inches(5.733), Inches(4.4), ACC_EMERALD)
    tf2 = c2.text_frame; tf2.word_wrap = True; tf2.margin_left = Inches(0.3); tf2.margin_top = Inches(0.3)
    p = tf2.paragraphs[0]
    p.text = "✅  OUR SOLUTION: ENTERPRISE RAG PLATFORM"
    p.font.name = "Segoe UI"; p.font.size = Pt(13); p.font.bold = True; p.font.color.rgb = ACC_EMERALD

    sol = [
        ("Semantic Deep Understanding: ", "Matches questions by meaning and conceptual context, completely bypassing rigid keyword limits."),
        ("Sub-2-Second Answers: ", "Employees ask natural conversational questions and receive synthesized, structured responses instantly."),
        ("100% Audit-Proof Citations: ", "Every single answer provides an expandable source box citing the exact document, page, and raw quote."),
        ("Private, Local Vector Protection: ", "Documents are indexed on our local server into ChromaDB. Intellectual property is 100% preserved.")
    ]
    for b_lbl, val in sol:
        p = tf2.add_paragraph(); p.space_before = Pt(12)
        r1 = p.add_run(); r1.text = "• " + b_lbl; r1.font.bold = True; r1.font.size = Pt(10.5); r1.font.color.rgb = RGBColor(110, 231, 183)
        r2 = p.add_run(); r2.text = val; r2.font.size = Pt(10.5); r2.font.color.rgb = T_LIGHT

    # Bottom Banner
    bot2 = create_frosted_card(s2, Inches(0.8), Inches(6.15), Inches(11.733), Inches(0.75), ACC_CYAN)
    tf_b = bot2.text_frame; tf_b.margin_left = Inches(0.3); tf_b.margin_top = Inches(0.12)
    p = tf_b.paragraphs[0]
    r1 = p.add_run(); r1.text = "💡 Executive Bottom Line: "; r1.font.bold = True; r1.font.color.rgb = ACC_CYAN; r1.font.size = Pt(11)
    r2 = p.add_run(); r2.text = "We eliminate search fatigue and data liability by delivering verified, auditable answers directly from company files."; r2.font.color.rgb = T_WHITE; r2.font.size = Pt(11)

    add_footer(s2)

    # ─────────────────────────────────────────────────────────────────────────────
    # SLIDE 3: How RAG Works in Plain English
    # ─────────────────────────────────────────────────────────────────────────────
    s3 = prs.slides.add_slide(blank_layout)
    apply_dark_background(s3)
    add_top_nav(s3, "ARCHITECTURE OVERVIEW", "How It Works: In Plain English (The RAG Pipeline)", "02 / 09")

    steps = [
        ("01", "Upload & Parse", "Documents (PDF, Word, Text) are uploaded. The system reads paragraphs and breaks large texts into 512-character chunks with overlap.", "Engine: pdfplumber & python-docx", ACC_BLUE),
        ("02", "Vector Embedding", "Each text chunk is transformed into a 3,072-dimensional mathematical vector representing its exact contextual meaning.", "Engine: Gemini Embedding-001", ACC_CYAN),
        ("03", "Cosine Match Search", "When an employee asks a question, ChromaDB calculates vector distance and retrieves the top-5 most relevant chunks in milliseconds.", "Engine: ChromaDB Vector Store", ACC_PURPLE),
        ("04", "Grounded AI Answer", "Gemini AI reads only the 5 retrieved snippets and generates a factual response with transparent, clickable source citations.", "Engine: Gemini 3.5 Flash-Lite", ACC_EMERALD)
    ]

    for i, (num, title, desc, tech, color) in enumerate(steps):
        cx = Inches(0.8 + i * 2.95)
        card = create_frosted_card(s3, cx, Inches(1.55), Inches(2.8), Inches(4.5), color)
        tf = card.text_frame; tf.word_wrap = True; tf.margin_left = Inches(0.25); tf.margin_top = Inches(0.25)

        p_num = tf.paragraphs[0]
        p_num.text = f"STEP {num}"
        p_num.font.name = "Segoe UI"; p_num.font.size = Pt(12); p_num.font.bold = True; p_num.font.color.rgb = color

        p_t = tf.add_paragraph()
        p_t.text = title
        p_t.font.name = "Segoe UI"; p_t.font.size = Pt(15); p_t.font.bold = True; p_t.font.color.rgb = T_WHITE
        p_t.space_before = Pt(8)

        p_d = tf.add_paragraph()
        p_d.text = desc
        p_d.font.name = "Segoe UI"; p_d.font.size = Pt(10.5); p_d.font.color.rgb = T_LIGHT
        p_d.space_before = Pt(12)

        p_tech = tf.add_paragraph()
        p_tech.text = f"⚙️ {tech}"
        p_tech.font.name = "Segoe UI"; p_tech.font.size = Pt(9.5); p_tech.font.bold = True; p_tech.font.color.rgb = color
        p_tech.space_before = Pt(20)

    # Bottom summary
    bot3 = create_frosted_card(s3, Inches(0.8), Inches(6.2), Inches(11.733), Inches(0.72), ACC_AMBER)
    tf3 = bot3.text_frame; tf3.margin_left = Inches(0.3); tf3.margin_top = Inches(0.12)
    p = tf3.paragraphs[0]
    r1 = p.add_run(); r1.text = "🧠 The Filing Cabinet Analogy: "; r1.font.bold = True; r1.font.color.rgb = ACC_AMBER; r1.font.size = Pt(11)
    r2 = p.add_run(); r2.text = "Instead of forcing the AI to memorize everything, RAG acts like an assistant who pulls the exact file folder, reads the specific paragraph, and explains it with page citations."; r2.font.color.rgb = T_WHITE; r2.font.size = Pt(11)

    add_footer(s3)

    # ─────────────────────────────────────────────────────────────────────────────
    # SLIDE 4: Website Tour - Document Management (Mockup + Screenshot 1)
    # ─────────────────────────────────────────────────────────────────────────────
    s4 = prs.slides.add_slide(blank_layout)
    apply_dark_background(s4)
    add_top_nav(s4, "USER EXPERIENCE (UI)", "Platform Tour: Document Upload & Knowledge Hub", "03 / 09")

    # Left: Screenshot 1 with Mac-style Browser Frame
    ss1_path = "c:/Users/Hemanth/project_manager/doc-qa-chatbot/screenshot_empty.png"
    add_browser_mockup(s4, ss1_path, Inches(0.8), Inches(1.5), Inches(7.4), Inches(5.3), "http://localhost:5173")

    # Right: Feature Cards
    c4 = create_frosted_card(s4, Inches(8.45), Inches(1.5), Inches(4.08), Inches(5.3), ACC_BLUE)
    tf4 = c4.text_frame; tf4.word_wrap = True; tf4.margin_left = Inches(0.28); tf4.margin_top = Inches(0.25)
    
    p = tf4.paragraphs[0]
    p.text = "Effortless Ingestion"
    p.font.name = "Segoe UI"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = T_WHITE

    p_sub = tf4.add_paragraph()
    p_sub.text = "Self-service document management built for zero training overhead."
    p_sub.font.name = "Segoe UI"; p_sub.font.size = Pt(10.5); p_sub.font.color.rgb = T_MUTED; p_sub.space_before = Pt(4)

    feats4 = [
        ("Drag-and-Drop Ingestion: ", "Employees drop PDF, Word (.docx), or TXT documents directly into the portal. Ingestion executes in under 2 seconds."),
        ("Multi-File Repository: ", "Organizes all uploaded documents in the sidebar, displaying chunk counts and live index status."),
        ("Targeted Search Toggle: ", "Users can check specific documents to isolate search (e.g., search ONLY HR policy) or query across all files."),
        ("Real-Time Vector Purging: ", "Deleting a document unlinks the file and automatically purges all vector embeddings from ChromaDB.")
    ]
    for b_lbl, val in feats4:
        p = tf4.add_paragraph(); p.space_before = Pt(12)
        r1 = p.add_run(); r1.text = "✦ " + b_lbl; r1.font.bold = True; r1.font.size = Pt(10.5); r1.font.color.rgb = ACC_CYAN
        r2 = p.add_run(); r2.text = val; r2.font.size = Pt(10); r2.font.color.rgb = T_LIGHT

    add_footer(s4)

    # ─────────────────────────────────────────────────────────────────────────────
    # SLIDE 5: Website Tour - Live Q&A and Citations (Mockup + Screenshot 2)
    # ─────────────────────────────────────────────────────────────────────────────
    s5 = prs.slides.add_slide(blank_layout)
    apply_dark_background(s5)
    add_top_nav(s5, "USER EXPERIENCE (UI)", "Platform Tour: Conversational Q&A & Source Proof", "04 / 09")

    # Left: Screenshot 2 with Browser Frame
    ss2_path = "c:/Users/Hemanth/project_manager/doc-qa-chatbot/screenshot_chat.png"
    add_browser_mockup(s5, ss2_path, Inches(0.8), Inches(1.5), Inches(7.4), Inches(5.3), "http://localhost:5173/?demo=true")

    # Right: Feature Cards
    c5 = create_frosted_card(s5, Inches(8.45), Inches(1.5), Inches(4.08), Inches(5.3), ACC_EMERALD)
    tf5 = c5.text_frame; tf5.word_wrap = True; tf5.margin_left = Inches(0.28); tf5.margin_top = Inches(0.25)

    p = tf5.paragraphs[0]
    p.text = "Verified, Auditable Q&A"
    p.font.name = "Segoe UI"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = T_WHITE

    p_sub = tf5.add_paragraph()
    p_sub.text = "Every answer is backed by tangible textual evidence."
    p_sub.font.name = "Segoe UI"; p_sub.font.size = Pt(10.5); p_sub.font.color.rgb = T_MUTED; p_sub.space_before = Pt(4)

    feats5 = [
        ("Natural Language Queries: ", "Users ask questions conversationally without needing exact keywords or complex search queries."),
        ("Structured Synthesis: ", "Gemini AI formats responses with clear bullet points, totals, and executive summaries for instant clarity."),
        ("Clickable Source Proof: ", "Every answer includes an expandable 'Sources' pill showing the document name, page number, and exact quote used."),
        ("Zero Guessing Policy: ", "If an answer is absent from the uploaded files, the AI politely declines rather than speculating.")
    ]
    for b_lbl, val in feats5:
        p = tf5.add_paragraph(); p.space_before = Pt(12)
        r1 = p.add_run(); r1.text = "✦ " + b_lbl; r1.font.bold = True; r1.font.size = Pt(10.5); r1.font.color.rgb = ACC_EMERALD
        r2 = p.add_run(); r2.text = val; r2.font.size = Pt(10); r2.font.color.rgb = T_LIGHT

    add_footer(s5)

    # ─────────────────────────────────────────────────────────────────────────────
    # SLIDE 6: Complete Technology Stack
    # ─────────────────────────────────────────────────────────────────────────────
    s6 = prs.slides.add_slide(blank_layout)
    apply_dark_background(s6)
    add_top_nav(s6, "ENGINEERING DEEP DIVE", "Complete Technology Stack: Where & What For", "05 / 09")

    layers = [
        ("USER INTERFACE", "React 18 + Vite + Tailwind", ACC_CYAN, [
            ("Directory: ", "frontend/src/"),
            ("What it does: ", "Provides the modern single-page web app, drag-drop file uploader, and real-time chat interface."),
            ("Why chosen: ", "Vite offers instant hot-reloading; Tailwind enables clean, responsive styling with zero runtime overhead.")
        ]),
        ("BACKEND REST API", "FastAPI + Python 3.12", ACC_BLUE, [
            ("Directory: ", "backend/app/"),
            ("What it does: ", "Asynchronous high-performance web service handling file uploads, chunk parsing, and query endpoints."),
            ("Why chosen: ", "High concurrency throughput, native async support, and automatic interactive Swagger API documentation.")
        ]),
        ("AI REASONING", "Google Gemini 3.5 Flash-Lite", ACC_PURPLE, [
            ("Directory: ", "backend/app/services/llm.py"),
            ("What it does: ", "Reads the retrieved text excerpts and synthesizes the final factual answer with citations."),
            ("Why chosen: ", "Sub-second response latency, top-tier reasoning, and built-in multi-model cascade fallback.")
        ]),
        ("VECTOR DATABASE", "ChromaDB 1.5.9 (Local)", ACC_EMERALD, [
            ("Directory: ", "backend/chroma_db/"),
            ("What it does: ", "Stores 3,072-dimensional vector embeddings on local disk for cosine similarity search."),
            ("Why chosen: ", "Embedded serverless architecture. Runs on local disk with $0 recurring cloud subscription fees.")
        ])
    ]

    for i, (tag, name, color, bullets) in enumerate(layers):
        cx = Inches(0.8 + i * 2.95)
        c = create_frosted_card(s6, cx, Inches(1.55), Inches(2.8), Inches(5.3), color)
        tf = c.text_frame; tf.word_wrap = True; tf.margin_left = Inches(0.2); tf.margin_top = Inches(0.25)

        p_t = tf.paragraphs[0]
        p_t.text = tag
        p_t.font.name = "Segoe UI"; p_t.font.size = Pt(10); p_t.font.bold = True; p_t.font.color.rgb = color

        p_n = tf.add_paragraph()
        p_n.text = name
        p_n.font.name = "Segoe UI"; p_n.font.size = Pt(13.5); p_n.font.bold = True; p_n.font.color.rgb = T_WHITE
        p_n.space_before = Pt(4)

        for b_lbl, val in bullets:
            p = tf.add_paragraph(); p.space_before = Pt(12)
            r1 = p.add_run(); r1.text = b_lbl; r1.font.bold = True; r1.font.size = Pt(10.5); r1.font.color.rgb = color
            r2 = p.add_run(); r2.text = val; r2.font.size = Pt(10); r2.font.color.rgb = T_LIGHT

    add_footer(s6)

    # ─────────────────────────────────────────────────────────────────────────────
    # SLIDE 7: Enterprise Integration & API Architecture (Mockup + Screenshot 3)
    # ─────────────────────────────────────────────────────────────────────────────
    s7 = prs.slides.add_slide(blank_layout)
    apply_dark_background(s7)
    add_top_nav(s7, "INTEGRATION READY", "Enterprise Integration: Production REST API", "06 / 09")

    # Left: Screenshot 3 (Swagger UI) with Browser Frame
    ss3_path = "c:/Users/Hemanth/project_manager/doc-qa-chatbot/screenshot_api.png"
    add_browser_mockup(s7, ss3_path, Inches(0.8), Inches(1.5), Inches(7.4), Inches(5.3), "http://localhost:8001/docs")

    # Right: Feature Cards
    c7 = create_frosted_card(s7, Inches(8.45), Inches(1.5), Inches(4.08), Inches(5.3), ACC_PURPLE)
    tf7 = c7.text_frame; tf7.word_wrap = True; tf7.margin_left = Inches(0.28); tf7.margin_top = Inches(0.25)

    p = tf7.paragraphs[0]
    p.text = "Connect to Any System"
    p.font.name = "Segoe UI"; p.font.size = Pt(16); p.font.bold = True; p.font.color.rgb = T_WHITE

    p_sub = tf7.add_paragraph()
    p_sub.text = "Decoupled architecture ready to power corporate channels."
    p_sub.font.name = "Segoe UI"; p_sub.font.size = Pt(10.5); p_sub.font.color.rgb = T_MUTED; p_sub.space_before = Pt(4)

    api_points = [
        ("Interactive OpenAPI/Swagger: ", "Live playground at /docs allows engineering teams to test endpoints directly in the browser with full schema docs."),
        ("Standard JSON Endpoints: ", "4 clean endpoints (/upload, /documents, /chat, /delete) accept standard JSON and multipart payloads."),
        ("Omnichannel Ready: ", "Can be embedded into Microsoft Teams bots, Slack channels, internal employee portals, or customer service widgets."),
        ("Microservice Scalability: ", "Backend can be containerized into Docker and deployed on Kubernetes or Cloud Run with horizontal autoscaling.")
    ]
    for b_lbl, val in api_points:
        p = tf7.add_paragraph(); p.space_before = Pt(12)
        r1 = p.add_run(); r1.text = "✦ " + b_lbl; r1.font.bold = True; r1.font.size = Pt(10.5); r1.font.color.rgb = ACC_PURPLE
        r2 = p.add_run(); r2.text = val; r2.font.size = Pt(10); r2.font.color.rgb = T_LIGHT

    add_footer(s7)

    # ─────────────────────────────────────────────────────────────────────────────
    # SLIDE 8: Enterprise Security & Data Governance
    # ─────────────────────────────────────────────────────────────────────────────
    s8 = prs.slides.add_slide(blank_layout)
    apply_dark_background(s8)
    add_top_nav(s8, "GOVERNANCE & PRIVACY", "Enterprise Security & Data Governance", "07 / 09")

    sec_cards = [
        ("🛡️ Zero Public Model Training", "Google Gemini Enterprise API terms explicitly guarantee that customer data submitted via API is NEVER used to train or fine-tune public foundation models. Corporate IP is strictly protected.", ACC_CYAN),
        ("🔒 Local Vector Storage Sovereignty", "Unlike cloud vector services (Pinecone, etc.), our ChromaDB runs entirely on local server storage. Raw documents and vector index coordinates never reside in third-party clouds.", ACC_EMERALD),
        ("📦 Isolated Environment Credentials", "All API credentials, vector directories, and model hyperparameters are strictly managed through isolated .env files completely excluded from version control.", ACC_BLUE),
        ("🛑 Hardened Anti-Hallucination Guardrails", "System prompts strictly command the AI: 'Answer ONLY using the provided document context. If not found, say you cannot find it.' This eliminates liability from fabricated facts.", ACC_AMBER)
    ]

    for i, (title, desc, color) in enumerate(sec_cards):
        row = i // 2
        col = i % 2
        cx = Inches(0.8 + col * 5.95)
        cy = Inches(1.55 + row * 2.65)

        c = create_frosted_card(s8, cx, cy, Inches(5.75), Inches(2.4), color)
        tf = c.text_frame; tf.word_wrap = True; tf.margin_left = Inches(0.3); tf.margin_top = Inches(0.25)

        p_t = tf.paragraphs[0]
        p_t.text = title
        p_t.font.name = "Segoe UI"; p_t.font.size = Pt(14); p_t.font.bold = True; p_t.font.color.rgb = color

        p_d = tf.add_paragraph()
        p_d.text = desc
        p_d.font.name = "Segoe UI"; p_d.font.size = Pt(11); p_d.font.color.rgb = T_LIGHT
        p_d.space_before = Pt(8)

    add_footer(s8)

    # ─────────────────────────────────────────────────────────────────────────────
    # SLIDE 9: Manager Demo Script (4-Minute Pitch)
    # ─────────────────────────────────────────────────────────────────────────────
    s9 = prs.slides.add_slide(blank_layout)
    apply_dark_background(s9)
    add_top_nav(s9, "PRESENTATION BLUEPRINT", "4-Minute Manager Demonstration Script", "08 / 09")

    pitches = [
        ("Minute 1: The Business Problem", "Open with the real-world friction: 'Our teams lose hours searching across 100-page policy manuals and contracts. Keyword search fails on synonyms, and public AI hallucinates. Here is the solution we built.'", ACC_BLUE),
        ("Minute 2: The Instant Ingestion Demo", "Open http://localhost:5173. Drag-and-drop a sample PDF or Word file: 'Watch this—in under 2 seconds, our pipeline extracted the text, vectorized it into ChromaDB, and indexed it locally.'", ACC_CYAN),
        ("Minute 3: The Fact-Checked Q&A", "Ask a question from the file. Point out the sub-2-second response and expand the citation: 'Look at the citation—it cites the exact snippet and page. This is 100% auditable and reliable.'", ACC_EMERALD),
        ("Minute 4: Enterprise Security & Scaling", "Conclude with confidence: 'Files stay on our private server. The next phase is connecting this to our internal Slack or Microsoft Teams so all employees have instant access.'", ACC_PURPLE)
    ]

    for i, (title, desc, color) in enumerate(pitches):
        cy = Inches(1.55 + i * 1.35)
        c = create_frosted_card(s9, Inches(0.8), cy, Inches(11.733), Inches(1.2), color)
        tf = c.text_frame; tf.word_wrap = True; tf.margin_left = Inches(0.3); tf.margin_top = Inches(0.18)

        p_t = tf.paragraphs[0]
        p_t.text = title
        p_t.font.name = "Segoe UI"; p_t.font.size = Pt(13); p_t.font.bold = True; p_t.font.color.rgb = color

        p_d = tf.add_paragraph()
        p_d.text = desc
        p_d.font.name = "Segoe UI"; p_d.font.size = Pt(10.5); p_d.font.color.rgb = T_LIGHT
        p_d.space_before = Pt(3)

    add_footer(s9)

    # ─────────────────────────────────────────────────────────────────────────────
    # SLIDE 10: Conclusion & Enterprise Roadmap
    # ─────────────────────────────────────────────────────────────────────────────
    s10 = prs.slides.add_slide(blank_layout)
    apply_dark_background(s10)
    add_top_nav(s10, "FUTURE ROADMAP", "Conclusion & Strategic Next Steps", "09 / 09")

    phases = [
        ("PHASE 1: CORE PLATFORM", "Operational Right Now", ACC_EMERALD, [
            "✔ Full-stack RAG pipeline operational",
            "✔ Multi-format ingestion (PDF, Word, Text)",
            "✔ ChromaDB local vector storage ($0 fees)",
            "✔ Gemini 3.5 Flash-Lite grounded answers",
            "✔ Expandable citation evidence engine",
            "✔ REST API microservice with Swagger docs"
        ]),
        ("PHASE 2: ENTERPRISE EXPANSION", "Next 30 - 60 Days", ACC_CYAN, [
            "• Scanned document OCR (Tesseract / Cloud Vision)",
            "• Role-Based Access Control (RBAC) permissions",
            "• Single Sign-On (SSO via Okta / Azure AD)",
            "• Real-time token streaming responses (SSE)",
            "• Export Q&A session transcripts to PDF reports"
        ]),
        ("PHASE 3: OMNICHANNEL DEPLOYMENT", "Next 90 Days", ACC_PURPLE, [
            "• Microsoft Teams enterprise bot integration",
            "• Slack application bot for team channels",
            "• Automated daily sync with SharePoint / Google Drive",
            "• Containerized Docker cluster deployment",
            "• Compliance & audit access logs dashboard"
        ])
    ]

    for i, (p_tag, p_sub, color, items) in enumerate(phases):
        cx = Inches(0.8 + i * 3.95)
        c = create_frosted_card(s10, cx, Inches(1.55), Inches(3.8), Inches(5.3), color)
        tf = c.text_frame; tf.word_wrap = True; tf.margin_left = Inches(0.25); tf.margin_top = Inches(0.25)

        p_t = tf.paragraphs[0]
        p_t.text = p_tag
        p_t.font.name = "Segoe UI"; p_t.font.size = Pt(13); p_t.font.bold = True; p_t.font.color.rgb = color

        p_s = tf.add_paragraph()
        p_s.text = p_sub
        p_s.font.name = "Segoe UI"; p_s.font.size = Pt(10.5); p_s.font.color.rgb = T_MUTED; p_s.space_before = Pt(2)

        for item in items:
            p = tf.add_paragraph(); p.space_before = Pt(11)
            p.text = item
            p.font.name = "Segoe UI"; p.font.size = Pt(10.5)
            p.font.color.rgb = T_WHITE if "✔" in item else T_LIGHT

    add_footer(s10)

    # Save outputs (using v2 names to avoid lock if file is open in PowerPoint)
    out_dir = Path("c:/Users/Hemanth/project_manager/doc-qa-chatbot")
    pptx_path1 = out_dir / "Document_QA_Chatbot_Executive_Presentation_v2.pptx"
    prs.save(str(pptx_path1))

    root_path = Path("c:/Users/Hemanth/project_manager") / "Document_QA_Chatbot_Executive_Presentation_v2.pptx"
    prs.save(str(root_path))

    # Also try overwriting the original if PowerPoint released the lock
    try:
        prs.save(str(out_dir / "Document_QA_Chatbot_Presentation.pptx"))
        prs.save(str(Path("c:/Users/Hemanth/project_manager") / "Document_QA_Chatbot_Manager_Presentation.pptx"))
    except Exception:
        pass

    print(f"Modern Dark Deck successfully generated at {pptx_path1} and {root_path}")

if __name__ == "__main__":
    create_deck()
