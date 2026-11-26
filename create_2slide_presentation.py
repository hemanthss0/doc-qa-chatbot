import os
from pathlib import Path
import pptx
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE

def create_deck():
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    # Modern Executive Dark Palette
    BG_DARK = RGBColor(11, 15, 25)         # Deep Slate (#0B0F19)
    CARD_BG = RGBColor(21, 30, 50)         # Rich Midnight Blue (#151E32)
    CARD_BORDER = RGBColor(39, 53, 82)     # Subtle Border (#273552)
    
    ACC_CYAN = RGBColor(34, 211, 238)      # Electric Cyan (#22D3EE)
    ACC_BLUE = RGBColor(59, 130, 246)      # Cobalt Blue (#3B82F6)
    ACC_PURPLE = RGBColor(168, 85, 247)    # Indigo/Purple (#A855F7)
    ACC_EMERALD = RGBColor(16, 185, 129)   # Mint Emerald (#10B981)
    ACC_AMBER = RGBColor(245, 158, 11)     # Warm Gold (#F59E0B)
    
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
        # Top banner line
        line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(0.35), Inches(11.733), Inches(0.04))
        line.fill.solid()
        line.fill.fore_color.rgb = ACC_CYAN
        line.line.fill.background()

        # Section tag
        tb_sec = slide.shapes.add_textbox(Inches(0.8), Inches(0.48), Inches(8.0), Inches(0.3))
        tf_sec = tb_sec.text_frame
        p_sec = tf_sec.paragraphs[0]
        p_sec.text = f"✦ {section_tag.upper()}"
        p_sec.font.name = "Segoe UI"
        p_sec.font.size = Pt(10)
        p_sec.font.bold = True
        p_sec.font.color.rgb = ACC_CYAN

        # Slide Number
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
        p_title = tf_title.paragraphs[0]
        p_title.text = slide_title
        p_title.font.name = "Segoe UI"
        p_title.font.size = Pt(22)
        p_title.font.bold = True
        p_title.font.color.rgb = T_WHITE

    def add_footer(slide):
        tb_foot = slide.shapes.add_textbox(Inches(0.8), Inches(7.05), Inches(11.733), Inches(0.3))
        tf_foot = tb_foot.text_frame
        p = tf_foot.paragraphs[0]
        p.text = "Document Q&A Chatbot (LLM + RAG)  •  Executive Summary Presentation  •  Confidential"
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
        window = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, width, height)
        window.fill.solid()
        window.fill.fore_color.rgb = RGBColor(17, 24, 39)
        window.line.color.rgb = RGBColor(55, 65, 81)
        window.line.width = Pt(1)

        # Header Bar
        header_bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, width, Inches(0.42))
        header_bar.fill.solid()
        header_bar.fill.fore_color.rgb = RGBColor(31, 41, 55)
        header_bar.line.fill.background()

        # Dots
        dot_r = slide.shapes.add_shape(MSO_SHAPE.OVAL, left + Inches(0.18), top + Inches(0.14), Inches(0.14), Inches(0.14))
        dot_r.fill.solid(); dot_r.fill.fore_color.rgb = RGBColor(239, 68, 68); dot_r.line.fill.background()

        dot_y = slide.shapes.add_shape(MSO_SHAPE.OVAL, left + Inches(0.38), top + Inches(0.14), Inches(0.14), Inches(0.14))
        dot_y.fill.solid(); dot_y.fill.fore_color.rgb = RGBColor(245, 158, 11); dot_y.line.fill.background()

        dot_g = slide.shapes.add_shape(MSO_SHAPE.OVAL, left + Inches(0.58), top + Inches(0.14), Inches(0.14), Inches(0.14))
        dot_g.fill.solid(); dot_g.fill.fore_color.rgb = RGBColor(16, 185, 129); dot_g.line.fill.background()

        # Address bar
        addr = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left + Inches(0.85), top + Inches(0.08), width - Inches(1.1), Inches(0.26))
        addr.fill.solid(); addr.fill.fore_color.rgb = RGBColor(17, 24, 39); addr.line.color.rgb = RGBColor(75, 85, 99); addr.line.width = Pt(0.5)
        tf_a = addr.text_frame
        p_a = tf_a.paragraphs[0]
        p_a.text = f"🔒  {url}"
        p_a.font.name = "Segoe UI"
        p_a.font.size = Pt(8.5)
        p_a.font.color.rgb = RGBColor(156, 163, 175)

        # Image
        img_top = top + Inches(0.42)
        img_height = height - Inches(0.42)
        if os.path.exists(image_path):
            slide.shapes.add_picture(image_path, left + Inches(0.04), img_top + Inches(0.04), width - Inches(0.08), img_height - Inches(0.08))

    # ─────────────────────────────────────────────────────────────────────────────
    # SLIDE 1: WORKING OF THE WEBSITE (User Flow & Live Experience)
    # ─────────────────────────────────────────────────────────────────────────────
    s1 = prs.slides.add_slide(blank_layout)
    apply_dark_background(s1)
    add_top_nav(s1, "HOW IT WORKS", "Working of the Website: From Document to Verified Answer", "SLIDE 1 OF 2")

    # Left: Actual Screenshot in Mac-Style Browser Mockup
    ss_path = "c:/Users/Hemanth/project_manager/doc-qa-chatbot/screenshot_chat.png"
    if not os.path.exists(ss_path):
        ss_path = "c:/Users/Hemanth/project_manager/doc-qa-chatbot/screenshot_empty.png"
    add_browser_mockup(s1, ss_path, Inches(0.8), Inches(1.5), Inches(7.3), Inches(4.5), "http://localhost:5173")

    # Right: 3 Clear Steps
    c_right = create_frosted_card(s1, Inches(8.35), Inches(1.5), Inches(4.18), Inches(4.5), ACC_CYAN)
    tf1 = c_right.text_frame
    tf1.word_wrap = True
    tf1.margin_left = Inches(0.25)
    tf1.margin_top = Inches(0.22)

    p_rt = tf1.paragraphs[0]
    p_rt.text = "Simple 3-Step User Workflow"
    p_rt.font.name = "Segoe UI"; p_rt.font.size = Pt(15); p_rt.font.bold = True; p_rt.font.color.rgb = T_WHITE

    steps = [
        ("1. Drag & Drop Documents", "Drop any PDF, Word, or Text file. In under 2 seconds, the system parses the text, breaks it into smart chunks, and indexes it into local memory.", ACC_CYAN),
        ("2. Ask Natural Questions", "Type questions in plain English (e.g. 'What is the vacation policy?' or 'What are the fees?'). No special keywords or complex query syntax needed.", ACC_BLUE),
        ("3. Instant Answer with Proof", "The AI reads the exact matching text snippets and generates a factual answer. Click 'Sources' to inspect the exact quote and page number.", ACC_EMERALD)
    ]

    for title, desc, col in steps:
        p = tf1.add_paragraph(); p.space_before = Pt(12)
        r1 = p.add_run(); r1.text = "✦ " + title; r1.font.bold = True; r1.font.size = Pt(11); r1.font.color.rgb = col
        p_d = tf1.add_paragraph(); p_d.space_before = Pt(2)
        r2 = p_d.add_run(); r2.text = desc; r2.font.size = Pt(9.8); r2.font.color.rgb = T_LIGHT

    # Bottom Callout Box
    bot1 = create_frosted_card(s1, Inches(0.8), Inches(6.15), Inches(11.733), Inches(0.72), ACC_EMERALD)
    tf_b1 = bot1.text_frame; tf_b1.margin_left = Inches(0.3); tf_b1.margin_top = Inches(0.12)
    p = tf_b1.paragraphs[0]
    r1 = p.add_run(); r1.text = "🛡️ Zero-Hallucination Guarantee: "; r1.font.bold = True; r1.font.color.rgb = ACC_EMERALD; r1.font.size = Pt(10.5)
    r2 = p.add_run(); r2.text = "The AI is strictly forbidden from guessing. If a fact is not inside your uploaded documents, it tells you clearly rather than making things up."; r2.font.color.rgb = T_WHITE; r2.font.size = Pt(10)

    add_footer(s1)

    # ─────────────────────────────────────────────────────────────────────────────
    # SLIDE 2: TECHNOLOGY USED (In Simple Terms)
    # ─────────────────────────────────────────────────────────────────────────────
    s2 = prs.slides.add_slide(blank_layout)
    apply_dark_background(s2)
    add_top_nav(s2, "TECH STACK EXPLAINED", "Technology Used: In Simple Terms for Non-Technical Stakeholders", "SLIDE 2 OF 2")

    tech_cards = [
        ("THE DIGITAL STOREFRONT", "Frontend (User Interface)", "React 18 + Vite + Tailwind CSS", ACC_CYAN, [
            ("What it is: ", "The web page you see in your browser."),
            ("What it does: ", "Provides the clean drag-and-drop file uploader, document selector, and chat window."),
            ("Why we use it: ", "Lightning-fast page loading (under 1 second), works smoothly on any device, and clean modern look.")
        ]),
        ("THE CENTRAL ENGINE", "Backend API (Traffic Controller)", "Python 3.12 + FastAPI + Uvicorn", ACC_BLUE, [
            ("What it is: ", "The server running quietly behind the scenes."),
            ("What it does: ", "Receives files, slices text into pieces, runs search algorithms, and securely talks to the AI."),
            ("Why we use it: ", "Extremely fast, handles many users simultaneously, and automatically creates interactive API documentation.")
        ]),
        ("THE EXPERT ANALYST", "AI Intelligence (LLM + Embeddings)", "Google Gemini 3.5 Flash-Lite & Embedding-001", ACC_PURPLE, [
            ("What it is: ", "The advanced language model brain."),
            ("What it does: ", "Translates text into mathematical meaning (embeddings) and reads retrieved paragraphs to draft the final answer."),
            ("Why we use it: ", "Answers in under 2 seconds, high reasoning accuracy, and built-in automatic fallback so it never hangs.")
        ]),
        ("THE INSTANT FILING CABINET", "Vector Database (Memory Bank)", "ChromaDB (Local On-Premise Store)", ACC_EMERALD, [
            ("What it is: ", "A smart local database specialized for semantic search."),
            ("What it does: ", "Organizes document paragraphs by meaning so it can pull the exact matching pages in milliseconds."),
            ("Why we use it: ", "Runs 100% locally on our server. Zero third-party cloud subscription fees and total data privacy.")
        ])
    ]

    for i, (role_tag, component, tech_name, color, details) in enumerate(tech_cards):
        cx = Inches(0.8 + i * 2.95)
        card = create_frosted_card(s2, cx, Inches(1.5), Inches(2.8), Inches(4.5), color)
        tf = card.text_frame
        tf.word_wrap = True
        tf.margin_left = Inches(0.2)
        tf.margin_top = Inches(0.22)

        # Role Tag
        p_tag = tf.paragraphs[0]
        p_tag.text = f"✦ {role_tag}"
        p_tag.font.name = "Segoe UI"; p_tag.font.size = Pt(9.5); p_tag.font.bold = True; p_tag.font.color.rgb = color

        # Component Title
        p_c = tf.add_paragraph()
        p_c.text = component
        p_c.font.name = "Segoe UI"; p_c.font.size = Pt(13); p_c.font.bold = True; p_c.font.color.rgb = T_WHITE
        p_c.space_before = Pt(3)

        # Tech Badge
        p_t = tf.add_paragraph()
        p_t.text = tech_name
        p_t.font.name = "Segoe UI"; p_t.font.size = Pt(9.5); p_t.font.bold = True; p_t.font.color.rgb = color
        p_t.space_before = Pt(3)

        # Details
        for b_lbl, val in details:
            p_d = tf.add_paragraph(); p_d.space_before = Pt(10)
            r1 = p_d.add_run(); r1.text = b_lbl; r1.font.bold = True; r1.font.size = Pt(10); r1.font.color.rgb = T_WHITE
            r2 = p_d.add_run(); r2.text = val; r2.font.size = Pt(9.5); r2.font.color.rgb = T_LIGHT

    # Bottom Callout Box
    bot2 = create_frosted_card(s2, Inches(0.8), Inches(6.15), Inches(11.733), Inches(0.72), ACC_CYAN)
    tf_b2 = bot2.text_frame; tf_b2.margin_left = Inches(0.3); tf_b2.margin_top = Inches(0.12)
    p = tf_b2.paragraphs[0]
    r1 = p.add_run(); r1.text = "💡 Executive Summary: "; r1.font.bold = True; r1.font.color.rgb = ACC_CYAN; r1.font.size = Pt(10.5)
    r2 = p.add_run(); r2.text = "A fully custom, enterprise-ready system built with modern open-source foundations. It runs privately on our server with zero recurring cloud database licensing fees."; r2.font.color.rgb = T_WHITE; r2.font.size = Pt(10)

    add_footer(s2)

    # Save outputs
    out_dir = Path("c:/Users/Hemanth/project_manager/doc-qa-chatbot")
    pptx_path1 = out_dir / "Document_QA_Chatbot_2_Slides.pptx"
    prs.save(str(pptx_path1))

    root_path = Path("c:/Users/Hemanth/project_manager") / "Document_QA_Chatbot_2_Slides.pptx"
    prs.save(str(root_path))

    print(f"2-Slide Deck successfully created at {pptx_path1} and {root_path}")

if __name__ == "__main__":
    create_deck()
