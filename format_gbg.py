#!/usr/bin/env python3
# ============================================================================
# format_gbg.py — Göteborgs Stad Template Formatter (Windows EXE version)
# ============================================================================
#
# Applicerar Göteborgs Stads grafiska profil (Grundskoleförvaltningen) på
# PowerPoint- eller Word-dokument.
#
# Kan köras direkt med Python eller kompileras till .exe med PyInstaller.
#
# Krav (pip install):
#   pip install python-pptx python-docx Pillow
#
# Kompilera till .exe:
#   pip install pyinstaller
#   pyinstaller --onefile --windowed --name "FormatGBG" --icon=icon.ico format_gbg.py
#
# ============================================================================

import os
import sys
import re
import threading
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext
from io import BytesIO

# ── Config: Göteborgs Stad design tokens ────────────────────────────────────
CONFIG = {
    "colors": {
        "blue": "0077B3",
        "black": "1A1A1A",
        "gray": "4D4D4D",
        "lightGray": "F5F5F5",
        "white": "FFFFFF",
        "green": "2E7D32",
        "yellow": "F9A825",
        "red": "C62828",
    },
    "font": "Arial",
    "tagline": "H\u00e5llbar stad \u2013 \u00f6ppen f\u00f6r v\u00e4rlden",
    "org": "Grundskolef\u00f6rvaltningen",
    "docx": {
        "pageWidth": 11906,   # A4 width in twips
        "pageHeight": 16838,  # A4 height in twips
        "marginTop": 1418,
        "marginBottom": 1418,
        "marginLeft": 1418,
        "marginRight": 2552,  # Asymmetric right margin (45mm)
    },
}


def resource_path(filename):
    """Get path to a resource, works for dev and PyInstaller."""
    if hasattr(sys, "_MEIPASS"):
        return os.path.join(sys._MEIPASS, filename)
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), filename)


def find_logo():
    """Search for the Göteborg logo in common locations."""
    candidates = [
        resource_path("goteborg_logo.png"),
        os.path.join(os.getcwd(), "goteborg_logo.png"),
    ]
    # Also check next to the executable
    if getattr(sys, "frozen", False):
        candidates.insert(0, os.path.join(os.path.dirname(sys.executable), "goteborg_logo.png"))

    for p in candidates:
        if os.path.isfile(p):
            return p
    return None


# ============================================================================
# PPTX CONTENT EXTRACTION (pure Python, no external tools)
# ============================================================================
def extract_pptx_content(input_path):
    """Extract text content from a PPTX file using python-pptx."""
    from pptx import Presentation
    from pptx.util import Inches, Pt

    prs = Presentation(input_path)
    slides = []

    for idx, slide in enumerate(prs.slides):
        lines = []
        for shape in slide.shapes:
            if shape.has_text_frame:
                for paragraph in shape.text_frame.paragraphs:
                    text = paragraph.text.strip()
                    if text:
                        lines.append(text)
            elif shape.has_table:
                for row in shape.table.rows:
                    row_text = " | ".join(cell.text.strip() for cell in row.cells)
                    if row_text.strip().replace("|", "").strip():
                        lines.append(row_text)

        if lines:
            slides.append({
                "index": idx,
                "number": idx + 1,
                "lines": lines,
                "fullText": " ".join(lines),
            })

    return slides


def classify_slide(slide):
    """Detect slide type based on content."""
    text_lower = slide["fullText"].lower()
    line_count = len(slide["lines"])
    has_bullets = any(
        re.match(r'^[\u2022\-\*]', l.strip()) or re.match(r'^\d+[\.\)]', l.strip())
        for l in slide["lines"]
    )

    if line_count <= 4 and (
        "tack" in text_lower or
        "fr\u00e5gor" in text_lower or
        slide["index"] == 0
    ):
        return "title"

    if line_count <= 4 and not has_bullets:
        return "section"

    return "content"


# ============================================================================
# PPTX FORMATTER
# ============================================================================
def format_pptx(input_path, output_path, log_fn=print):
    """Format a PPTX file with Göteborgs Stad branding."""
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN

    log_fn("L\u00e4ser inneh\u00e5ll fr\u00e5n presentationen...")
    slides = extract_pptx_content(input_path)
    log_fn(f"Hittade {len(slides)} slides")

    log_fn("Bygger ny presentation med G\u00f6teborgs Stads profil...")
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(5.625)

    # Blank layout
    blank_layout = prs.slide_layouts[6]  # Blank

    logo_path = find_logo()

    def hex_to_rgb(hex_str):
        return RGBColor(int(hex_str[0:2], 16), int(hex_str[2:4], 16), int(hex_str[4:6], 16))

    for slide_data in slides:
        slide_type = classify_slide(slide_data)
        s = prs.slides.add_slide(blank_layout)

        if slide_type == "section":
            # Blue background section slide
            from pptx.util import Inches
            shape = s.shapes.add_shape(
                1,  # MSO_SHAPE.RECTANGLE
                Inches(0), Inches(0), Inches(10), Inches(5.625)
            )
            shape.fill.solid()
            shape.fill.fore_color.rgb = hex_to_rgb(CONFIG["colors"]["blue"])
            shape.line.fill.background()

            # Tagline
            txBox = s.shapes.add_textbox(Inches(0.5), Inches(0.2), Inches(6), Inches(0.3))
            tf = txBox.text_frame
            p = tf.paragraphs[0]
            p.text = CONFIG["tagline"]
            run = p.runs[0]
            run.font.size = Pt(8)
            run.font.name = CONFIG["font"]
            run.font.color.rgb = hex_to_rgb(CONFIG["colors"]["white"])

            # Logo
            if logo_path:
                s.shapes.add_picture(logo_path, Inches(8.6), Inches(0.12), Inches(1.13), Inches(0.38))

            # Title
            title = slide_data["lines"][0] if slide_data["lines"] else ""
            txBox = s.shapes.add_textbox(Inches(0.8), Inches(1.8), Inches(8.4), Inches(1.2))
            tf = txBox.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = title
            run = p.runs[0]
            run.font.size = Pt(32)
            run.font.name = CONFIG["font"]
            run.font.bold = True
            run.font.color.rgb = hex_to_rgb(CONFIG["colors"]["white"])

            # Subtitle
            subtitle_lines = slide_data["lines"][1:]
            if subtitle_lines:
                txBox = s.shapes.add_textbox(Inches(0.8), Inches(3.1), Inches(8.4), Inches(1))
                tf = txBox.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.text = "\n".join(subtitle_lines)
                run = p.runs[0]
                run.font.size = Pt(16)
                run.font.name = CONFIG["font"]
                run.font.color.rgb = hex_to_rgb(CONFIG["colors"]["white"])

        elif slide_type == "title":
            # Title/closing slide
            if logo_path:
                s.shapes.add_picture(logo_path, Inches(8.6), Inches(0.12), Inches(1.13), Inches(0.38))

            title = slide_data["lines"][0] if slide_data["lines"] else ""
            txBox = s.shapes.add_textbox(Inches(0.8), Inches(1.5), Inches(8.4), Inches(1.5))
            tf = txBox.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = title
            run = p.runs[0]
            run.font.size = Pt(36)
            run.font.name = CONFIG["font"]
            run.font.bold = True
            run.font.color.rgb = hex_to_rgb(CONFIG["colors"]["black"])

            rest = slide_data["lines"][1:]
            if rest:
                txBox = s.shapes.add_textbox(Inches(0.8), Inches(3.2), Inches(8.4), Inches(1.5))
                tf = txBox.text_frame
                tf.word_wrap = True
                p = tf.paragraphs[0]
                p.text = "\n".join(rest)
                run = p.runs[0]
                run.font.size = Pt(16)
                run.font.name = CONFIG["font"]
                run.font.color.rgb = hex_to_rgb(CONFIG["colors"]["gray"])

            # Footer
            txBox = s.shapes.add_textbox(Inches(0.4), Inches(5.2), Inches(6), Inches(0.35))
            tf = txBox.text_frame
            p = tf.paragraphs[0]
            p.text = CONFIG["tagline"]
            run = p.runs[0]
            run.font.size = Pt(8)
            run.font.name = CONFIG["font"]
            run.font.color.rgb = hex_to_rgb(CONFIG["colors"]["gray"])

        else:
            # Content slide
            if logo_path:
                s.shapes.add_picture(logo_path, Inches(8.6), Inches(0.12), Inches(1.13), Inches(0.38))

            # Title
            title = slide_data["lines"][0] if slide_data["lines"] else ""
            txBox = s.shapes.add_textbox(Inches(0.5), Inches(0.55), Inches(8), Inches(0.65))
            tf = txBox.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = title
            run = p.runs[0]
            run.font.size = Pt(24)
            run.font.name = CONFIG["font"]
            run.font.bold = True
            run.font.color.rgb = hex_to_rgb(CONFIG["colors"]["black"])

            # Body content
            body_lines = [l for l in slide_data["lines"][1:] if l.strip()]
            if body_lines:
                txBox = s.shapes.add_textbox(Inches(0.5), Inches(1.4), Inches(9), Inches(3.6))
                tf = txBox.text_frame
                tf.word_wrap = True

                for i, line in enumerate(body_lines):
                    is_bullet = bool(re.match(r'^[\u2022\-\*]\s*', line) or re.match(r'^\d+[\.\)]\s*', line))
                    clean_line = re.sub(r'^[\u2022\-\*]\s*', '', line)
                    clean_line = re.sub(r'^\d+[\.\)]\s*', '', clean_line)

                    if i == 0:
                        p = tf.paragraphs[0]
                    else:
                        p = tf.add_paragraph()

                    display_text = ("\u2022 " + clean_line) if is_bullet else clean_line
                    p.text = display_text
                    run = p.runs[0]
                    run.font.size = Pt(12)
                    run.font.name = CONFIG["font"]
                    run.font.color.rgb = hex_to_rgb(CONFIG["colors"]["black"])

            # Footer
            txBox = s.shapes.add_textbox(Inches(0.4), Inches(5.2), Inches(6), Inches(0.35))
            tf = txBox.text_frame
            p = tf.paragraphs[0]
            p.text = CONFIG["tagline"]
            run = p.runs[0]
            run.font.size = Pt(8)
            run.font.name = CONFIG["font"]
            run.font.color.rgb = hex_to_rgb(CONFIG["colors"]["gray"])

    prs.save(output_path)
    log_fn(f"Presentation sparad: {output_path}")


# ============================================================================
# DOCX CONTENT EXTRACTION (pure Python, no external tools)
# ============================================================================
def extract_docx_content(input_path):
    """Extract structured content from a DOCX file using python-docx."""
    from docx import Document

    doc = Document(input_path)
    sections = []

    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue

        style_name = (para.style.name or "").lower()

        # Detect heading level from style
        if "heading 1" in style_name:
            sections.append({"type": "h1", "text": text})
        elif "heading 2" in style_name:
            sections.append({"type": "h2", "text": text})
        elif "heading 3" in style_name:
            sections.append({"type": "h3", "text": text})
        elif "heading 4" in style_name:
            sections.append({"type": "h4", "text": text})
        elif "list bullet" in style_name or re.match(r'^[\u2022\-\*]\s+', text):
            clean = re.sub(r'^[\u2022\-\*]\s+', '', text)
            sections.append({"type": "bullet", "text": clean})
        elif "list number" in style_name or re.match(r'^\d+[\.\)]\s+', text):
            clean = re.sub(r'^\d+[\.\)]\s+', '', text)
            sections.append({"type": "numbered", "text": clean})
        else:
            sections.append({"type": "body", "text": text})

    # Also extract content from tables
    for table in doc.tables:
        for row in table.rows:
            row_text = " | ".join(cell.text.strip() for cell in row.cells)
            if row_text.strip().replace("|", "").strip():
                sections.append({"type": "body", "text": row_text})

    return sections


# ============================================================================
# DOCX FORMATTER
# ============================================================================
def format_docx(input_path, output_path, log_fn=print):
    """Format a DOCX file with Göteborgs Stad branding."""
    from docx import Document
    from docx.shared import Pt, Twips, Inches, RGBColor, Cm
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.enum.table import WD_TABLE_ALIGNMENT
    from docx.oxml.ns import qn, nsdecls
    from docx.oxml import parse_xml

    log_fn("L\u00e4ser inneh\u00e5ll fr\u00e5n dokumentet...")
    sections_data = extract_docx_content(input_path)
    log_fn(f"Hittade {len(sections_data)} element")

    log_fn("Bygger nytt dokument med G\u00f6teborgs Stads profil...")

    doc = Document()

    # ── Page setup ──
    section = doc.sections[0]
    section.page_width = Twips(CONFIG["docx"]["pageWidth"])
    section.page_height = Twips(CONFIG["docx"]["pageHeight"])
    section.top_margin = Twips(CONFIG["docx"]["marginTop"])
    section.bottom_margin = Twips(CONFIG["docx"]["marginBottom"])
    section.left_margin = Twips(CONFIG["docx"]["marginLeft"])
    section.right_margin = Twips(CONFIG["docx"]["marginRight"])
    section.header_distance = Twips(737)
    section.footer_distance = Twips(284)

    # ── Default font ──
    style = doc.styles["Normal"]
    font = style.font
    font.name = "Times New Roman"
    font.size = Pt(11)
    style.paragraph_format.space_after = Pt(8)
    style.paragraph_format.line_spacing = 1.15

    # ── Heading styles ──
    heading_configs = {
        "Heading 1": {"font_name": CONFIG["font"], "size": Pt(25), "bold": True, "color": RGBColor(0x0D, 0x0D, 0x0D), "space_before": Pt(25), "space_after": Pt(0)},
        "Heading 2": {"font_name": CONFIG["font"], "size": Pt(17), "bold": True, "color": RGBColor(0x0D, 0x0D, 0x0D), "space_before": Pt(24), "space_after": Pt(6)},
        "Heading 3": {"font_name": CONFIG["font"], "size": Pt(13), "bold": True, "color": RGBColor(0x0D, 0x0D, 0x0D), "space_before": Pt(20), "space_after": Pt(6)},
        "Heading 4": {"font_name": CONFIG["font"], "size": Pt(11), "bold": False, "italic": True, "color": RGBColor(0x0D, 0x0D, 0x0D), "space_before": Pt(18), "space_after": Pt(6)},
    }

    for style_name, cfg in heading_configs.items():
        try:
            h_style = doc.styles[style_name]
        except KeyError:
            h_style = doc.styles.add_style(style_name, 1)  # WD_STYLE_TYPE.PARAGRAPH = 1
        h_style.font.name = cfg["font_name"]
        h_style.font.size = cfg["size"]
        h_style.font.bold = cfg["bold"]
        h_style.font.color.rgb = cfg["color"]
        if cfg.get("italic"):
            h_style.font.italic = True
        h_style.paragraph_format.space_before = cfg["space_before"]
        h_style.paragraph_format.space_after = cfg["space_after"]
        h_style.paragraph_format.keep_with_next = True

    # ── List styles ──
    list_style_name = "List Bullet"
    try:
        doc.styles[list_style_name]
    except KeyError:
        pass  # Use default if exists

    # ── Header ──
    header = section.header
    header.is_linked_to_previous = False

    # Clear existing header content
    for p in header.paragraphs:
        p.clear()

    # Create header table for org name + logo
    header_table = header.add_table(rows=1, cols=2, width=Twips(7936))
    header_table.alignment = WD_TABLE_ALIGNMENT.CENTER

    # Org name cell
    cell_left = header_table.cell(0, 0)
    cell_left.text = ""
    p_left = cell_left.paragraphs[0]
    run_left = p_left.add_run(CONFIG["org"])
    run_left.font.name = CONFIG["font"]
    run_left.font.size = Pt(11)

    # Logo cell
    cell_right = header_table.cell(0, 1)
    cell_right.text = ""
    p_right = cell_right.paragraphs[0]
    p_right.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    logo_path = find_logo()
    if logo_path:
        run_right = p_right.add_run()
        run_right.add_picture(logo_path, width=Inches(1.13))
    else:
        run_right = p_right.add_run("G\u00f6teborgs Stad")
        run_right.font.name = CONFIG["font"]
        run_right.font.size = Pt(11)

    # Add bottom border to header table
    for cell in header_table.rows[0].cells:
        tc = cell._tc
        tcPr = tc.get_or_add_tcPr()
        borders = parse_xml(
            '<w:tcBorders xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
            '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/>'
            '</w:tcBorders>'
        )
        tcPr.append(borders)

    # Remove first empty paragraph from header
    if header.paragraphs and not header.paragraphs[0].text:
        p_element = header.paragraphs[0]._element
        p_element.getparent().remove(p_element)

    # ── Footer ──
    footer = section.footer
    footer.is_linked_to_previous = False

    for p in footer.paragraphs:
        p.clear()

    # Footer paragraph with border on top
    footer_para = footer.paragraphs[0] if footer.paragraphs else footer.add_paragraph()
    footer_para.clear()

    run_footer = footer_para.add_run(f"G\u00f6teborgs Stad {CONFIG['org']}")
    run_footer.font.name = CONFIG["font"]
    run_footer.font.size = Pt(9)

    # Add page number to footer
    run_tab = footer_para.add_run("\t")

    # Page number field
    fldChar1 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    run_pn = footer_para.add_run()
    run_pn._r.append(fldChar1)

    instrText = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> PAGE </w:instrText>')
    run_pn2 = footer_para.add_run()
    run_pn2._r.append(instrText)

    fldChar2 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
    run_pn3 = footer_para.add_run()
    run_pn3._r.append(fldChar2)

    run_of = footer_para.add_run(" (")
    run_of.font.name = CONFIG["font"]
    run_of.font.size = Pt(9)

    # Total pages field
    fldChar3 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="begin"/>')
    run_tp = footer_para.add_run()
    run_tp._r.append(fldChar3)

    instrText2 = parse_xml(f'<w:instrText {nsdecls("w")} xml:space="preserve"> NUMPAGES </w:instrText>')
    run_tp2 = footer_para.add_run()
    run_tp2._r.append(instrText2)

    fldChar4 = parse_xml(f'<w:fldChar {nsdecls("w")} w:fldCharType="end"/>')
    run_tp3 = footer_para.add_run()
    run_tp3._r.append(fldChar4)

    run_close = footer_para.add_run(")")
    run_close.font.name = CONFIG["font"]
    run_close.font.size = Pt(9)

    # Add top border to footer paragraph
    pPr = footer_para._p.get_or_add_pPr()
    pBdr = parse_xml(
        '<w:pBdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:top w:val="single" w:sz="4" w:space="4" w:color="4D4D4D"/>'
        '</w:pBdr>'
    )
    pPr.append(pBdr)

    # Add tab stop for right-aligned page number
    tabs = parse_xml(
        '<w:tabs xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
        '<w:tab w:val="right" w:pos="7936"/>'
        '</w:tabs>'
    )
    pPr.append(tabs)

    # ── Content ──
    type_to_style = {
        "h1": "Heading 1",
        "h2": "Heading 2",
        "h3": "Heading 3",
        "h4": "Heading 4",
    }

    for sec in sections_data:
        if sec["type"] in type_to_style:
            p = doc.add_paragraph(sec["text"], style=type_to_style[sec["type"]])

        elif sec["type"] == "bullet":
            p = doc.add_paragraph(style="List Bullet")
            add_inline_formatting(p, sec["text"])

        elif sec["type"] == "numbered":
            p = doc.add_paragraph(style="List Number")
            add_inline_formatting(p, sec["text"])

        else:
            # Body text
            if sec["text"].strip():
                p = doc.add_paragraph()
                add_inline_formatting(p, sec["text"])

    doc.save(output_path)
    log_fn(f"Dokument sparat: {output_path}")


def add_inline_formatting(paragraph, text):
    """Parse markdown-style bold/italic and add formatted runs to paragraph."""
    from docx.shared import Pt

    # Pattern to match ***bold italic***, **bold**, *italic*, or plain text
    pattern = r'(\*\*\*(.+?)\*\*\*|\*\*(.+?)\*\*|\*(.+?)\*|([^*]+))'
    matches = re.finditer(pattern, text)

    has_match = False
    for match in matches:
        has_match = True
        if match.group(2):  # ***bold italic***
            run = paragraph.add_run(match.group(2))
            run.bold = True
            run.italic = True
        elif match.group(3):  # **bold**
            run = paragraph.add_run(match.group(3))
            run.bold = True
        elif match.group(4):  # *italic*
            run = paragraph.add_run(match.group(4))
            run.italic = True
        elif match.group(5):  # plain text
            run = paragraph.add_run(match.group(5))

        run.font.name = "Times New Roman"
        run.font.size = Pt(11)

    if not has_match:
        run = paragraph.add_run(text or "")
        run.font.name = "Times New Roman"
        run.font.size = Pt(11)


# ============================================================================
# GUI APPLICATION
# ============================================================================
class FormatGBGApp:
    """Tkinter GUI for Göteborgs Stad Template Formatter."""

    def __init__(self, root):
        self.root = root
        self.root.title("Format GBG \u2013 G\u00f6teborgs Stad Mallformaterare")
        self.root.geometry("700x520")
        self.root.resizable(True, True)
        self.root.minsize(600, 450)

        # Colors matching Göteborgs Stad
        self.bg_color = "#F5F5F5"
        self.accent_color = "#0077B3"
        self.text_color = "#1A1A1A"

        self.root.configure(bg=self.bg_color)

        self._build_ui()

    def _build_ui(self):
        # ── Header bar ──
        header_frame = tk.Frame(self.root, bg=self.accent_color, height=60)
        header_frame.pack(fill=tk.X)
        header_frame.pack_propagate(False)

        title_label = tk.Label(
            header_frame,
            text="G\u00f6teborgs Stad \u2013 Mallformaterare",
            font=("Arial", 16, "bold"),
            fg="white",
            bg=self.accent_color,
        )
        title_label.pack(side=tk.LEFT, padx=20, pady=15)

        tagline_label = tk.Label(
            header_frame,
            text=CONFIG["tagline"],
            font=("Arial", 9),
            fg="#CCE5F0",
            bg=self.accent_color,
        )
        tagline_label.pack(side=tk.RIGHT, padx=20, pady=15)

        # ── Main content ──
        main_frame = tk.Frame(self.root, bg=self.bg_color, padx=20, pady=15)
        main_frame.pack(fill=tk.BOTH, expand=True)

        # Organization info
        org_label = tk.Label(
            main_frame,
            text=f"Organisation: {CONFIG['org']}",
            font=("Arial", 10),
            fg=self.text_color,
            bg=self.bg_color,
            anchor="w",
        )
        org_label.pack(fill=tk.X, pady=(0, 10))

        # ── Input file selection ──
        input_frame = tk.LabelFrame(
            main_frame,
            text=" Indatafil ",
            font=("Arial", 10, "bold"),
            fg=self.text_color,
            bg=self.bg_color,
            padx=10,
            pady=8,
        )
        input_frame.pack(fill=tk.X, pady=(0, 10))

        self.input_var = tk.StringVar()
        input_entry = tk.Entry(
            input_frame,
            textvariable=self.input_var,
            font=("Arial", 10),
            state="readonly",
        )
        input_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))

        btn_browse = tk.Button(
            input_frame,
            text="V\u00e4lj fil...",
            command=self._browse_input,
            font=("Arial", 10),
            bg=self.accent_color,
            fg="white",
            relief=tk.FLAT,
            padx=15,
            cursor="hand2",
        )
        btn_browse.pack(side=tk.RIGHT)

        # ── Output file selection ──
        output_frame = tk.LabelFrame(
            main_frame,
            text=" Utdatafil (valfritt) ",
            font=("Arial", 10, "bold"),
            fg=self.text_color,
            bg=self.bg_color,
            padx=10,
            pady=8,
        )
        output_frame.pack(fill=tk.X, pady=(0, 10))

        self.output_var = tk.StringVar()
        output_entry = tk.Entry(
            output_frame,
            textvariable=self.output_var,
            font=("Arial", 10),
        )
        output_entry.pack(side=tk.LEFT, fill=tk.X, expand=True, padx=(0, 10))

        btn_out_browse = tk.Button(
            output_frame,
            text="V\u00e4lj...",
            command=self._browse_output,
            font=("Arial", 10),
            bg="#4D4D4D",
            fg="white",
            relief=tk.FLAT,
            padx=15,
            cursor="hand2",
        )
        btn_out_browse.pack(side=tk.RIGHT)

        # ── Format button ──
        self.btn_format = tk.Button(
            main_frame,
            text="Formatera dokument",
            command=self._run_format,
            font=("Arial", 12, "bold"),
            bg=self.accent_color,
            fg="white",
            relief=tk.FLAT,
            padx=30,
            pady=8,
            cursor="hand2",
            state=tk.DISABLED,
        )
        self.btn_format.pack(pady=(5, 10))

        # ── Progress bar ──
        self.progress = ttk.Progressbar(main_frame, mode="indeterminate")
        self.progress.pack(fill=tk.X, pady=(0, 5))

        # ── Log area ──
        log_frame = tk.LabelFrame(
            main_frame,
            text=" Logg ",
            font=("Arial", 10, "bold"),
            fg=self.text_color,
            bg=self.bg_color,
            padx=5,
            pady=5,
        )
        log_frame.pack(fill=tk.BOTH, expand=True)

        self.log_text = scrolledtext.ScrolledText(
            log_frame,
            height=8,
            font=("Consolas", 9),
            state=tk.DISABLED,
            wrap=tk.WORD,
        )
        self.log_text.pack(fill=tk.BOTH, expand=True)

        # ── Supported formats info ──
        info_label = tk.Label(
            main_frame,
            text="St\u00f6dda format: .pptx (PowerPoint) och .docx (Word)",
            font=("Arial", 8),
            fg="#999999",
            bg=self.bg_color,
        )
        info_label.pack(pady=(5, 0))

    def _log(self, msg):
        """Append message to log area (thread-safe)."""
        def _append():
            self.log_text.config(state=tk.NORMAL)
            self.log_text.insert(tk.END, msg + "\n")
            self.log_text.see(tk.END)
            self.log_text.config(state=tk.DISABLED)
        self.root.after(0, _append)

    def _browse_input(self):
        filetypes = [
            ("Dokument", "*.pptx *.docx"),
            ("PowerPoint", "*.pptx"),
            ("Word", "*.docx"),
            ("Alla filer", "*.*"),
        ]
        path = filedialog.askopenfilename(
            title="V\u00e4lj indatafil",
            filetypes=filetypes,
        )
        if path:
            self.input_var.set(path)
            self.btn_format.config(state=tk.NORMAL)

            # Auto-generate output path
            ext = os.path.splitext(path)[1]
            default_out = path.replace(ext, f"_gbg{ext}")
            self.output_var.set(default_out)

    def _browse_output(self):
        input_path = self.input_var.get()
        ext = os.path.splitext(input_path)[1] if input_path else ".docx"

        if ext == ".pptx":
            filetypes = [("PowerPoint", "*.pptx")]
        else:
            filetypes = [("Word", "*.docx")]

        path = filedialog.asksaveasfilename(
            title="Spara som",
            filetypes=filetypes,
            defaultextension=ext,
        )
        if path:
            self.output_var.set(path)

    def _run_format(self):
        input_path = self.input_var.get()
        output_path = self.output_var.get()

        if not input_path:
            messagebox.showwarning("Varning", "V\u00e4lj en indatafil f\u00f6rst.")
            return

        if not os.path.isfile(input_path):
            messagebox.showerror("Fel", f"Filen hittades inte:\n{input_path}")
            return

        ext = os.path.splitext(input_path)[1].lower()
        if ext not in (".pptx", ".docx"):
            messagebox.showerror("Fel", f"Filtypen {ext} st\u00f6ds inte.\nAnv\u00e4nd .pptx eller .docx")
            return

        if not output_path:
            output_path = input_path.replace(ext, f"_gbg{ext}")
            self.output_var.set(output_path)

        # Disable button and start progress
        self.btn_format.config(state=tk.DISABLED)
        self.progress.start(10)
        self._log(f"Startar formatering av: {os.path.basename(input_path)}")

        # Run in background thread
        thread = threading.Thread(
            target=self._format_worker,
            args=(input_path, output_path, ext),
            daemon=True,
        )
        thread.start()

    def _format_worker(self, input_path, output_path, ext):
        try:
            if ext == ".pptx":
                format_pptx(input_path, output_path, log_fn=self._log)
            elif ext == ".docx":
                format_docx(input_path, output_path, log_fn=self._log)

            self.root.after(0, lambda: self._on_success(output_path))
        except Exception as e:
            self.root.after(0, lambda: self._on_error(str(e)))

    def _on_success(self, output_path):
        self.progress.stop()
        self.btn_format.config(state=tk.NORMAL)
        self._log(f"Klart! Filen sparad som: {output_path}")
        messagebox.showinfo(
            "Klart!",
            f"Dokumentet har formaterats med G\u00f6teborgs Stads profil.\n\nSparat som:\n{output_path}",
        )

    def _on_error(self, error_msg):
        self.progress.stop()
        self.btn_format.config(state=tk.NORMAL)
        self._log(f"FEL: {error_msg}")
        messagebox.showerror("Fel", f"Ett fel uppstod:\n{error_msg}")


# ============================================================================
# CLI MODE (fallback when no GUI or run from command line with args)
# ============================================================================
def cli_main():
    """Command-line interface (same as original Node.js script)."""
    args = sys.argv[1:]

    if not args or "--help" in args or "-h" in args:
        print("""
+------------------------------------------------------------------+
|  FormatGBG - Göteborgs Stad Template Formatter                   |
+------------------------------------------------------------------+
|                                                                  |
|  Applicerar Göteborgs Stads grafiska profil på PowerPoint-       |
|  eller Word-dokument.                                            |
|                                                                  |
|  Användning:                                                     |
|    format_gbg.exe <input> [output]                               |
|    python format_gbg.py <input> [output]                         |
|                                                                  |
|  Filtyper som stöds:                                             |
|    .pptx  - PowerPoint-presentationer                            |
|    .docx  - Word-dokument                                        |
|                                                                  |
|  Utan argument startas det grafiska gränssnittet.                |
|                                                                  |
|  Exempel:                                                        |
|    format_gbg.exe presentation.pptx                              |
|    format_gbg.exe rapport.docx formaterad-rapport.docx           |
|                                                                  |
+------------------------------------------------------------------+
""")
        sys.exit(0)

    input_path = args[0]
    if not os.path.isfile(input_path):
        print(f"Filen hittades inte: {input_path}")
        sys.exit(1)

    ext = os.path.splitext(input_path)[1].lower()
    if ext not in (".pptx", ".docx"):
        print(f"Filtypen {ext} stöds inte. Använd .pptx eller .docx")
        sys.exit(1)

    output_path = args[1] if len(args) > 1 else input_path.replace(ext, f"_gbg{ext}")

    try:
        if ext == ".pptx":
            format_pptx(input_path, output_path)
        elif ext == ".docx":
            format_docx(input_path, output_path)
    except Exception as e:
        print(f"Fel: {e}")
        sys.exit(1)


# ============================================================================
# ENTRY POINT
# ============================================================================
def main():
    if len(sys.argv) > 1:
        # CLI mode if arguments provided
        cli_main()
    else:
        # GUI mode if no arguments
        root = tk.Tk()
        app = FormatGBGApp(root)
        root.mainloop()


if __name__ == "__main__":
    main()
