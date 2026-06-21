"""
Manual Book Generator (Skripsi / Academic Report Edition)
Sistem Manajemen K3 Geothermal
PT Barito Renewables Energy Tbk
Politeknik Negeri Malang - Kelompok 3 (Buildmatch)
Semester Genap 2025/2026
"""

import os
import re
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ─── Base directory ────────────────────────────────────────────────────────────
BASE_DIR = os.path.dirname(os.path.abspath(__file__))

def img(relative_path):
    """Return absolute path to an image file."""
    return os.path.join(BASE_DIR, relative_path)

# ─── Color palette (Strictly Black & White for academic report / skripsi) ─────
BLACK = RGBColor(0x00, 0x00, 0x00)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)


# ══════════════════════════════════════════════════════════════════════════════
# XML / DOCX LOW-LEVEL HELPERS
# ══════════════════════════════════════════════════════════════════════════════

def set_para_keep_with_next(para):
    """Prevent paragraph from being separated from the following paragraph."""
    pPr = para._p.get_or_add_pPr()
    kwn = OxmlElement('w:keepWithNext')
    pPr.append(kwn)


def set_para_keep_together(para):
    """Keep paragraph lines together on the same page."""
    pPr = para._p.get_or_add_pPr()
    kt = OxmlElement('w:keepLines')
    pPr.append(kt)


def set_para_page_break_before(para):
    """Force a page break before this paragraph."""
    pPr = para._p.get_or_add_pPr()
    pb = OxmlElement('w:pageBreakBefore')
    pPr.append(pb)


def set_cell_bg(cell, hex_color: str):
    """Fill a table cell with a solid background colour (hex without #)."""
    tc   = cell._tc
    tcPr = tc.get_or_add_tcPr()
    shd  = OxmlElement('w:shd')
    shd.set(qn('w:val'),   'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'),  hex_color)
    tcPr.append(shd)


def set_para_border_bottom(para, color_hex='000000', space='4', size='6'):
    """Add a bottom border to a paragraph (used for horizontal lines)."""
    pPr  = para._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    bot  = OxmlElement('w:bottom')
    bot.set(qn('w:val'),   'single')
    bot.set(qn('w:sz'),    size)
    bot.set(qn('w:space'), space)
    bot.set(qn('w:color'), color_hex)
    pBdr.append(bot)
    pPr.append(pBdr)


def set_table_borders(table):
    """Apply standard clean black borders to a table."""
    tblPr = table._tbl.tblPr
    tblBorders = OxmlElement('w:tblBorders')
    for border_name in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4')  # 0.5 pt
        border.set(qn('w:space'), '0')
        border.set(qn('w:color'), '000000')
        tblBorders.append(border)
    tblPr.append(tblBorders)


def add_page_number(run):
    """Insert a dynamic PAGE number field into a run."""
    fldChar1 = OxmlElement('w:fldChar')
    fldChar1.set(qn('w:fldCharType'), 'begin')
    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = "PAGE"
    fldChar2 = OxmlElement('w:fldChar')
    fldChar2.set(qn('w:fldCharType'), 'separate')
    fldChar3 = OxmlElement('w:fldChar')
    fldChar3.set(qn('w:fldCharType'), 'end')
    run._r.append(fldChar1)
    run._r.append(instrText)
    run._r.append(fldChar2)
    run._r.append(fldChar3)


# ══════════════════════════════════════════════════════════════════════════════
# STYLE HELPERS (Skripsi Standards)
# ══════════════════════════════════════════════════════════════════════════════

def apply_heading1_style(doc, text: str):
    """Add BAB-level heading: centered, bold, 14pt, Times New Roman, all caps, 1.5 line spacing."""
    para = doc.add_paragraph(style='Heading 1')
    para.clear()
    
    # Map "BAB X  TITLE" into "BAB RomanNum\nTITLE" or make it uppercase
    match = re.match(r"BAB (\d+)\s+(.+)", text, re.IGNORECASE)
    if match:
        num = int(match.group(1))
        title = match.group(2)
        roman_nums = ["I", "II", "III", "IV", "V", "VI", "VII"]
        roman = roman_nums[num - 1] if num <= len(roman_nums) else str(num)
        formatted_text = f"BAB {roman}\n{title.upper()}"
    else:
        formatted_text = text.upper()
        
    run = para.add_run(formatted_text)
    run.bold = True
    run.font.size  = Pt(14)
    run.font.name  = 'Times New Roman'
    run.font.color.rgb = BLACK
    
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_before = Pt(12)
    para.paragraph_format.space_after  = Pt(18)
    para.paragraph_format.line_spacing = 1.5
    set_para_keep_with_next(para)
    set_para_keep_together(para)
    return para


def apply_heading2_style(doc, text: str):
    """Add section heading: left-aligned, bold, 12pt, Times New Roman, 1.5 line spacing."""
    para = doc.add_paragraph(style='Heading 2')
    para.clear()
    run = para.add_run(text)
    run.bold = True
    run.font.size  = Pt(12)
    run.font.name  = 'Times New Roman'
    run.font.color.rgb = BLACK
    
    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    para.paragraph_format.space_before = Pt(12)
    para.paragraph_format.space_after  = Pt(6)
    para.paragraph_format.line_spacing = 1.5
    set_para_keep_with_next(para)
    set_para_keep_together(para)
    return para


def apply_heading3_style(doc, text: str):
    """Add sub-section heading: left-aligned, bold, 12pt, Times New Roman, 1.5 line spacing."""
    para = doc.add_paragraph(style='Heading 3')
    para.clear()
    run = para.add_run(text)
    run.bold = True
    run.font.size  = Pt(12)
    run.font.name  = 'Times New Roman'
    run.font.color.rgb = BLACK
    
    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    para.paragraph_format.space_before = Pt(8)
    para.paragraph_format.space_after  = Pt(4)
    para.paragraph_format.line_spacing = 1.5
    set_para_keep_with_next(para)
    set_para_keep_together(para)
    return para


def add_body(doc, text: str, italic=False, color=None, first_line_indent=True):
    """Normal body paragraph: justified, Times New Roman 12pt, 1.5 line spacing, 1cm first line indent."""
    para = doc.add_paragraph()
    run  = para.add_run(text)
    run.font.size  = Pt(12)
    run.font.name  = 'Times New Roman'
    run.italic     = italic
    run.font.color.rgb = BLACK
    
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(6)
    para.paragraph_format.line_spacing = 1.5
    if first_line_indent:
        para.paragraph_format.first_line_indent = Cm(1.0)
    return para


def add_caption(doc, text: str):
    """Centered table/image caption: Times New Roman 10pt, bold label, 1.15 line spacing."""
    para = doc.add_paragraph()
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.first_line_indent = None
    para.paragraph_format.space_before = Pt(4)
    para.paragraph_format.space_after  = Pt(12)
    para.paragraph_format.line_spacing = 1.15
    
    run = para.add_run(f"Gambar: {text}")
    run.font.size  = Pt(10)
    run.font.name  = 'Times New Roman'
    run.font.color.rgb = BLACK
    run.italic     = True
    return para


def add_image(doc, path: str, caption: str, width: float = 5.8):
    """Insert image centered with caption."""
    try:
        para = doc.add_paragraph()
        para.alignment = WD_ALIGN_PARAGRAPH.CENTER
        para.paragraph_format.space_before = Pt(8)
        para.paragraph_format.space_after  = Pt(2)
        para.paragraph_format.first_line_indent = None
        set_para_keep_with_next(para)
        run = para.add_run()
        run.add_picture(path, width=Inches(width))
        add_caption(doc, caption)
    except Exception as e:
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        run = p.add_run(f"[Gambar tidak tersedia: {caption} — {e}]")
        run.italic = True
        run.font.name = 'Times New Roman'
        run.font.size = Pt(11)
        run.font.color.rgb = BLACK


def add_bullet(doc, text: str, level: int = 0):
    """Standard list bullet points in Times New Roman 12pt, 1.5 line spacing."""
    para = doc.add_paragraph(style='List Bullet')
    para.paragraph_format.first_line_indent = None
    para.paragraph_format.left_indent = Inches(0.25 * (level + 1))
    para.paragraph_format.space_after = Pt(4)
    para.paragraph_format.line_spacing = 1.5
    
    run  = para.add_run(text)
    run.font.size = Pt(12)
    run.font.name = 'Times New Roman'
    run.font.color.rgb = BLACK
    return para


def add_numbered(doc, text: str):
    """Standard numbered lists in Times New Roman 12pt, 1.5 line spacing."""
    para = doc.add_paragraph(style='List Number')
    para.paragraph_format.first_line_indent = None
    para.paragraph_format.space_after = Pt(4)
    para.paragraph_format.line_spacing = 1.5
    
    run  = para.add_run(text)
    run.font.size = Pt(12)
    run.font.name = 'Times New Roman'
    run.font.color.rgb = BLACK
    return para


def add_info_box(doc, title: str, body: str, bg_hex='F9F9F9', title_color=BLACK):
    """A clean, thin black bordered info box using a 1x1 table (no colored accent)."""
    tbl  = doc.add_table(rows=1, cols=1)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    cell = tbl.cell(0, 0)
    set_cell_bg(cell, bg_hex)
    
    # Custom thin black borders for the cell
    tcPr = cell._tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    for border_name in ['top', 'left', 'bottom', 'right']:
        border = OxmlElement(f'w:{border_name}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4')  # thin
        border.set(qn('w:color'), '000000')
        tcBorders.append(border)
    tcPr.append(tcBorders)
    
    p1 = cell.paragraphs[0]
    p1.paragraph_format.first_line_indent = None
    p1.paragraph_format.space_before = Pt(6)
    p1.paragraph_format.space_after  = Pt(6)
    p1.paragraph_format.line_spacing = 1.15
    p1.paragraph_format.left_indent  = Inches(0.15)
    p1.paragraph_format.right_indent = Inches(0.15)
    
    r1 = p1.add_run(title + "\n")
    r1.bold      = True
    r1.font.size = Pt(11)
    r1.font.name = 'Times New Roman'
    r1.font.color.rgb = BLACK
    
    r2 = p1.add_run(body)
    r2.font.size = Pt(11)
    r2.font.name = 'Times New Roman'
    r2.font.color.rgb = BLACK
    
    doc.add_paragraph().paragraph_format.space_after = Pt(4)


def add_horizontal_rule(doc):
    """Thin black horizontal rule."""
    para = doc.add_paragraph()
    para.paragraph_format.first_line_indent = None
    set_para_border_bottom(para, '000000', size='4', space='2')
    para.paragraph_format.space_before = Pt(4)
    para.paragraph_format.space_after  = Pt(4)


def add_page_break(doc):
    doc.add_page_break()


# ══════════════════════════════════════════════════════════════════════════════
# TABLE TEXT & STYLE UTILS
# ══════════════════════════════════════════════════════════════════════════════

def style_table_cell(cell, bold=False, font_size=11, bg_hex=None, text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.LEFT):
    """Utility to style cell formatting and text properties uniformly."""
    if bg_hex:
        set_cell_bg(cell, bg_hex)
    p = cell.paragraphs[0]
    p.alignment = alignment
    p.paragraph_format.first_line_indent = None
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.line_spacing = 1.15
    for r in p.runs:
        r.font.name = 'Times New Roman'
        r.font.size = Pt(font_size)
        r.bold = bold
        r.font.color.rgb = text_color


def set_cell_text_and_style(cell, text, bold=False, font_size=11, bg_hex=None, text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.LEFT):
    """Assign text to a cell and style it instantly."""
    cell.text = text
    style_table_cell(cell, bold=bold, font_size=font_size, bg_hex=bg_hex, text_color=text_color, alignment=alignment)


# ══════════════════════════════════════════════════════════════════════════════
# FOOTER SETUP
# ══════════════════════════════════════════════════════════════════════════════

def setup_simple_footer(section):
    """Add a simple, formal centered page number in the footer (skripsi style)."""
    footer = section.footer
    footer.is_linked_to_previous = False
    para = footer.paragraphs[0]
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.first_line_indent = None
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(0)
    
    run = para.add_run()
    run.font.name = 'Times New Roman'
    run.font.size = Pt(11)
    run.font.color.rgb = BLACK
    add_page_number(run)


# ══════════════════════════════════════════════════════════════════════════════
# DOCUMENT SETUP
# ══════════════════════════════════════════════════════════════════════════════

def setup_document() -> Document:
    doc = Document()

    # Default font and body styling
    style = doc.styles['Normal']
    style.font.name  = 'Times New Roman'
    style.font.size  = Pt(12)
    style.font.color.rgb = BLACK
    style.paragraph_format.line_spacing = 1.5
    style.paragraph_format.space_after = Pt(6)

    # Patch Heading styles
    for h_style_name in ['Heading 1', 'Heading 2', 'Heading 3']:
        try:
            hs = doc.styles[h_style_name]
            hs.font.name = 'Times New Roman'
            hs.font.color.rgb = BLACK
        except Exception:
            pass

    return doc


# ══════════════════════════════════════════════════════════════════════════════
# COVER PAGE (Text-based, academic report style)
# ══════════════════════════════════════════════════════════════════════════════

def build_cover(doc: Document):
    """Build a formal thesis / laprak cover page matching PT Bangun Karya's style."""
    cover_section = doc.sections[0]
    cover_section.top_margin    = Cm(3.0)
    cover_section.bottom_margin = Cm(3.0)
    cover_section.left_margin   = Cm(4.0)
    cover_section.right_margin  = Cm(3.0)
    
    # Empty headers/footers for cover page
    cover_section.header.is_linked_to_previous = False
    cover_section.footer.is_linked_to_previous = False
    cover_section.header.paragraphs[0].text = ""
    cover_section.footer.paragraphs[0].text = ""
    
    # Title Block
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.first_line_indent = None
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after = Pt(6)
    p_title.paragraph_format.line_spacing = 1.5
    
    r_title = p_title.add_run("BUKU PANDUAN PENGGUNA (MANUAL BOOK)\n")
    r_title.bold = True
    r_title.font.name = 'Times New Roman'
    r_title.font.size = Pt(14)
    r_title.font.color.rgb = BLACK
    
    r_sub = p_title.add_run("WEBSITE SISTEM MANAJEMEN K3 (SMK3) GEOTHERMAL\nPT BARITO RENEWABLES ENERGY TBK")
    r_sub.bold = True
    r_sub.font.name = 'Times New Roman'
    r_sub.font.size = Pt(14)
    r_sub.font.color.rgb = BLACK
    
    # Dosen Block
    p_dosen = doc.add_paragraph()
    p_dosen.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_dosen.paragraph_format.first_line_indent = None
    p_dosen.paragraph_format.space_before = Pt(12)
    p_dosen.paragraph_format.space_after = Pt(18)
    
    r_dosen = p_dosen.add_run("Dosen Pengampu: Titis Octary Satrio, S.ST., M.MT.")
    r_dosen.font.name = 'Times New Roman'
    r_dosen.font.size = Pt(12)
    r_dosen.font.color.rgb = BLACK
    
    # Logo
    p_logo = doc.add_paragraph()
    p_logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_logo.paragraph_format.first_line_indent = None
    p_logo.paragraph_format.space_before = Pt(18)
    p_logo.paragraph_format.space_after = Pt(18)
    run_logo = p_logo.add_run()
    
    logo_path = img("polinema_logo.png")
    if os.path.exists(logo_path):
        run_logo.add_picture(logo_path, width=Inches(2.5))
    else:
        run_logo.text = "[LOGO POLITEKNIK NEGERI MALANG]"
        run_logo.font.name = 'Times New Roman'
        run_logo.font.size = Pt(12)
        run_logo.font.color.rgb = BLACK
        run_logo.bold = True
        
    # Disusun Oleh Block
    p_disusun = doc.add_paragraph()
    p_disusun.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_disusun.paragraph_format.first_line_indent = None
    p_disusun.paragraph_format.space_before = Pt(18)
    p_disusun.paragraph_format.space_after = Pt(6)
    p_disusun.paragraph_format.line_spacing = 1.3
    
    r_disusun = p_disusun.add_run("Disusun Oleh:\n")
    r_disusun.bold = True
    r_disusun.font.name = 'Times New Roman'
    r_disusun.font.size = Pt(12)
    r_disusun.font.color.rgb = BLACK
    
    members = [
        "Adinda Luluk Hanifah 244107060137",
        "Boby Rozak Saputra 2341760162",
        "Justin Fadly Laiya 244107060142",
        "Rifat Djibran 244107060138",
        "Rifqi Hilmi Mubarok 244107060110",
        "Sharon Avrilunnajwa S 244107060017"
    ]
    for member in members:
        r_mem = p_disusun.add_run(member + "\n")
        r_mem.font.name = 'Times New Roman'
        r_mem.font.size = Pt(12)
        r_mem.font.color.rgb = BLACK
        
    # Institution Block
    p_inst = doc.add_paragraph()
    p_inst.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_inst.paragraph_format.first_line_indent = None
    p_inst.paragraph_format.space_before = Pt(36)
    p_inst.paragraph_format.space_after = Pt(0)
    p_inst.paragraph_format.line_spacing = 1.3
    
    inst_lines = [
        "PROGRAM STUDI SISTEM INFORMASI BISNIS",
        "JURUSAN TEKNOLOGI INFORMASI",
        "POLITEKNIK NEGERI MALANG",
        "2026"
    ]
    for i, line in enumerate(inst_lines):
        r_line = p_inst.add_run(line + ("\n" if i < len(inst_lines) - 1 else ""))
        r_line.bold = True
        r_line.font.name = 'Times New Roman'
        r_line.font.size = Pt(14)
        r_line.font.color.rgb = BLACK
        
    # Section break for content page
    section2 = doc.add_section()
    section2.top_margin    = Cm(3.0)
    section2.bottom_margin = Cm(3.0)
    section2.left_margin   = Cm(4.0)
    section2.right_margin  = Cm(3.0)
    section2.header.is_linked_to_previous = False
    section2.footer.is_linked_to_previous = False
    setup_simple_footer(section2)


# ══════════════════════════════════════════════════════════════════════════════
# DAFTAR ISI
# ══════════════════════════════════════════════════════════════════════════════

def build_toc(doc: Document):
    p_title = doc.add_paragraph()
    p_title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_title.paragraph_format.first_line_indent = None
    
    r_title = p_title.add_run("DAFTAR ISI")
    r_title.bold = True
    r_title.font.size = Pt(14)
    r_title.font.name = 'Times New Roman'
    r_title.font.color.rgb = BLACK
    p_title.paragraph_format.space_before = Pt(0)
    p_title.paragraph_format.space_after  = Pt(12)

    note = doc.add_paragraph()
    note.alignment = WD_ALIGN_PARAGRAPH.CENTER
    note.paragraph_format.first_line_indent = None
    r_note = note.add_run("(Buka di Microsoft Word, tekan Ctrl+A lalu F9 untuk memperbarui nomor halaman)")
    r_note.italic = True
    r_note.font.size = Pt(10)
    r_note.font.name = 'Times New Roman'
    r_note.font.color.rgb = BLACK
    note.paragraph_format.space_after = Pt(12)

    # Insert the TOC fields
    para = doc.add_paragraph()
    para.paragraph_format.first_line_indent = None
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after  = Pt(0)
    run = para.add_run()

    fldChar_begin = OxmlElement('w:fldChar')
    fldChar_begin.set(qn('w:fldCharType'), 'begin')
    run._r.append(fldChar_begin)

    instrText = OxmlElement('w:instrText')
    instrText.set(qn('xml:space'), 'preserve')
    instrText.text = 'TOC \\o "1-3" \\h \\z \\u'
    run._r.append(instrText)

    fldChar_sep = OxmlElement('w:fldChar')
    fldChar_sep.set(qn('w:fldCharType'), 'separate')
    run._r.append(fldChar_sep)

    # Placeholder text (replaced when updated in Word)
    placeholder_para = doc.add_paragraph()
    placeholder_para.paragraph_format.first_line_indent = None
    placeholder_run = placeholder_para.add_run("[Daftar isi akan diperbarui otomatis oleh Microsoft Word]")
    placeholder_run.italic = True
    placeholder_run.font.size = Pt(10)
    placeholder_run.font.name = 'Times New Roman'
    placeholder_run.font.color.rgb = BLACK

    fldChar_end = OxmlElement('w:fldChar')
    fldChar_end.set(qn('w:fldCharType'), 'end')
    placeholder_para.runs[0]._r.append(fldChar_end)

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER 1 — PENDAHULUAN
# ══════════════════════════════════════════════════════════════════════════════

def build_chapter1(doc: Document):
    apply_heading1_style(doc, "BAB 1  PENDAHULUAN")

    apply_heading2_style(doc, "1.1  Latar Belakang")
    add_body(doc,
        "Keselamatan dan Kesehatan Kerja (K3) merupakan aspek fundamental dalam pengelolaan operasional "
        "industri energi, khususnya pada sektor Pembangkit Listrik Tenaga Panas Bumi (PLTP) yang memiliki "
        "karakteristik bahaya tinggi. PT Barito Renewables Energy Tbk (BREN), sebagai salah satu perusahaan "
        "energi terbarukan terkemuka di Indonesia, mengoperasikan tiga PLTP dengan total kapasitas 875 MW, "
        "yaitu PLTP Salak (377 MW), PLTP Wayang Windu (227 MW), dan PLTP Darajat (271 MW)."
    )
    add_body(doc,
        "Operasional PLTP geothermal memiliki sejumlah bahaya inheren yang berbeda dari industri manufaktur "
        "konvensional, antara lain paparan gas Hidrogen Sulfida (H2S) beracun, uap panas bertekanan tinggi, "
        "tegangan listrik ekstra tinggi di area switchyard, serta risiko jatuh dari ketinggian di menara "
        "pendingin (cooling tower). Oleh karena itu, penerapan Sistem Manajemen K3 (SMK3) yang komprehensif "
        "dan berbasis regulasi menjadi suatu keharusan, bukan sekadar kewajiban administratif."
    )
    add_body(doc,
        "Dalam rangka memenuhi kebutuhan pembelajaran mata kuliah Keselamatan dan Kesehatan Kerja di Program "
        "Studi Sistem Informasi Bisnis, Jurusan Teknologi Informasi, Politeknik Negeri Malang, Kelompok 3 "
        "(Buildmatch) mengembangkan sebuah website interaktif yang mendokumentasikan sistem manajemen K3 "
        "PT Barito Renewables Energy Tbk secara menyeluruh. Website tersebut mencakup lima modul utama: "
        "Beranda, Regulasi, Identifikasi Bahaya, Denah Evakuasi, dan Template."
    )
    add_body(doc,
        "Manual book ini disusun sebagai panduan komprehensif penggunaan website tersebut, menjelaskan "
        "fungsi setiap fitur, cara penggunaannya, serta latar belakang akademis yang mendasari konten "
        "yang disajikan."
    )

    apply_heading2_style(doc, "1.2  Tujuan Manual Book")
    add_body(doc, "Manual book ini disusun dengan tujuan sebagai berikut:", first_line_indent=True)
    add_numbered(doc, "Memberikan panduan yang sistematis dan komprehensif bagi pengguna website Sistem Manajemen K3 PT Barito Renewables Energy Tbk.")
    add_numbered(doc, "Menjelaskan fungsi, konten, dan cara navigasi setiap halaman serta fitur yang tersedia dalam website.")
    add_numbered(doc, "Mendokumentasikan seluruh konten akademis yang terdapat dalam website, meliputi regulasi K3, identifikasi bahaya (HIRARC), denah evakuasi, dan fitur template.")
    add_numbered(doc, "Menjadi referensi pembelajaran bagi mahasiswa Program Studi Sistem Informasi Bisnis dalam mata kuliah K3.")

    apply_heading2_style(doc, "1.3  Ruang Lingkup")
    add_body(doc,
        "Manual book ini mencakup seluruh fitur and konten yang terdapat dalam website Sistem Manajemen K3 "
        "PT Barito Renewables Energy Tbk, yang terdiri atas lima halaman/modul utama:"
    )
    add_bullet(doc, "Beranda — profil perusahaan, statistik kapasitas, area operasional, komitmen keselamatan, edukasi video, dan struktur organisasi.")
    add_bullet(doc, "Regulasi — perbandingan regulasi, regulasi sektoral, regulasi kunci, dan riwayat perjalanan regulasi K3.")
    add_bullet(doc, "Identifikasi Bahaya — hierarki pengendalian risiko (HIRARC), matriks bahaya per area operasional, dan matriks penilaian risiko 5×5.")
    add_bullet(doc, "Denah Evakuasi — legenda simbol keselamatan, denah tata letak lantai 1 dan lantai 2 gedung PLTP beserta prosedur evakuasi.")
    add_bullet(doc, "Template — pusat unduhan template laporan K3 beserta penjelasan mengenai keterbatasan fitur unduhan.")

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER 2 — BERANDA
# ══════════════════════════════════════════════════════════════════════════════

def build_chapter2(doc: Document):
    apply_heading1_style(doc, "BAB 2  BERANDA (HALAMAN UTAMA)")
    add_body(doc,
        "Halaman Beranda merupakan pintu masuk utama website Sistem Manajemen K3 PT Barito Renewables Energy Tbk. "
        "Halaman ini dirancang untuk memberikan gambaran menyeluruh mengenai profil perusahaan, komitmen keselamatan, "
        "statistik operasional, serta navigasi menuju seluruh fitur lain dalam website. Terdapat sepuluh komponen "
        "utama pada halaman Beranda yang akan diuraikan secara rinci berikut ini."
    )

    # 2.1 Navbar
    apply_heading2_style(doc, "2.1  Navigasi & Navbar")
    add_body(doc,
        "Navigasi utama (navbar) terletak secara permanen di bagian atas setiap halaman website. Navbar berfungsi "
        "sebagai panduan orientasi bagi pengguna untuk berpindah antara modul-modul yang tersedia. Navbar menampilkan "
        "logo serta nama perusahaan 'PT Barito Renewables Energy Tbk' di sisi kiri, dan menu navigasi di sisi kanan."
    )
    apply_heading3_style(doc, "Komponen Navbar")
    add_bullet(doc, "Logo & nama perusahaan (PT Barito Renewables Energy Tbk) — klik untuk kembali ke Beranda.")
    add_bullet(doc, "Menu Beranda — mengarahkan ke halaman utama.")
    add_bullet(doc, "Menu Regulasi — mengarahkan ke halaman regulasi K3.")
    add_bullet(doc, "Menu Identifikasi Bahaya — mengarahkan ke halaman HIRARC.")
    add_bullet(doc, "Menu Denah Evakuasi — mengarahkan ke halaman denah evakuasi gedung PLTP.")
    add_bullet(doc, "Tombol Template (hijau) — mengarahkan ke halaman unduhan template laporan K3.")
    apply_heading3_style(doc, "Cara Penggunaan")
    add_numbered(doc, "Klik salah satu menu di navbar untuk berpindah ke halaman yang dituju.")
    add_numbered(doc, "Menu yang sedang aktif akan ditampilkan dengan latar belakang atau warna yang berbeda sebagai indikator halaman aktif.")
    add_numbered(doc, "Tombol 'Template' memiliki tampilan khusus berupa tombol berwarna hijau untuk membedakannya dari menu navigasi biasa.")
    add_image(doc, img("1-beranda/0-navbar.png"), "Tampilan Navigasi Utama (Navbar) Website Sistem Manajemen K3", width=5.8)

    # 2.2 Hero
    apply_heading2_style(doc, "2.2  Hero Section")
    add_body(doc,
        "Bagian Hero (hero section) merupakan area visual pertama yang ditampilkan kepada pengguna saat mengakses "
        "halaman Beranda. Bagian ini memuat informasi identitas utama website dan tujuan besarnya dalam format "
        "yang menonjol dan ringkas."
    )
    apply_heading3_style(doc, "Konten Hero Section")
    add_bullet(doc, "Label kategori: 'Mata Kuliah Keselamatan & Kesehatan Kerja'.")
    add_bullet(doc, "Judul utama: 'K3 Geothermal PT Barito Renewables Energy Tbk'.")
    add_bullet(doc, "Deskripsi singkat: penerapan SMK3 kelas dunia pada hulu-hilir PLTP guna mencegah kecelakaan fatal (Zero Accident).")
    add_bullet(doc, "Kartu informasi utama: Total Daya 875 MW, Area Wellpad & Pipa (Uap Suhu Tinggi), Gas Beracun (Deteksi Gas H2S), Komitmen Utama (Zero Accident), Sertifikat SMK3 & ISO.")
    add_bullet(doc, "Tombol aksi: 'Pelajari Regulasi' dan 'Unduh Template'.")
    apply_heading3_style(doc, "Cara Penggunaan")
    add_numbered(doc, "Baca informasi umum tentang perusahaan dan fokus K3 yang ditampilkan pada hero section.")
    add_numbered(doc, "Klik tombol 'Pelajari Regulasi' untuk langsung menuju halaman Regulasi.")
    add_numbered(doc, "Klik tombol 'Unduh Template' untuk langsung menuju halaman Template.")
    add_image(doc, img("1-beranda/1-hero.png"), "Tampilan Hero Section Halaman Beranda", width=5.8)

    # 2.3 Counter
    apply_heading2_style(doc, "2.3  Statistik Kapasitas (Counter)")
    add_body(doc,
        "Bagian Counter menampilkan data statistik kapasitas operasional PT Barito Renewables Energy Tbk secara "
        "visual dalam format kartu numerik yang menonjol. Data ini memberikan gambaran kuantitatif mengenai skala "
        "operasi perusahaan."
    )
    apply_heading3_style(doc, "Data yang Ditampilkan")
    add_bullet(doc, "377 MW — Kapasitas PLTP Salak.")
    add_bullet(doc, "227 MW — Kapasitas PLTP Wayang Windu (W. Windu).")
    add_bullet(doc, "271 MW — Kapasitas PLTP Darajat.")
    add_bullet(doc, "875 MW — Total Kapasitas PT Barito Renewables Energy Tbk.")
    add_bullet(doc, "0 — Target Kecelakaan Kerja (Zero Accident).")
    add_body(doc,
        "Angka Target Kecelakaan Kerja = 0 mencerminkan komitmen Zero Accident sebagai standar tertinggi SMK3 "
        "yang diterapkan perusahaan secara konsisten.",
        italic=True
    )
    add_image(doc, img("1-beranda/2-counter.png"), "Tampilan Statistik Kapasitas Operasional PT Barito Renewables Energy Tbk", width=5.8)

    # 2.4 Area Operasional
    apply_heading2_style(doc, "2.4  Area Operasional Utama PLTP")
    add_body(doc,
        "Bagian ini menjelaskan tiga area operasional utama yang ada dalam rantai produksi PLTP PT Barito Renewables "
        "Energy Tbk, dari hulu (sumur panas bumi) hingga hilir (transmisi listrik nasional)."
    )
    apply_heading3_style(doc, "Tiga Area Operasional Utama")
    add_bullet(doc, "Area Wellpad (Sumur Panas Bumi) — Fasilitas pengeboran sumur panas bumi dan jaringan pipa transmisi uap suhu tinggi (steam gathering system) dari dalam perut bumi.")
    add_bullet(doc, "Ruang Turbin & Generator (Power House) — Pusat konversi (power plant) yang memutar turbin menggunakan uap panas bumi untuk menghasilkan energi listrik berdaya besar.")
    add_bullet(doc, "Gardu Induk (Switchyard) — Fasilitas kelistrikan tegangan ekstra tinggi untuk menyalurkan energi listrik bersih ke sistem transmisi nasional.")
    add_body(doc,
        "Masing-masing area memiliki karakteristik bahaya spesifik yang diidentifikasi dan dikendalikan dalam "
        "sistem HIRARC yang terdokumentasi pada halaman Identifikasi Bahaya.",
        italic=True
    )
    add_image(doc, img("1-beranda/3-area-operasional.png"), "Tiga Area Operasional Utama PLTP PT Barito Renewables Energy Tbk", width=5.8)

    # 2.5 Komitmen Keselamatan
    apply_heading2_style(doc, "2.5  Komitmen Keselamatan")
    add_body(doc,
        "Bagian Komitmen Keselamatan menguraikan empat pilar utama yang mendasari penerapan SMK3 di PT Barito "
        "Renewables Energy Tbk. Keempat pilar ini menjawab pertanyaan mendasar: Mengapa K3 Geothermal Sangat Krusial?"
    )
    apply_heading3_style(doc, "Empat Pilar Komitmen Keselamatan")
    add_bullet(doc, "Zero Accident Commitment — Mencegah terjadinya kecelakaan fatal melalui penerapan standar keselamatan internasional.")
    add_bullet(doc, "H2S Gas Monitoring — Sistem deteksi dini gas Hidrogen Sulfida (H2S) beracun secara real-time demi melindungi seluruh pekerja.")
    add_bullet(doc, "Electrical Safety Standard — Pengamanan isolasi berlapis dan Lockout/Tagout (LOTO) pada instalasi pembangkit tegangan tinggi.")
    add_bullet(doc, "Sertifikasi & Kepatuhan — Penerapan standar SMK3 PP 50/2012 dan ISO 45001 secara hulu-hilir demi operasional ramah lingkungan.")
    add_body(doc,
        "Gas H2S merupakan bahaya kimia khas industri panas bumi yang bersifat sangat beracun pada konsentrasi "
        "rendah sekalipun. Nilai Ambang Batas (NAB) paparan H2S menurut Permenaker No. 5/2018 adalah 1 ppm, "
        "sehingga sistem monitoring real-time menjadi komponen kritis dalam SMK3 PLTP.",
        italic=True
    )
    add_image(doc, img("1-beranda/4-komitmen-keselamatan.png"), "Empat Pilar Komitmen Keselamatan PT Barito Renewables Energy Tbk", width=5.8)

    # 2.6 Edukasi Video
    apply_heading2_style(doc, "2.6  Edukasi Video K3")
    add_body(doc,
        "Fitur Edukasi Video K3 menyediakan konten multimedia edukatif yang berkaitan dengan pengelolaan risiko "
        "K3 di lingkungan operasional geothermal. Video ini difokuskan pada pengelolaan risiko gas H2S pada "
        "aktivitas bleed off sumur panas bumi Dieng."
    )
    apply_heading3_style(doc, "Informasi Video")
    add_bullet(doc, "Judul: Pengelolaan Risiko Gas H2S (SIGAP) — Dieng.")
    add_bullet(doc, "Topik: Pentingnya mitigasi bahaya gas hidrogen sulfida (H2S) pada aktivitas bleed off sumur panas bumi.")
    add_bullet(doc, "Platform: Video tersedia di YouTube dan hanya dapat diputar langsung di platform tersebut karena dibatasi oleh pemiliknya.")
    apply_heading3_style(doc, "Cara Mengakses Video")
    add_numbered(doc, "Scroll ke bagian 'Edukasi Video K3' pada halaman Beranda.")
    add_numbered(doc, "Baca deskripsi singkat mengenai konten video yang tersedia.")
    add_numbered(doc, "Klik tombol 'Tonton di YouTube' untuk membuka video pada tab atau jendela baru di platform YouTube.")
    add_body(doc,
        "Video ini bersifat terbatas (restricted) sehingga tidak dapat diputar langsung di dalam website. "
        "Pengguna diarahkan untuk menontonnya di platform YouTube guna memastikan konten dapat diakses "
        "secara optimal.",
        italic=True
    )
    add_image(doc, img("1-beranda/5-edukasi-video.png"), "Tampilan Fitur Edukasi Video K3 — Pengelolaan Risiko Gas H2S", width=5.8)

    # 2.7 Struktur Organisasi
    apply_heading2_style(doc, "2.7  Struktur Organisasi Tanggap Darurat & Keselamatan")
    add_body(doc,
        "Bagian ini menampilkan bagan organisasi keselamatan dan tanggap darurat PT Barito Renewables Energy Tbk "
        "secara interaktif. Bagan menggambarkan alur pertanggungjawaban komando operasional serta kepatuhan K3 "
        "dari tingkat direksi hingga divisi teknis."
    )
    apply_heading3_style(doc, "Struktur Hierarki Organisasi")
    add_bullet(doc, "Direktur Utama — Pimpinan Tertinggi & Penanggung Jawab Kebijakan K3.")
    add_bullet(doc, "Manajer Operasi Geothermal (Operasi Pembangkit & Sumur): Divisi Produksi Listrik, Divisi Wellpad dan Pengeboran, Divisi Steam Gathering System.")
    add_bullet(doc, "Manajer Teknik & Pemeliharaan (Pemeliharaan Aset & Fasilitas): Divisi Pemeliharaan PLTP, Divisi Instrumentasi dan Kelistrikan.")
    add_bullet(doc, "Manajer Administrasi & Umum (SDM & Layanan Administrasi): Divisi SDM dan Administrasi.")
    add_bullet(doc, "Manajer Lingkungan & Keberlanjutan (EBTKE & Pengelolaan Limbah): Divisi Pengelolaan Limbah, Pelatihan dan Kepatuhan K3.")
    add_bullet(doc, "Koordinator K3 (Pengawasan & Kepatuhan SMK3): Pengawasan Keselamatan Kerja, Pelatihan dan Kepatuhan K3.")
    apply_heading3_style(doc, "Cara Penggunaan Fitur Bagan Interaktif")
    add_numbered(doc, "Pilih tab 'Bagan Interaktif' untuk melihat struktur organisasi dalam format visual interaktif berbasis web.")
    add_numbered(doc, "Pilih tab 'Bagan Gambar Resmi' untuk melihat versi gambar resmi dari struktur organisasi.")
    add_numbered(doc, "Arahkan kursor ke masing-masing kotak jabatan untuk melihat detail deskripsi peran dan tanggung jawab.")
    add_image(doc, img("1-beranda/6-struktur-organisasi.png"), "Struktur Organisasi Tanggap Darurat & Keselamatan PT Barito Renewables Energy Tbk", width=4.5)

    # 2.8 Tim Mahasiswa
    apply_heading2_style(doc, "2.8  Tim Penyusun Laporan K3")
    add_body(doc,
        "Bagian ini mengidentifikasi dan memperkenalkan tim penyusun website Sistem Manajemen K3, yaitu mahasiswa "
        "Program Studi Sistem Informasi Bisnis, Jurusan Teknologi Informasi, Politeknik Negeri Malang, Kelompok 3 "
        "(Buildmatch), Semester Genap 2025/2026."
    )
    apply_heading3_style(doc, "Anggota Tim Penyusun")
    members = [
        ("01", "Adinda Luluk Hanifah",  "244107060137"),
        ("02", "Boby Rozak Saputra",    "2341760162"),
        ("03", "Justin Fadly Laiya",    "244107060142"),
        ("04", "Rifat Djibran",         "244107060138"),
        ("05", "Rifqi Hilmi Mubarok",   "244107060110"),
        ("06", "Sharon Avrilunnajwa S", "244107060017"),
    ]
    tbl = doc.add_table(rows=1, cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    
    headers = ["No.", "Nama", "NIM"]
    hdr_cells = tbl.rows[0].cells
    for i, h in enumerate(headers):
        set_cell_text_and_style(hdr_cells[i], h, bold=True, font_size=11, bg_hex='F2F2F2', text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.CENTER)
        
    for no, name, nim in members:
        row_cells = tbl.add_row().cells
        set_cell_text_and_style(row_cells[0], no, bold=False, font_size=11, bg_hex=None, text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_text_and_style(row_cells[1], name, bold=False, font_size=11, bg_hex=None, text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.LEFT)
        set_cell_text_and_style(row_cells[2], nim, bold=False, font_size=11, bg_hex=None, text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.CENTER)
        
    # Spacing paragraph after table
    p_space = doc.add_paragraph()
    p_space.paragraph_format.first_line_indent = None
    p_space.paragraph_format.space_after = Pt(12)
    p_space.paragraph_format.line_spacing = 1.0

    add_image(doc, img("1-beranda/7-tim-mahasiswa.png"), "Tim Penyusun Laporan K3 — Kelompok 3 Buildmatch", width=5.8)

    # 2.9 CTA
    apply_heading2_style(doc, "2.9  Call-to-Action (CTA)")
    add_body(doc,
        "Bagian Call-to-Action (CTA) merupakan area ajakan interaktif yang mendorong pengguna untuk menjelajahi "
        "konten inti website, khususnya fitur Identifikasi Bahaya dan Denah Evakuasi. CTA ini terletak menjelang "
        "akhir halaman Beranda."
    )
    apply_heading3_style(doc, "Konten CTA")
    add_bullet(doc, "Judul ajakan: 'Siap Mempelajari Identifikasi Bahaya Geothermal?'")
    add_bullet(doc, "Tombol 'Lihat Identifikasi Bahaya' — mengarahkan pengguna ke halaman Identifikasi Bahaya.")
    add_bullet(doc, "Tombol 'Lihat Denah Evakuasi' — mengarahkan pengguna ke halaman Denah Evakuasi.")
    add_image(doc, img("1-beranda/8-cta.png"), "Tampilan Call-to-Action Menuju Identifikasi Bahaya & Denah Evakuasi", width=5.8)

    # 2.10 Footer
    apply_heading2_style(doc, "2.10  Footer")
    add_body(doc,
        "Footer merupakan bagian penutup yang tampil di bawah setiap halaman website, memuat informasi institusi, "
        "navigasi cepat, dan informasi akademis."
    )
    apply_heading3_style(doc, "Komponen Footer")
    add_bullet(doc, "Identitas website: logo, nama PT Barito Renewables Energy Tbk, deskripsi singkat, dan tag regulasi (UU No. 21/2014, Geothermal K3, ISO 45001).")
    add_bullet(doc, "Navigasi Cepat: Beranda & Profil PT Barito, Dasar Hukum & Regulasi, Identifikasi Bahaya (HIRARC), Denah Evakuasi Gedung, Pusat Unduhan Template.")
    add_bullet(doc, "Informasi akademis: Universitas (Politeknik Negeri Malang), Mata Kuliah (K3), Dosen Pembimbing (Titis Octary Satrio), Semester (Genap 2025/2026), Kelompok (SIB2E — Kelompok 3 Buildmatch).")
    add_bullet(doc, "Copyright: © 2026 PT Barito Renewables Energy Tbk — Dibuat untuk keperluan akademik mata kuliah K3.")
    add_image(doc, img("1-beranda/9-footer.png"), "Tampilan Footer Website Sistem Manajemen K3", width=5.8)

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER 3 — REGULASI
# ══════════════════════════════════════════════════════════════════════════════

def build_chapter3(doc: Document):
    apply_heading1_style(doc, "BAB 3  REGULASI")
    add_body(doc,
        "Halaman Regulasi menyajikan kerangka hukum dan peraturan perundang-undangan yang menjadi landasan "
        "penerapan sistem manajemen K3 di PT Barito Renewables Energy Tbk. Konten pada halaman ini dibagi menjadi "
        "empat bagian utama: perbandingan regulasi, regulasi sektoral, regulasi kunci, dan riwayat perjalanan regulasi."
    )
    apply_heading3_style(doc, "Cara Mengakses Halaman Regulasi")
    add_numbered(doc, "Klik menu 'Regulasi' pada navbar di bagian atas halaman.")
    add_numbered(doc, "Halaman Regulasi akan terbuka dan menampilkan konten secara berurutan dari atas ke bawah.")

    # 3.1 Perbandingan Regulasi
    apply_heading2_style(doc, "3.1  Perbandingan Regulasi: K3 Operasi Panas Bumi vs. SMK3 Umum")
    add_body(doc,
        "Bagian ini menyajikan tabel perbandingan antara regulasi K3 khusus operasi panas bumi (geothermal) dengan "
        "Sistem Manajemen K3 Nasional (SMK3) yang berlaku secara umum. Perbandingan ini bertujuan untuk memberikan "
        "pemahaman mengenai aspek-aspek keselamatan yang bersifat sektoral dan tidak tercakup dalam regulasi umum."
    )
    apply_heading3_style(doc, "Aspek Perbandingan yang Ditampilkan")
    rows_comp = [
        ("Fokus Utama", "Keselamatan operasi instalasi, sumur panas bumi, dan kepala sumur (wellhead)", "Sistem manajemen keselamatan pekerja, administrasi, dan kebijakan K3 organisasi"),
        ("Regulasi Kunci", "UU No. 21/2014 & Permen ESDM No. 38/2017", "UU No. 1/1970 & PP No. 50/2012"),
        ("Bahaya Kimia Spesifik", "Konsentrasi gas beracun alami Hidrogen Sulfida (H2S)", "Debu, kebisingan umum, faktor fisika & kimia umum industri"),
        ("Instansi Pengawas", "Kementerian ESDM (Direktorat Jenderal EBTKE)", "Kementerian Ketenagakerjaan (Disnaker)"),
        ("Sertifikasi Khusus", "Sertifikat Kelayakan Kerja Peralatan (SKKP) panas bumi", "Sertifikasi SMK3 tingkat perusahaan oleh Lembaga Audit"),
    ]
    tbl = doc.add_table(rows=1 + len(rows_comp), cols=3)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    
    hdrs = ["Aspek Perbandingan", "K3 Operasi Panas Bumi", "SMK3 Nasional (PP 50/2012)"]
    hdr_cells = tbl.rows[0].cells
    for i, h in enumerate(hdrs):
        set_cell_text_and_style(hdr_cells[i], h, bold=True, font_size=11, bg_hex='F2F2F2', text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.CENTER)
        
    for ri, (a, b, c) in enumerate(rows_comp):
        row_cells = tbl.rows[ri + 1].cells
        set_cell_text_and_style(row_cells[0], a, bold=True, font_size=10, bg_hex=None, text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.LEFT)
        set_cell_text_and_style(row_cells[1], b, bold=False, font_size=10, bg_hex=None, text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.LEFT)
        set_cell_text_and_style(row_cells[2], c, bold=False, font_size=10, bg_hex=None, text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.LEFT)
        
    # Spacing paragraph after table
    p_space = doc.add_paragraph()
    p_space.paragraph_format.first_line_indent = None
    p_space.paragraph_format.space_after = Pt(12)
    p_space.paragraph_format.line_spacing = 1.0

    add_image(doc, img("2-regulasi/1-perbandingan-regulasi.png"), "Tabel Perbandingan K3 Operasi Panas Bumi vs. SMK3 Nasional", width=5.8)

    # 3.2 Regulasi Sektoral
    apply_heading2_style(doc, "3.2  Regulasi Sektoral: Peraturan Perundangan K3 di Indonesia")
    add_body(doc,
        "Bagian Regulasi Sektoral menampilkan hierarki regulasi keselamatan kerja di Indonesia, baik regulasi umum "
        "maupun yang bersifat khusus untuk industri energi panas bumi. Setiap kartu regulasi memuat nomor regulasi, "
        "jenis regulasi, nama regulasi, dan deskripsi singkat."
    )
    apply_heading3_style(doc, "Regulasi yang Ditampilkan")
    regs = [
        ("UU No. 1/1970", "Undang-Undang", "Keselamatan Kerja",
         "Landasan utama hukum K3 di Indonesia yang mengatur syarat keselamatan di semua tempat kerja darat, laut, maupun udara."),
        ("UU No. 21/2014", "Undang-Undang", "Panas Bumi",
         "Mengatur tentang pemanfaatan panas bumi dari hulu ke hilir, termasuk kewajiban menjaga standar keselamatan operasi dan pengelolaan lingkungan hidup."),
        ("PP No. 50/2012", "Peraturan Pemerintah", "Penerapan SMK3",
         "Peraturan pemerintah yang mewajibkan perusahaan dengan 100+ pekerja atau tingkat risiko tinggi untuk menerapkan sistem manajemen K3."),
        ("Permenaker 12/2015", "Permenaker", "K3 Listrik di Tempat Kerja",
         "Mengatur persyaratan K3 dalam perencanaan, pemasangan, penggunaan, dan pemeliharaan instalasi listrik, sangat relevan untuk area gardu listrik (switchyard)."),
        ("Permenaker 5/2018", "Permenaker", "K3 Lingkungan Kerja",
         "Mengatur Nilai Ambang Batas (NAB) faktor fisika, kimia, biologi, ergonomi, dan psikologi. Menjadi acuan batas aman paparan gas H2S beracun (maks. 1 ppm)."),
        ("Permen ESDM 38/2017", "Permen ESDM", "Pemeriksaan Keselamatan Panas Bumi",
         "Mengatur kelayakan keselamatan instalasi, peralatan pengeboran, dan kepala sumur pada kegiatan usaha panas bumi."),
    ]
    for reg_no, reg_type, reg_name, reg_desc in regs:
        add_info_box(doc,
            f"{reg_no} — {reg_name}  [{reg_type}]",
            reg_desc,
            bg_hex='F9F9F9'
        )
    add_image(doc, img("2-regulasi/2-regulasi-sektoral.png"), "Kartu Regulasi Sektoral K3 di Indonesia", width=4.8)

    # 3.3 Regulasi Kunci
    apply_heading2_style(doc, "3.3  Regulasi Kunci: Dua Regulasi Utama K3 Panas Bumi")
    add_body(doc,
        "Bagian Regulasi Kunci mengulas secara lebih mendalam dua regulasi yang dianggap paling fundamental dalam "
        "pengelolaan K3 PLTP PT Barito Renewables Energy Tbk, yaitu UU No. 21 Tahun 2014 tentang Panas Bumi dan "
        "PP No. 50 Tahun 2012 tentang SMK3."
    )
    apply_heading3_style(doc, "UU No. 21 Tahun 2014 — Hukum Sektoral Panas Bumi")
    add_body(doc,
        "Regulasi khusus yang melandasi tata kelola pemanfaatan energi panas bumi dari eksplorasi hingga eksploitasi "
        "di Indonesia dengan mengedepankan aspek perlindungan lingkungan dan keselamatan kerja."
    )
    add_bullet(doc, "Mewajibkan standar keselamatan instalasi panas bumi.")
    add_bullet(doc, "Mengatur perlindungan lingkungan hidup dan ekosistem.")
    add_bullet(doc, "Mengatur kompetensi teknis Kepala Teknik Panas Bumi (KTPB).")
    add_bullet(doc, "Pengawasan ketat oleh Inspektur Panas Bumi EBTKE.")

    apply_heading3_style(doc, "PP No. 50 Tahun 2012 — Hukum Nasional SMK3")
    add_body(doc,
        "Peraturan Pemerintah yang mewajibkan seluruh badan usaha dengan tingkat risiko bahaya tinggi seperti "
        "Pembangkit Listrik (PLTP) untuk mengintegrasikan manajemen K3 ke dalam sistem manajemen perusahaan."
    )
    add_bullet(doc, "Menerapkan 5 prinsip dasar SMK3 secara terpadu.")
    add_bullet(doc, "Mencegah kecelakaan kerja dan Penyakit Akibat Kerja (PAK).")
    add_bullet(doc, "Meningkatkan efisiensi dan produktivitas kerja karyawan.")
    add_bullet(doc, "Menyediakan audit berkala untuk sertifikasi kepatuhan.")
    add_image(doc, img("2-regulasi/3-regulasi-kunci.png"), "Dua Regulasi Utama K3 Panas Bumi: UU No. 21/2014 & PP No. 50/2012", width=4.8)

    # 3.4 Riwayat Regulasi
    apply_heading2_style(doc, "3.4  Riwayat Regulasi: Perjalanan Regulasi K3 & Panas Bumi")
    add_body(doc,
        "Bagian Riwayat Regulasi menampilkan timeline evolusi dasar hukum keselamatan kerja dan peraturan panas bumi "
        "di Indonesia dalam format garis waktu (timeline) yang interaktif dan mudah dipahami."
    )
    apply_heading3_style(doc, "Tonggak Penting dalam Timeline Regulasi")
    timeline = [
        ("1970", "UU No. 1/1970 tentang Keselamatan Kerja disahkan sebagai tonggak awal regulasi keselamatan nasional."),
        ("2012", "PP No. 50/2012 diterbitkan, mewajibkan sertifikasi SMK3 nasional bagi industri risiko tinggi."),
        ("2014", "UU No. 21/2014 tentang Panas Bumi disahkan, menegaskan aturan keselamatan hulu-hilir energi geothermal."),
        ("2015", "Permenaker No. 12/2015 mengatur K3 instalasi listrik guna mencegah bahaya sengatan listrik di pembangkit."),
        ("2017", "Permen ESDM No. 38/2017 dirilis khusus untuk mengatur standardisasi kelayakan instalasi sumur panas bumi."),
        ("2018", "Permenaker No. 5/2018 memperketat batas aman paparan gas H2S di lingkungan kerja menjadi maksimal 1 ppm."),
        ("2026", "Komitmen terintegrasi PT Barito Renewables Energy dalam pencapaian Zero Accident secara berkelanjutan."),
    ]
    tbl = doc.add_table(rows=len(timeline), cols=2)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    
    for i, (year, desc) in enumerate(timeline):
        row_cells = tbl.rows[i].cells
        set_cell_text_and_style(row_cells[0], year, bold=True, font_size=11, bg_hex='F2F2F2', text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_text_and_style(row_cells[1], desc, bold=False, font_size=11, bg_hex=None, text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.LEFT)
        
    # Spacing paragraph after table
    p_space = doc.add_paragraph()
    p_space.paragraph_format.first_line_indent = None
    p_space.paragraph_format.space_after = Pt(12)
    p_space.paragraph_format.line_spacing = 1.0

    add_image(doc, img("2-regulasi/4-riwayat-regulasi.png"), "Timeline Perjalanan Regulasi K3 & Panas Bumi di Indonesia", width=4.0)

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER 4 — IDENTIFIKASI BAHAYA (HIRARC)
# ══════════════════════════════════════════════════════════════════════════════

def build_chapter4(doc: Document):
    apply_heading1_style(doc, "BAB 4  IDENTIFIKASI BAHAYA (HIRARC)")
    add_body(doc,
        "Halaman Identifikasi Bahaya menerapkan metodologi HIRARC (Hazard Identification, Risk Assessment, and Risk "
        "Control) sebagai kerangka sistematis untuk mengidentifikasi, mengevaluasi, dan mengendalikan risiko K3 di "
        "setiap area operasional PLTP PT Barito Renewables Energy Tbk. Halaman ini terdiri atas tiga bagian utama: "
        "hierarki pengendalian risiko, matriks HIRARC per area, dan matriks penilaian risiko."
    )
    apply_heading3_style(doc, "Cara Mengakses Halaman Identifikasi Bahaya")
    add_numbered(doc, "Klik menu 'Identifikasi Bahaya' pada navbar di bagian atas halaman.")
    add_numbered(doc, "Halaman akan menampilkan breadcrumb navigasi: Beranda › Identifikasi Bahaya & HIRARC.")

    # 4.1 Hierarki Pengendalian
    apply_heading2_style(doc, "4.1  Hierarki Pengendalian Risiko K3")
    add_body(doc,
        "Bagian ini menjelaskan 5 (lima) tingkatan hierarki pengendalian risiko K3 yang diterapkan oleh PT Barito "
        "Renewables Energy Tbk as metode terstruktur dalam mengelola bahaya di lapangan. Hierarki ini "
        "memprioritaskan metode yang paling efektif (eliminasi bahaya di sumber) sebelum mengandalkan Alat "
        "Pelindung Diri (APD) sebagai upaya terakhir."
    )

    levels = [
        ("Level 1 — Eliminasi", "Sangat Tinggi",
         "Menghilangkan bahaya secara permanen dari tempat kerja. Merupakan metode paling efektif.",
         "Menghentikan proses kerja berbahaya secara total atau menutup sumur bocor secara permanen.",
         img("3-identifikasi-bahaya/1-hirarki-pengendalian-risiko-k3-1-eliminasi.png")),
        ("Level 2 — Substitusi", "Tinggi",
         "Mengganti alat, bahan, atau proses yang berbahaya dengan yang lebih aman.",
         "Mengganti katup manual dengan katup otomatis berlindung ganda untuk meminimalkan kontak manusia.",
         img("3-identifikasi-bahaya/1-hirarki-pengendalian-risiko-k3-2-substitusi.png")),
        ("Level 3 — Rekayasa (Engineering)", "Menengah-Tinggi",
         "Melakukan modifikasi fisik pada lingkungan kerja atau peralatan untuk mengurangi bahaya.",
         "Pemasangan detektor gas H2S statis, mesin peredam bising turbin (enclosure), dan machine guarding.",
         img("3-identifikasi-bahaya/1-hirarki-pengendalian-risiko-k3-3-rekayasa-engineering.png")),
        ("Level 4 — Administrasi", "Menengah",
         "Mengubah prosedur kerja, memberikan pelatihan, memasang rambu, dan membatasi waktu kerja.",
         "SOP evakuasi gas H2S, sistem LOTO (Lockout/Tagout), dan izin kerja khusus keselamatan (Work Permit).",
         img("3-identifikasi-bahaya/1-hirarki-pengendalian-risiko-k3-4-administrasi.png")),
        ("Level 5 — APD (Alat Pelindung Diri)", "Rendah (Pilihan Terakhir)",
         "Melindungi pekerja secara langsung dengan alat pelindung. Upaya terakhir setelah metode lain.",
         "Detektor H2S personal, SCBA, ear muffs safety, helm kelas E, sarung tangan dielektrik, body harness.",
         img("3-identifikasi-bahaya/1-hirarki-pengendalian-risiko-k3-5-apd.png")),
    ]

    for title, level, desc, impl, img_path in levels:
        apply_heading3_style(doc, title)
        add_bullet(doc, f"Efektivitas: {level}")
        add_body(doc, desc, first_line_indent=False)
        add_body(doc, f"Penerapan di PLTP: {impl}", italic=True, first_line_indent=False)
        add_image(doc, img_path, f"Hierarki Pengendalian — {title}", width=5.5)

    # 4.2 Matriks HIRARC Semua Area
    apply_heading2_style(doc, "4.2  Matriks HIRARC — Semua Area Operasional")
    add_body(doc,
        "Matriks HIRARC Operasional Geothermal menampilkan daftar lengkap bahaya spesifik, potensi risiko, tingkat "
        "risiko, dan tindakan mitigasi pengendalian K3 di setiap area kerja PLTP. Pengguna dapat memfilter tampilan "
        "data berdasarkan area operasional yang diinginkan."
    )
    apply_heading3_style(doc, "Cara Menggunakan Filter Area")
    add_numbered(doc, "Pada bagian Matriks HIRARC, terdapat tab filter area di atas tabel: Semua Area | Wellpad | Power House | Cooling Tower | Switchyard.")
    add_numbered(doc, "Klik tab 'Semua Area' untuk melihat seluruh data bahaya dari semua area operasional sekaligus.")
    add_numbered(doc, "Klik tab area tertentu (misal: 'Wellpad') untuk menampilkan hanya data bahaya dari area tersebut.")
    add_image(doc, img("3-identifikasi-bahaya/2-identifikasi-bahaya-1-semua-area.png"), "Matriks HIRARC — Tampilan Semua Area Operasional", width=5.5)

    # 4.3 Per Area
    apply_heading2_style(doc, "4.3  Matriks HIRARC — Per Area Operasional")
    add_body(doc,
        "Berikut adalah rincian data HIRARC untuk masing-masing area operasional yang dapat diakses melalui tab filter:"
    )

    areas = [
        ("4.3.1  Area Wellpad (Sumur Panas Bumi)",
         [("Gas Hidrogen Sulfida (H2S) bocor alami.", "Keracunan gas H2S fatal (kematian), luka bakar akibat uap suhu tinggi.", "SANGAT TINGGI", "Pemasangan detektor H2S statis, cek ketebalan pipa berkala (NDT), wind sock, H2S personal monitor, SCBA, coverall tahan panas, safety shoes & helm."),
          ("Pipa uap panas bumi bocor/korosi.", "Luka bakar serius akibat paparan uap suhu tinggi bertekanan.", "SANGAT TINGGI", "Inspeksi rutin pipa, prosedur bleed-off sesuai SOP, APD coverall tahan panas.")],
         img("3-identifikasi-bahaya/2-identifikasi-bahaya-2-wellpad.png")),
        ("4.3.2  Ruang Turbin & Generator (Power House)",
         [("Komponen mekanik turbin berputar cepat.", "Anggota tubuh terjepit/tergulung, cidera serius.", "TINGGI", "Machine guarding, sistem LOTO saat perbaikan, peredam suara turbin (enclosure)."),
          ("Suara bising mesin melebihi 85 dBA.", "Penurunan pendengaran permanen (Noise-Induced Hearing Loss / NIHL).", "TINGGI", "Perlindungan telinga ganda (Earplug & Earmuff), pakaian kerja ketat, sarung tangan mekanik.")],
         img("3-identifikasi-bahaya/2-identifikasi-bahaya-3-power-house.png")),
        ("4.3.3  Menara Pendingin (Cooling Tower)",
         [("Bilah kipas pendingin raksasa & ketinggian menara.", "Terhisap kipas, terjatuh dari ketinggian (fatal).", "TINGGI", "Interlock system mematikan kipas otomatis, pagar pengaman handrail, body harness double lanyard."),
          ("Bakteri Legionella di uap lembab.", "Infeksi pernapasan berat (Legionnaires' Disease).", "TINGGI", "Injeksi pembunuh bakteri berkala, masker N95, safety shoes anti-selip.")],
         img("3-identifikasi-bahaya/2-identifikasi-bahaya-4-cooling-tower.png")),
        ("4.3.4  Gardu Induk (Switchyard)",
         [("Kabel transmisi listrik tegangan tinggi.", "Tersengat listrik (Electrocution), luka bakar akibat loncatan busur api listrik (Arc Flash).", "SANGAT TINGGI", "Pagar isolasi berlapis, rambu bahaya listrik, sistem izin kerja khusus, helm safety kelas E (tahan listrik)."),
          ("Kerusakan isolasi transformator.", "Arc flash, ledakan trafo, kebakaran serius.", "SANGAT TINGGI", "Sepatu & sarung tangan dielektrik, maintenance terjadwal transformator.")],
         img("3-identifikasi-bahaya/2-identifikasi-bahaya-5-switchyard.png")),
    ]

    for area_title, hazards, area_img in areas:
        apply_heading3_style(doc, area_title)
        for sumber, risiko, tingkat, pengendalian in hazards:
            add_body(doc, f"• Sumber Bahaya: {sumber}", first_line_indent=False)
            add_body(doc, f"  Potensi Risiko: {risiko}", first_line_indent=False)
            add_body(doc, f"  Tingkat Risiko: {tingkat}", first_line_indent=False)
            add_body(doc, f"  Pengendalian & APD: {pengendalian}", italic=True, first_line_indent=False)
        add_image(doc, area_img, f"Matriks HIRARC — {area_title.split('  ')[1]}", width=5.5)

    # 4.4 Matriks Penilaian Risiko
    apply_heading2_style(doc, "4.4  Matriks Penilaian Risiko (5×5)")
    add_body(doc,
        "Matriks Penilaian Risiko 5×5 merupakan alat evaluasi kuantitatif yang digunakan untuk menetapkan level "
        "risiko setiap bahaya berdasarkan perkalian dua dimensi: Keparahan (Severity, K) dan Kemungkinan "
        "(Probability, P). Skor risiko = K × P, dengan nilai K dan P masing-masing berkisar antara 1 hingga 5."
    )
    apply_heading3_style(doc, "Skala Keparahan (K)")
    add_bullet(doc, "K1 — Diabaikan: Tidak menimbulkan cedera atau kerugian berarti.")
    add_bullet(doc, "K2 — Ringan: Cedera ringan, tidak perlu perawatan medis intensif.")
    add_bullet(doc, "K3 — Sedang: Cedera memerlukan perawatan medis, hilang hari kerja sementara.")
    add_bullet(doc, "K4 — Berat: Cacat permanen atau cedera parah yang mengubah kemampuan kerja.")
    add_bullet(doc, "K5 — Fatal: Kematian pekerja.")

    apply_heading3_style(doc, "Skala Kemungkinan (P)")
    add_bullet(doc, "P1 — Jarang: Kemungkinan sangat kecil terjadi dalam kondisi normal.")
    add_bullet(doc, "P2 — Kadang: Terjadi sesekali dalam siklus operasi tertentu.")
    add_bullet(doc, "P3 — Sedang: Cukup sering terjadi dalam kondisi operasi normal.")
    add_bullet(doc, "P4 — Sering: Terjadi secara reguler dan berulang.")
    add_bullet(doc, "P5 — Pasti: Hampir pasti terjadi jika tidak ada tindakan pencegahan.")

    apply_heading3_style(doc, "Keterangan Level Risiko & Tindakan")
    risk_levels = [
        ("1–4",   "SANGAT RENDAH", "Pantau secara berkala; tidak memerlukan tindakan segera."),
        ("5–9",   "RENDAH",        "Tinjau dan perbaiki dalam 3 bulan ke depan."),
        ("10–16", "MENENGAH",      "Perbaiki segera dalam 1 bulan; evaluasi prosedur kerja."),
        ("17–24", "TINGGI",        "Tindakan darurat dalam 1 minggu; hentikan sementara jika perlu."),
        ("25",    "SANGAT TINGGI", "Hentikan pekerjaan segera; tindakan segera sebelum melanjutkan."),
    ]
    for skor, level, tindakan in risk_levels:
        add_body(doc, f"Skor {skor} — {level}: {tindakan}", first_line_indent=True)
    add_image(doc, img("3-identifikasi-bahaya/3-matriks-penilaian.png"), "Matriks Penilaian Risiko 5x5 (Keparahan x Kemungkinan)", width=5.5)

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER 5 — DENAH EVAKUASI
# ══════════════════════════════════════════════════════════════════════════════

def build_chapter5(doc: Document):
    apply_heading1_style(doc, "BAB 5  DENAH EVAKUASI")
    add_body(doc,
        "Halaman Denah Evakuasi menyajikan peta jalur penyelamatan, lokasi fasilitas keselamatan (P3K, APAR, "
        "hidran), dan pintu evakuasi darurat di gedung PLTP PT Barito Renewables Energy Tbk. Halaman ini terdiri "
        "atas dua bagian utama: legenda simbol keselamatan dan denah tata letak evakuasi per lantai."
    )
    apply_heading3_style(doc, "Cara Mengakses Halaman Denah Evakuasi")
    add_numbered(doc, "Klik menu 'Denah Evakuasi' pada navbar di bagian atas halaman.")
    add_numbered(doc, "Halaman akan menampilkan breadcrumb navigasi: Beranda › Denah Evakuasi & Keselamatan.")

    # 5.1 Simbol Keselamatan
    apply_heading2_style(doc, "5.1  Legenda Simbol Keselamatan")
    add_body(doc,
        "Sebelum mempelajari denah evakuasi, pengguna diperkenalkan dengan legenda simbol-simbol keselamatan yang "
        "terdapat pada papan denah fisik gedung. Pemahaman terhadap simbol ini sangat penting untuk membaca dan "
        "menginterpretasikan denah evakuasi dengan tepat."
    )
    apply_heading3_style(doc, "Simbol yang Terdapat pada Legenda")
    symbols = [
        ("Jalur Evakuasi", "Rute teraman dan tercepat ditandai garis & panah hijau menuju titik kumpul (Assembly Point)."),
        ("Alat Pemadam Api Ringan (APAR)", "Tabung pemadam merah ditempatkan di lorong & ruangan rawan kebakaran untuk penanganan awal kebakaran."),
        ("Kotak P3K", "Tersedia di area krusial untuk penanganan medis pertama sebelum tenaga medis profesional tiba."),
        ("Hidran Kebakaran", "Terletak di dekat area produksi utama dan tangga darurat untuk pemadaman kebakaran skala besar."),
        ("Lokasi Anda Sekarang", "Pin merah sebagai titik acuan posisi pengguna saat ini pada denah evakuasi."),
    ]
    for sym_name, sym_desc in symbols:
        add_body(doc, f"• {sym_name}: {sym_desc}", first_line_indent=False)
    add_image(doc, img("4-denah-evakuasi/1-simbol-keselamatan.png"), "Legenda Simbol Keselamatan pada Denah Evakuasi Gedung PLTP", width=5.5)

    # 5.2 Lantai 1
    apply_heading2_style(doc, "5.2  Denah Tata Letak & Evakuasi Darurat — Lantai 1 (Area Operasional Utama)")
    add_body(doc,
        "Denah Lantai 1 menampilkan visualisasi blueprint tata ruang, rute evakuasi, dan lokasi fasilitas keselamatan "
        "pada area operasional utama gedung PLTP, yang terdiri atas area produksi turbin, generator, gudang bahan baku, "
        "ruang kontrol, dan workshop perawatan."
    )
    apply_heading3_style(doc, "Fasilitas yang Terdapat di Lantai 1")
    add_bullet(doc, "Area Produksi Utama (Turbin & Generator) — area operasional terluas dan paling kritis.")
    add_bullet(doc, "Gudang Penyimpanan Bahan Baku — penyimpanan material dan suku cadang operasional.")
    add_bullet(doc, "Ruang Kontrol Lantai — pusat pengendalian dan monitoring sistem PLTP.")
    add_bullet(doc, "Workshop Perawatan — area pemeliharaan dan perbaikan peralatan.")
    add_bullet(doc, "Musholla & Toilet — fasilitas pendukung pekerja.")
    add_bullet(doc, "Tangga menuju Lantai 2.")

    apply_heading3_style(doc, "Prosedur Evakuasi Lantai 1")
    add_body(doc,
        "Dalam keadaan darurat, evakuasi diarahkan langsung menuju pintu keluar terdekat di lantai dasar menuju "
        "Titik Kumpul (Assembly Point) di area parkir sebelah barat. Pastikan seluruh personel mengikuti jalur "
        "evakuasi yang ditandai dengan panah hijau pada denah dan rambu fisik di gedung."
    )
    add_bullet(doc, "Assembly Point: Area Parkir Barat.")
    add_bullet(doc, "Rute: langsung menuju pintu keluar (EXIT) terdekat di lantai dasar.")

    apply_heading3_style(doc, "Cara Mengunduh Peta Lantai 1")
    add_numbered(doc, "Pastikan tab 'Lantai 1 (Area Operasional Utama)' aktif/dipilih.")
    add_numbered(doc, "Klik tombol 'Unduh Peta Lantai 1' yang tersedia di bawah peta denah.")
    add_numbered(doc, "File peta akan terunduh dalam format gambar ke perangkat pengguna.")
    add_image(doc, img("4-denah-evakuasi/2-peta-gedung-pltp-1-lantai1.png"), "Denah Tata Letak & Evakuasi Darurat — Lantai 1 (Area Operasional Utama)", width=4.8)
    add_image(doc, img("4-denah-evakuasi/2-peta-gedung-pltp-1-lantai1-unduh.png"), "Tampilan Tombol Unduh Peta Lantai 1", width=4.8)

    # 5.3 Lantai 2
    apply_heading2_style(doc, "5.3  Denah Tata Letak & Evakuasi Darurat — Lantai 2 (Area Manajemen & Administrasi)")
    add_body(doc,
        "Denah Lantai 2 menampilkan blueprint tata ruang dan rute evakuasi pada area manajemen dan administrasi "
        "gedung PLTP, yang terdiri atas ruang rapat, kantor administrasi, laboratorium kontrol kualitas, ruang "
        "server IT, dan kantor staf teknis."
    )
    apply_heading3_style(doc, "Fasilitas yang Terdapat di Lantai 2")
    add_bullet(doc, "Ruang Rapat (Meeting Room) — ruang koordinasi dan rapat manajemen.")
    add_bullet(doc, "Ruang Administrasi (Admin Office) — kantor administrasi dan HRD.")
    add_bullet(doc, "Laboratorium Kontrol Kualitas (QC Lab) — pengujian dan analisis kualitas operasional.")
    add_bullet(doc, "Ruang Server & IT (Server Room) — pusat data dan infrastruktur teknologi informasi.")
    add_bullet(doc, "Kantor Manajemen (Management Office) — ruang kerja pimpinan dan manajer.")
    add_bullet(doc, "Kantor Staf Teknis (Technical Staff Office) — ruang kerja staf teknis lapangan.")
    add_bullet(doc, "Musholla & Toilet — fasilitas pendukung.")
    add_bullet(doc, "Tangga ke Lantai 1.")
    add_bullet(doc, "Area Jatuh Potensial (Potential Fall Area) — area terbuka di bawah pandangan ke titik kumpul.")

    apply_heading3_style(doc, "Prosedur Evakuasi Lantai 2")
    add_body(doc,
        "Penghuni diarahkan menuju tangga darurat secara tertib melalui rute hijau, menuju tangga ke Lantai 1 "
        "atau pintu keluar sekunder di ujung lorong. Perhatian khusus diberikan pada Area Void/Area Jatuh Potensial "
        "(lubang terbuka ke area produksi lantai bawah) — JANGAN mendekati area tersebut saat evakuasi."
    )
    add_bullet(doc, "Rute utama: turun melalui tangga ke Lantai 1, kemudian menuju Assembly Point Area Parkir Barat.")
    add_bullet(doc, "Rute alternatif: pintu keluar sekunder di ujung lorong Lantai 2.")
    add_bullet(doc, "Peringatan Void — Bahaya Jatuh Fisik: hindari area jatuh potensial (lubang terbuka ke area produksi lantai bawah).")

    apply_heading3_style(doc, "Cara Mengunduh Peta Lantai 2")
    add_numbered(doc, "Klik tab 'Lantai 2 (Area Manajemen & Administrasi)' untuk beralih ke tampilan denah lantai 2.")
    add_numbered(doc, "Klik tombol 'Unduh Peta Lantai 2' yang tersedia di bawah peta denah.")
    add_numbered(doc, "File peta akan terunduh dalam format gambar ke perangkat pengguna.")
    add_image(doc, img("4-denah-evakuasi/2-peta-gedung-pltp-2-lantai2.png"), "Denah Tata Letak & Evakuasi Darurat — Lantai 2 (Area Manajemen & Administrasi)", width=4.8)
    add_image(doc, img("4-denah-evakuasi/2-peta-gedung-pltp-2-lantai2-unduh.png"), "Tampilan Tombol Unduh Peta Lantai 2", width=4.8)

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER 6 — TEMPLATE
# ══════════════════════════════════════════════════════════════════════════════

def build_chapter6(doc: Document):
    apply_heading1_style(doc, "BAB 6  TEMPLATE (UNDUHAN)")
    add_body(doc,
        "Halaman Template merupakan Pusat Unduhan Template yang menyediakan enam template dokumen administrasi "
        "K3 operasional panas bumi yang telah terstandarisasi sesuai SMK3 dan PP No. 50/2012. Halaman ini dapat "
        "diakses melalui tombol 'Template' pada navbar atau tombol 'Unduh Template' di Hero Section halaman Beranda."
    )

    apply_heading2_style(doc, "6.1  Daftar Template K3 yang Tersedia")
    add_body(doc,
        "Website menyediakan 6 (enam) template K3 siap unduh yang mencakup berbagai kebutuhan administrasi "
        "keselamatan kerja di lingkungan operasional PLTP PT Barito Renewables Energy Tbk. Seluruh template "
        "dirancang sesuai standar SMK3 dan PP No. 50/2012 serta bersifat gratis untuk keperluan akademik."
    )
    apply_heading3_style(doc, "Cara Mengakses Halaman Template")
    add_numbered(doc, "Klik tombol 'Template' (berwarna hijau) pada navbar di bagian atas halaman; atau")
    add_numbered(doc, "Klik tombol 'Unduh Template' pada Hero Section di halaman Beranda.")

    templates = [
        ("1", "PELAPORAN",    "Formulir Laporan Kecelakaan / Insiden PT Barito Renewables Energy Tbk",
         "DOCX | 148 KB | Rev. 04 (BREN)",
         "Formulir standar pelaporan kecelakaan, near-miss, dan paparan gas H2S berlebih. "
         "Mencakup kronologi kejadian, analisa akar masalah, dan tindakan korektif."),
        ("2", "INSPEKSI",     "Lembar Inspeksi Wellpad & Pipa Uap",
         "XLSX | 92 KB | Rev. 02",
         "Checklist inspeksi harian area wellpad, monitoring kebocoran pipa transmisi uap, "
         "pemeriksaan wind sock, dan kalibrasi detektor H2S statis."),
        ("3", "ADMINISTRASI", "Izin Kerja Kelistrikan (Permit to Work)",
         "DOCX | 74 KB | Rev. 02",
         "Formulir persetujuan kerja (PTW) untuk pekerjaan di area Switchyard atau kelistrikan "
         "tegangan tinggi, dilengkapi checklist prosedur Lockout/Tagout (LOTO)."),
        ("4", "ADMINISTRASI", "Notulen / MOM Rapat Panitia K3 (P2K3)",
         "DOCX | 81 KB | Rev. 03",
         "Template Minutes of Meeting (MOM) rapat bulanan komite keselamatan kerja (P2K3) untuk "
         "membahas kepatuhan audit SMK3 dan tindak lanjut temuan bahaya."),
        ("5", "KESEHATAN",    "Form Pemeriksaan Medis MCU & Tes Paru Karyawan",
         "XLSX | 115 KB | Rev. 02",
         "Template rekam medis berkala karyawan PLTP, berfokus pada kesehatan paru-paru (spirometri) "
         "untuk memitigasi risiko jangka panjang paparan uap gas kimia."),
        ("6", "DARURAT",      "Jadwal Simulasi Tanggap Darurat Kebocoran Gas H2S",
         "XLSX | 98 KB | Rev. 01",
         "Template jadwal, skenario, dan evaluasi latihan berkala penanganan darurat kebocoran gas H2S, "
         "perakitan SCBA, dan evakuasi sesuai arah mata angin."),
    ]

    tbl = doc.add_table(rows=1, cols=4)
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)
    
    hdrs = ["No.", "Kategori & Nama Template", "Format / Versi", "Deskripsi"]
    hdr_cells = tbl.rows[0].cells
    for i, h in enumerate(hdrs):
        set_cell_text_and_style(hdr_cells[i], h, bold=True, font_size=10, bg_hex='F2F2F2', text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.CENTER)
        
    for no, kategori, nama, versi, desc in templates:
        row_cells = tbl.add_row().cells
        set_cell_text_and_style(row_cells[0], no, bold=False, font_size=10, bg_hex=None, text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_text_and_style(row_cells[1], f"[{kategori}]\n{nama}", bold=True, font_size=10, bg_hex=None, text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.LEFT)
        set_cell_text_and_style(row_cells[2], versi, bold=False, font_size=9.5, bg_hex=None, text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.CENTER)
        set_cell_text_and_style(row_cells[3], desc, bold=False, font_size=9.5, bg_hex=None, text_color=BLACK, alignment=WD_ALIGN_PARAGRAPH.LEFT)
        
    # Spacing paragraph after table
    p_space = doc.add_paragraph()
    p_space.paragraph_format.first_line_indent = None
    p_space.paragraph_format.space_after = Pt(12)
    p_space.paragraph_format.line_spacing = 1.0

    add_image(doc, img("5-template/1-template-tersedia.png"),
              "Halaman Pusat Unduhan Template — 6 Template K3 Siap Unduh", width=5.0)

    apply_heading2_style(doc, "6.2  Panduan Cara Menggunakan Template K3")
    add_body(doc,
        "Setelah mengunduh template yang dibutuhkan, pengguna disarankan mengikuti alur penggunaan berikut "
        "agar dokumen K3 yang dihasilkan sesuai standar dan siap digunakan secara resmi di organisasi."
    )

    steps = [
        ("1", "Unduh Template",
         "Pilih template yang sesuai kebutuhan dari daftar yang tersedia, kemudian klik tombol "
         "'Unduh Template' pada kartu template yang dipilih."),
        ("2", "Sesuaikan Konten",
         "Buka file yang telah diunduh menggunakan Microsoft Word (DOCX) atau Microsoft Excel (XLSX). "
         "Edit header, logo perusahaan, nomor dokumen, dan seluruh konten sesuai data serta kebijakan "
         "internal organisasi Anda."),
        ("3", "Dapatkan Persetujuan",
         "Ajukan dokumen yang telah disesuaikan kepada supervisor atau pihak manajemen yang berwenang "
         "untuk dilakukan review dan penandatanganan persetujuan resmi."),
        ("4", "Distribusi & Arsip",
         "Distribusikan dokumen yang telah disetujui kepada pihak-pihak terkait dan simpan salinannya "
         "dalam sistem pengarsipan K3 perusahaan sesuai prosedur yang berlaku."),
    ]
    for no, judul, penjelasan in steps:
        apply_heading3_style(doc, f"Langkah {no}: {judul}")
        add_body(doc, penjelasan)

    add_image(doc, img("5-template/2-panduan-penggunaan.png"),
              "Panduan 4 Langkah Cara Menggunakan Template K3", width=5.8)

    apply_heading2_style(doc, "6.3  Keterbatasan Fitur Unduhan Template")
    add_body(doc,
        "Meskipun enam template K3 telah terdaftar dan ditampilkan pada halaman ini, tombol unduhan pada "
        "masing-masing kartu template saat ini belum dapat menghasilkan berkas yang dapat diunduh secara langsung."
    )
    add_info_box(doc,
        "Catatan Penting — Disclaimer Akademik & Keterbatasan Fitur Unduhan",
        "Semua template pada halaman ini bersifat EDUKATIF untuk keperluan akademik semata. Template tidak "
        "mengandung file asli yang dapat diunduh. Gunakan sebagai referensi format dan konten saat membuat "
        "dokumen K3 nyata di perusahaan. Sesuaikan selalu dengan regulasi dan kebijakan internal organisasi Anda.\n\n"
        "Fitur 'Unduh Template' dipersiapkan sebagai wadah untuk mengunduh template laporan K3 yang nantinya "
        "dapat digunakan pengguna. Namun, dikarenakan file asli template belum diintegrasikan ke dalam sistem, "
        "tombol unduhan belum dapat menghasilkan berkas yang dapat diunduh. Kondisi ini bukan merupakan error "
        "teknis, melainkan disengaja karena konten file template masih dalam tahap persiapan dan akan "
        "diaktifkan sepenuhnya setelah file tersedia.",
        bg_hex='F9F9F9',
        title_color=BLACK
    )

    add_page_break(doc)


# ══════════════════════════════════════════════════════════════════════════════
# CHAPTER 7 — PENUTUP
# ══════════════════════════════════════════════════════════════════════════════

def build_chapter7(doc: Document):
    apply_heading1_style(doc, "BAB 7  PENUTUP")

    apply_heading2_style(doc, "7.1  Kesimpulan")
    add_body(doc,
        "Website Sistem Manajemen K3 PT Barito Renewables Energy Tbk yang dikembangkan oleh Kelompok 3 (Buildmatch), "
        "Program Studi Sistem Informasi Bisnis, Politeknik Negeri Malang, telah berhasil mendokumentasikan secara "
        "komprehensif aspek-aspek utama K3 dalam operasional Pembangkit Listrik Tenaga Panas Bumi (PLTP). Website "
        "ini mencakup lima modul fungsional yang saling melengkapi."
    )
    add_body(doc,
        "Melalui pendekatan berbasis web yang interaktif dan mudah diakses, informasi mengenai regulasi K3, "
        "identifikasi bahaya (HIRARC), denah evakuasi, dan komitmen keselamatan perusahaan dapat dipelajari secara "
        "mandiri oleh mahasiswa dan pemangku kepentingan lainnya. Hal ini sejalan dengan tujuan pembelajaran "
        "mata kuliah K3 di Politeknik Negeri Malang."
    )
    add_body(doc,
        "Penerapan SMK3 yang komprehensif di industri geothermal, sebagaimana diilustrasikan dalam website ini, "
        "merupakan fondasi penting bagi pencapaian Zero Accident dan keberlanjutan operasional PLTP yang aman, "
        "efisien, dan ramah lingkungan."
    )

    apply_heading2_style(doc, "7.2  Saran Pengembangan")
    add_body(doc, "Untuk pengembangan website di masa mendatang, disarankan beberapa hal berikut:")
    add_numbered(doc, "Mengintegrasikan laporan K3 resmi ke dalam fitur Template sehingga fungsi unduhan dapat diaktifkan sepenuhnya.")
    add_numbered(doc, "Menambahkan fitur pencarian (search) pada halaman Regulasi dan Identifikasi Bahaya untuk memudahkan navigasi konten.")
    add_numbered(doc, "Mengembangkan fitur simulasi evakuasi interaktif berbasis denah digital untuk meningkatkan pemahaman prosedur evakuasi.")
    add_numbered(doc, "Menambahkan kalkulator risiko otomatis berbasis matriks 5x5 untuk membantu pengguna dalam menilai risiko secara mandiri.")
    add_numbered(doc, "Memperluas konten video edukasi dengan menambahkan video-video K3 lain yang relevan dan tidak dibatasi platform.")

    apply_heading2_style(doc, "7.3  Referensi Regulasi")
    refs = [
        "Undang-Undang Nomor 1 Tahun 1970 tentang Keselamatan Kerja.",
        "Undang-Undang Nomor 21 Tahun 2014 tentang Panas Bumi.",
        "Peraturan Pemerintah Nomor 50 Tahun 2012 tentang Penerapan Sistem Manajemen Keselamatan dan Kesehatan Kerja.",
        "Peraturan Menteri Ketenagakerjaan Nomor 12 Tahun 2015 tentang Keselamatan dan Kesehatan Kerja Listrik di Tempat Kerja.",
        "Peraturan Menteri Ketenagakerjaan Nomor 5 Tahun 2018 tentang Keselamatan dan Kesehatan Kerja Lingkungan Kerja.",
        "Peraturan Menteri ESDM Nomor 38 Tahun 2017 tentang Pemeriksaan Keselamatan Instalasi dan Peralatan pada Kegiatan Usaha Panas Bumi.",
        "ISO 45001:2018 — Occupational Health and Safety Management Systems.",
        "PT Barito Renewables Energy Tbk. Annual Report & Sustainability Report 2023.",
    ]
    for i, ref in enumerate(refs, 1):
        add_body(doc, f"[{i}]  {ref}", first_line_indent=False)


# ══════════════════════════════════════════════════════════════════════════════
# MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():
    print("Menyusun Manual Book Sistem Manajemen K3 (Skripsi Edition) ...")
    doc = setup_document()

    build_cover(doc)       # Academic cover page with Polinema logo
    build_toc(doc)         # Table of Contents
    build_chapter1(doc)    # Chapter I
    build_chapter2(doc)    # Chapter II
    build_chapter3(doc)    # Chapter III
    build_chapter4(doc)    # Chapter IV
    build_chapter5(doc)    # Chapter V
    build_chapter6(doc)    # Chapter VI
    build_chapter7(doc)    # Chapter VII

    # Save to both standard names as appropriate
    output_path = os.path.join(BASE_DIR, "MANUAL-BOOK-K3-SMK3-Geothermal-FINAL-SKRIPSI.docx")
    doc.save(output_path)
    
    # Also save to the original output name so the user can easily find it or overwrite if they choose
    output_path_2 = os.path.join(BASE_DIR, "MANUAL-BOOK-K3-SMK3-Geothermal-FINAL.docx")
    doc.save(output_path_2)
    
    print(f"\nManual Book berhasil dibuat:")
    print(f"- {output_path}")
    print(f"- {output_path_2}")
    print(f"Ukuran file: {os.path.getsize(output_path):,} bytes")
    print("\nCAT: Buka file di Microsoft Word, tekan Ctrl+A lalu F9 untuk memperbarui Daftar Isi.")


if __name__ == "__main__":
    main()
