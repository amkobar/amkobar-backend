import io
import copy
from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
from lxml import etree


# ─────────────────────────────────────────
# ENTRY POINT
# ─────────────────────────────────────────

def format_document(docx_bytes, profile):
    """
    Main entry point.
    docx_bytes : bytes  — original client docx
    profile    : dict   — formatting profile from AMKOBAR UI
    returns    : bytes  — formatted docx
    """
    src = Document(io.BytesIO(docx_bytes))
    out = Document()

    # Apply page setup from profile
    apply_page_setup(out, profile)

    # Apply base styles
    apply_base_styles(out, profile)

    # Classify paragraphs from source
    paragraphs = list(src.paragraphs)
    cover_paras, body_paras = split_cover_and_body(paragraphs)

    # 1. Copy cover (verbatim formatting, images preserved)
    copy_cover(src, out, cover_paras, profile)

    # 2. Page break after cover
    add_page_break(out)

    # 3. Format body according to profile
    format_body(src, out, body_paras, profile)

    # Save to bytes
    buf = io.BytesIO()
    out.save(buf)
    buf.seek(0)
    return buf.read()


# ─────────────────────────────────────────
# PAGE SETUP
# ─────────────────────────────────────────

def apply_page_setup(doc, p):
    section = doc.sections[0]
    section.page_width  = Cm(p.get('pageWidth',  21.0))
    section.page_height = Cm(p.get('pageHeight', 29.7))
    section.top_margin    = Cm(p.get('marginAtas',  4.0))
    section.bottom_margin = Cm(p.get('marginBawah', 3.0))
    section.left_margin   = Cm(p.get('marginKiri',  4.0))
    section.right_margin  = Cm(p.get('marginKanan', 3.0))


# ─────────────────────────────────────────
# BASE STYLES
# ─────────────────────────────────────────

def apply_base_styles(doc, p):
    font_name  = p.get('font', 'Times New Roman')
    size_isi   = Pt(p.get('sizeIsi',  12))
    size_bab   = Pt(p.get('sizeBab',  14))
    size_sub   = Pt(p.get('sizeSub',  12))
    line_space = _line_spacing(p)

    # Normal style
    normal = doc.styles['Normal']
    normal.font.name      = font_name
    normal.font.size      = size_isi
    normal.paragraph_format.line_spacing      = line_space
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    normal.paragraph_format.space_after       = Pt(0)
    normal.paragraph_format.space_before      = Pt(0)
    _set_font_east_asia(normal, font_name)

    # Heading styles
    _setup_heading(doc, 'Heading 1', font_name, size_bab, line_space, WD_ALIGN_PARAGRAPH.CENTER, space_before=Pt(0), space_after=Pt(12))
    _setup_heading(doc, 'Heading 2', font_name, size_sub, line_space, WD_ALIGN_PARAGRAPH.LEFT,   space_before=Pt(12), space_after=Pt(6))
    _setup_heading(doc, 'Heading 3', font_name, size_sub, line_space, WD_ALIGN_PARAGRAPH.LEFT,   space_before=Pt(6),  space_after=Pt(6))
    _setup_heading(doc, 'Heading 4', font_name, size_sub, line_space, WD_ALIGN_PARAGRAPH.LEFT,   space_before=Pt(6),  space_after=Pt(6))
    _setup_heading(doc, 'Heading 5', font_name, size_sub, line_space, WD_ALIGN_PARAGRAPH.LEFT,   space_before=Pt(6),  space_after=Pt(6))


def _setup_heading(doc, style_name, font_name, size, line_space, align, space_before, space_after):
    try:
        style = doc.styles[style_name]
    except KeyError:
        style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
    style.font.name      = font_name
    style.font.size      = size
    style.font.bold      = True
    style.paragraph_format.alignment         = align
    style.paragraph_format.line_spacing      = line_space
    style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    style.paragraph_format.space_before      = space_before
    style.paragraph_format.space_after       = space_after
    _set_font_east_asia(style, font_name)


# ─────────────────────────────────────────
# COVER — COPY VERBATIM (font, bold, italic, images, alignment)
# ─────────────────────────────────────────

def split_cover_and_body(paragraphs):
    """Everything before first Heading 1/2/3 = cover."""
    cover, body = [], []
    in_body = False
    for p in paragraphs:
        if not in_body and p.style.name.startswith('Heading'):
            in_body = True
        if in_body:
            body.append(p)
        else:
            cover.append(p)
    return cover, body


def copy_cover(src_doc, out_doc, cover_paras, profile):
    font_name = profile.get('font', 'Times New Roman')

    for src_para in cover_paras:
        # Skip purely empty paragraphs that are just spacing artifacts
        if not src_para.text.strip() and not _para_has_images(src_para):
            # Keep as blank line for spacing
            new_p = out_doc.add_paragraph()
            new_p.paragraph_format.space_after  = Pt(0)
            new_p.paragraph_format.space_before = Pt(0)
            continue

        new_p = out_doc.add_paragraph()
        new_p.paragraph_format.space_after  = Pt(0)
        new_p.paragraph_format.space_before = Pt(0)
        new_p.paragraph_format.line_spacing      = _line_spacing(profile)
        new_p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE

        # Preserve alignment
        if src_para.alignment is not None:
            new_p.alignment = src_para.alignment
        else:
            new_p.alignment = WD_ALIGN_PARAGRAPH.CENTER

        # Copy runs (text + images)
        for src_run in src_para.runs:
            # Check if run contains image
            images = src_run._element.findall('.//' + qn('a:blip'), src_run._element.nsmap) if src_run._element.nsmap else []
            drawing = src_run._element.find(qn('w:drawing'))

            if drawing is not None:
                # Copy image drawing element verbatim
                new_run = new_p.add_run()
                new_run._element.append(copy.deepcopy(drawing))
                # Copy image relationships
                _copy_relationships(src_doc, out_doc, src_run._element)
            else:
                # Regular text run
                new_run = new_p.add_run(src_run.text)
                new_run.bold      = src_run.bold
                new_run.italic    = src_run.italic
                new_run.underline = src_run.underline

                # Font size — use source if available, else profile cover size
                if src_run.font.size:
                    new_run.font.size = src_run.font.size
                else:
                    new_run.font.size = Pt(profile.get('sizeCover', 14))

                new_run.font.name = font_name
                _set_run_font_east_asia(new_run, font_name)


def _para_has_images(para):
    return para._element.find('.//' + qn('w:drawing')) is not None


def _copy_relationships(src_doc, out_doc, elem):
    """Copy image relationships (rId) from source to output document."""
    try:
        blips = elem.findall('.//' + qn('a:blip'))
        for blip in blips:
            r_embed = blip.get(qn('r:embed'))
            if r_embed and r_embed in src_doc.part.rels:
                rel = src_doc.part.rels[r_embed]
                if 'image' in rel.reltype:
                    img_part = rel.target_part
                    new_rId = out_doc.part.relate_to(img_part, rel.reltype)
                    blip.set(qn('r:embed'), new_rId)
    except Exception:
        pass  # image copy best-effort


# ─────────────────────────────────────────
# BODY — FORMAT ACCORDING TO PROFILE
# ─────────────────────────────────────────

def format_body(src_doc, out_doc, body_paras, profile):
    font_name  = profile.get('font', 'Times New Roman')
    size_isi   = Pt(profile.get('sizeIsi',  12))
    size_bab   = Pt(profile.get('sizeBab',  14))
    size_sub   = Pt(profile.get('sizeSub',  12))
    line_space = _line_spacing(profile)

    i = 0
    while i < len(body_paras):
        src_para = body_paras[i]
        style_name = src_para.style.name
        text = src_para.text.strip()

        # ── Heading 1 ──
        if style_name == 'Heading 1':
            # Check if next paragraph is also H1 (BAB I + PENDAHULUAN pattern)
            if (i + 1 < len(body_paras)
                    and body_paras[i+1].style.name == 'Heading 1'
                    and _is_bab_only(text)):
                merged = text + ' ' + body_paras[i+1].text.strip()
                i += 2
            else:
                merged = text
                i += 1

            new_p = out_doc.add_paragraph(style='Heading 1')
            new_p.clear()
            run = new_p.add_run(merged.upper())
            run.font.name = font_name
            run.font.size = size_bab
            run.bold = True
            _set_run_font_east_asia(run, font_name)
            # Page break before BAB (not before khusus pages)
            if not _is_khusus(merged):
                _add_page_break_before(new_p)
            continue

        # ── Heading 2 ──
        elif style_name == 'Heading 2':
            new_p = out_doc.add_paragraph(style='Heading 2')
            new_p.clear()
            run = new_p.add_run(text)
            run.font.name = font_name
            run.font.size = size_sub
            run.bold = True
            _set_run_font_east_asia(run, font_name)
            i += 1
            continue

        # ── Heading 3, 4, 5 ──
        elif style_name in ('Heading 3', 'Heading 4', 'Heading 5'):
            new_p = out_doc.add_paragraph(style=style_name)
            new_p.clear()
            run = new_p.add_run(text)
            run.font.name = font_name
            run.font.size = size_sub
            run.bold = True
            _set_run_font_east_asia(run, font_name)
            i += 1
            continue

        # ── List Paragraph ──
        elif style_name == 'List Paragraph':
            new_p = out_doc.add_paragraph(style='List Paragraph')
            new_p.clear()
            new_p.paragraph_format.line_spacing      = line_space
            new_p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            new_p.paragraph_format.space_after        = Pt(0)
            _copy_runs_formatted(src_para, new_p, font_name, size_isi)
            i += 1
            continue

        # ── Caption ──
        elif style_name == 'Caption':
            new_p = out_doc.add_paragraph()
            new_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            new_p.paragraph_format.line_spacing      = line_space
            new_p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            new_p.paragraph_format.space_after        = Pt(6)
            run = new_p.add_run(text)
            run.font.name = font_name
            run.font.size = size_isi
            run.italic    = True
            _set_run_font_east_asia(run, font_name)
            i += 1
            continue

        # ── Normal / body paragraph ──
        else:
            new_p = out_doc.add_paragraph()
            new_p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            new_p.paragraph_format.line_spacing      = line_space
            new_p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            new_p.paragraph_format.space_after        = Pt(0)
            new_p.paragraph_format.first_line_indent  = _first_line_indent(profile)
            _copy_runs_formatted(src_para, new_p, font_name, size_isi)
            i += 1
            continue


def _copy_runs_formatted(src_para, new_p, font_name, size_isi):
    """Copy runs preserving bold/italic/underline, override font and size."""
    for src_run in src_para.runs:
        drawing = src_run._element.find(qn('w:drawing'))
        if drawing is not None:
            new_run = new_p.add_run()
            new_run._element.append(copy.deepcopy(drawing))
        else:
            new_run = new_p.add_run(src_run.text)
            new_run.bold      = src_run.bold
            new_run.italic    = src_run.italic
            new_run.underline = src_run.underline
            new_run.font.name = font_name
            new_run.font.size = size_isi
            _set_run_font_east_asia(new_run, font_name)


# ─────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────

def _line_spacing(profile):
    spasi = str(profile.get('spasi', '1.5'))
    mapping = {'1.0': 1.0, '1.5': 1.5, '2.0': 2.0}
    return mapping.get(spasi, 1.5)


def _first_line_indent(profile):
    # Default: 1.25cm indent (standard academic)
    indent_cm = profile.get('indentParagraf', 1.25)
    return Cm(indent_cm)


def _is_bab_only(text):
    import re
    return bool(re.match(r'^BAB\s+[IVXivx\d]+$', text.strip(), re.IGNORECASE))


def _is_khusus(text):
    import re
    patterns = [
        r'^(LEMBAR|HALAMAN PENGESAHAN|KATA PENGANTAR|PRAKATA)',
        r'^(DAFTAR ISI|DAFTAR TABEL|DAFTAR GAMBAR|DAFTAR LAMPIRAN)',
        r'^(ABSTRAK|ABSTRACT|RINGKASAN|DAFTAR PUSTAKA|REFERENSI|LAMPIRAN)',
    ]
    for pat in patterns:
        if re.match(pat, text.strip(), re.IGNORECASE):
            return True
    return False


def add_page_break(doc):
    p = doc.add_paragraph()
    run = p.add_run()
    run.add_break(WD_LINE_SPACING.MULTIPLE.__class__.__mro__[0])  # fallback
    p._element.clear()
    br = OxmlElement('w:br')
    br.set(qn('w:type'), 'page')
    r = OxmlElement('w:r')
    r.append(br)
    p._element.append(r)


def _add_page_break_before(para):
    pPr = para._element.get_or_add_pPr()
    pb = OxmlElement('w:pageBreakBefore')
    pPr.append(pb)


def _set_font_east_asia(style, font_name):
    try:
        rPr = style.element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.append(rFonts)
        rFonts.set(qn('w:eastAsia'), font_name)
        rFonts.set(qn('w:cs'), font_name)
    except Exception:
        pass


def _set_run_font_east_asia(run, font_name):
    try:
        rPr = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.append(rFonts)
        rFonts.set(qn('w:eastAsia'), font_name)
        rFonts.set(qn('w:cs'), font_name)
    except Exception:
        pass
