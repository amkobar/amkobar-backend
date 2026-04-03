import io
import copy
from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.enum.style import WD_STYLE_TYPE
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def format_document(docx_bytes, profile):
    src = Document(io.BytesIO(docx_bytes))
    out = Document()
    apply_page_setup(out, profile)
    apply_base_styles(out, profile)
    paragraphs = list(src.paragraphs)
    cover_paras, body_paras = split_cover_and_body(paragraphs)
    copy_cover(src, out, cover_paras, profile)
    add_page_break(out)
    format_body(src, out, body_paras, profile)
    buf = io.BytesIO()
    out.save(buf)
    buf.seek(0)
    return buf.read()

def apply_page_setup(doc, p):
    section = doc.sections[0]
    section.page_width    = Cm(p.get('pageWidth',  21.0))
    section.page_height   = Cm(p.get('pageHeight', 29.7))
    section.top_margin    = Cm(p.get('marginAtas',  4.0))
    section.bottom_margin = Cm(p.get('marginBawah', 3.0))
    section.left_margin   = Cm(p.get('marginKiri',  4.0))
    section.right_margin  = Cm(p.get('marginKanan', 3.0))

def apply_base_styles(doc, p):
    font_name  = p.get('font', 'Times New Roman')
    size_isi   = Pt(p.get('sizeIsi',  12))
    size_bab   = Pt(p.get('sizeBab',  14))
    size_sub   = Pt(p.get('sizeSub',  12))
    line_space = _line_spacing_val(p)
    normal = doc.styles['Normal']
    normal.font.name = font_name
    normal.font.size = size_isi
    normal.paragraph_format.line_spacing      = line_space
    normal.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    normal.paragraph_format.space_after       = Pt(0)
    normal.paragraph_format.space_before      = Pt(0)
    _set_font_east_asia(normal, font_name)
    _setup_heading(doc, 'Heading 1', font_name, size_bab, line_space, WD_ALIGN_PARAGRAPH.CENTER, Pt(0),  Pt(12))
    _setup_heading(doc, 'Heading 2', font_name, size_sub, line_space, WD_ALIGN_PARAGRAPH.LEFT,   Pt(12), Pt(6))
    _setup_heading(doc, 'Heading 3', font_name, size_sub, line_space, WD_ALIGN_PARAGRAPH.LEFT,   Pt(6),  Pt(6))
    _setup_heading(doc, 'Heading 4', font_name, size_sub, line_space, WD_ALIGN_PARAGRAPH.LEFT,   Pt(6),  Pt(6))
    _setup_heading(doc, 'Heading 5', font_name, size_sub, line_space, WD_ALIGN_PARAGRAPH.LEFT,   Pt(6),  Pt(6))

def _setup_heading(doc, style_name, font_name, size, line_space, align, space_before, space_after):
    try:
        style = doc.styles[style_name]
    except KeyError:
        style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
    style.font.name  = font_name
    style.font.size  = size
    style.font.bold  = True
    style.paragraph_format.alignment         = align
    style.paragraph_format.line_spacing      = line_space
    style.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
    style.paragraph_format.space_before      = space_before
    style.paragraph_format.space_after       = space_after
    _set_font_east_asia(style, font_name)

def split_cover_and_body(paragraphs):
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
    font_name  = profile.get('font', 'Times New Roman')
    line_space = _line_spacing_val(profile)
    for src_para in cover_paras:
        has_image = _para_has_images(src_para)
        if not src_para.text.strip() and not has_image:
            new_p = out_doc.add_paragraph()
            new_p.paragraph_format.space_after  = Pt(0)
            new_p.paragraph_format.space_before = Pt(0)
            continue
        new_p = out_doc.add_paragraph()
        new_p.paragraph_format.space_after       = Pt(0)
        new_p.paragraph_format.space_before      = Pt(0)
        new_p.paragraph_format.line_spacing      = line_space
        new_p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
        if src_para.alignment is not None:
            new_p.alignment = src_para.alignment
        else:
            new_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        for src_run in src_para.runs:
            drawing = src_run._element.find(qn('w:drawing'))
            if drawing is not None:
                new_drawing = copy.deepcopy(drawing)
                _remap_image_rels(new_drawing, src_doc, out_doc)
                new_run = new_p.add_run()
                new_run._element.append(new_drawing)
            else:
                new_run = new_p.add_run(src_run.text)
                new_run.bold      = src_run.bold
                new_run.italic    = src_run.italic
                new_run.underline = src_run.underline
                if src_run.font.size:
                    new_run.font.size = src_run.font.size
                else:
                    new_run.font.size = Pt(profile.get('sizeCover', 14))
                new_run.font.name = font_name
                _set_run_font_east_asia(new_run, font_name)

def _para_has_images(para):
    return para._element.find('.//' + qn('w:drawing')) is not None

def _remap_image_rels(drawing_elem, src_doc, out_doc):
    try:
        blips = drawing_elem.findall('.//' + qn('a:blip'))
        for blip in blips:
            r_embed = blip.get(qn('r:embed'))
            if not r_embed or r_embed not in src_doc.part.rels:
                continue
            rel = src_doc.part.rels[r_embed]
            if 'image' not in rel.reltype:
                continue
            new_rId = out_doc.part.relate_to(
                rel.target_part,
                'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image'
            )
            blip.set(qn('r:embed'), new_rId)
    except Exception:
        pass

def format_body(src_doc, out_doc, body_paras, profile):
    font_name  = profile.get('font', 'Times New Roman')
    size_isi   = Pt(profile.get('sizeIsi',  12))
    size_bab   = Pt(profile.get('sizeBab',  14))
    size_sub   = Pt(profile.get('sizeSub',  12))
    line_space = _line_spacing_val(profile)
    i = 0
    while i < len(body_paras):
        src_para   = body_paras[i]
        style_name = src_para.style.name
        text       = src_para.text.strip()
        if style_name == 'Heading 1':
            if (i + 1 < len(body_paras) and body_paras[i+1].style.name == 'Heading 1' and _is_bab_only(text)):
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
            if not _is_khusus(merged):
                _add_page_break_before(new_p)
            continue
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
        elif style_name == 'List Paragraph':
            new_p = out_doc.add_paragraph(style='List Paragraph')
            new_p.clear()
            new_p.paragraph_format.line_spacing      = line_space
            new_p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            new_p.paragraph_format.space_after        = Pt(0)
            _copy_runs_formatted(src_para, new_p, font_name, size_isi)
            i += 1
            continue
        elif style_name == 'Caption':
            new_p = out_doc.add_paragraph()
            new_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
            new_p.paragraph_format.line_spacing      = line_space
            new_p.paragraph_format.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            new_p.paragraph_format.space_after        = Pt(6)
            run = new_p.add_run(text)
            run.font.name  = font_name
            run.font.size  = size_isi
            run.italic     = True
            _set_run_font_east_asia(run, font_name)
            i += 1
            continue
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

def _line_spacing_val(profile):
    spasi = str(profile.get('spasi', '1.5'))
    return {'1.0': 1.0, '1.5': 1.5, '2.0': 2.0}.get(spasi, 1.5)

def _first_line_indent(profile):
    return Cm(profile.get('indentParagraf', 1.25))

def _is_bab_only(text):
    import re
    return bool(re.match(r'^BAB\s+[IVXivx\d]+$', text.strip(), re.IGNORECASE))

def _is_khusus(text):
    import re
    patterns = [r'^(LEMBAR|HALAMAN PENGESAHAN|KATA PENGANTAR|PRAKATA)', r'^(DAFTAR ISI|DAFTAR TABEL|DAFTAR GAMBAR|DAFTAR LAMPIRAN)', r'^(ABSTRAK|ABSTRACT|RINGKASAN|DAFTAR PUSTAKA|REFERENSI|LAMPIRAN)']
    for pat in patterns:
        if re.match(pat, text.strip(), re.IGNORECASE):
            return True
    return False

def add_page_break(doc):
    p = doc.add_paragraph()
    p._element.clear()
    br = OxmlElement('w:br')
    br.set(qn('w:type'), 'page')
    r = OxmlElement('w:r')
    r.append(br)
    p._element.append(r)

def _add_page_break_before(para):
    pPr = para._element.get_or_add_pPr()
    pb  = OxmlElement('w:pageBreakBefore')
    pPr.append(pb)

def _set_font_east_asia(style, font_name):
    try:
        rPr    = style.element.get_or_add_rPr()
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
        rPr    = run._element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is None:
            rFonts = OxmlElement('w:rFonts')
            rPr.append(rFonts)
        rFonts.set(qn('w:eastAsia'), font_name)
        rFonts.set(qn('w:cs'), font_name)
    except Exception:
        pass
