"""Verified docx helper library for SOP-outline-to-docx builds.

Reusable, battle-tested functions for producing a branded, multi-level,
TOC-bearing Word document from an SOP outline. Used by the
`sop-outline-to-docx` skill.

Brand: steel blue #1B3A5C / orange #E8712C / Noto Sans CJK SC.
"""

from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

# ---- Brand constants ----
STEEL = RGBColor(0x1B, 0x3A, 0x5C)
ORANGE = RGBColor(0xE8, 0x71, 0x2C)
LIGHT = RGBColor(0x55, 0x55, 0x55)
STEEL_HEX = "1B3A5C"
ORANGE_HEX = "E8712C"
FONT = "Noto Sans CJK SC"


def _set_run(run, size=10.5, bold=False, color=None):
    """Style a run: CJK-safe font + size + color."""
    run.font.name = FONT
    run.font.size = Pt(size)
    run.bold = bold
    if color is not None:
        run.font.color.rgb = color
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn('w:eastAsia'), FONT)
    rfonts.set(qn('w:ascii'), FONT)
    rfonts.set(qn('w:hAnsi'), FONT)


def set_normal_font(doc):
    """Set the document Normal style to the CJK font at 10.5pt."""
    st = doc.styles['Normal']
    st.font.name = FONT
    st.font.size = Pt(10.5)
    rpr = st.element.get_or_add_rPr()
    rfonts = rpr.get_or_add_rFonts()
    rfonts.set(qn('w:eastAsia'), FONT)
    rfonts.set(qn('w:ascii'), FONT)
    rfonts.set(qn('w:hAnsi'), FONT)


def add_heading(doc, text, level=1, color=None):
    """Add a heading with correct size, color, AND w:outlineLvl (so TOC grabs it)."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(text)
    sizes = {1: 16, 2: 13, 3: 11.5}
    sz = sizes.get(level, 11)
    if color is None:
        color = STEEL if level <= 1 else (ORANGE if level == 3 else STEEL)
    _set_run(r, size=sz, bold=True, color=color)
    pPr = p._p.get_or_add_pPr()
    ol = OxmlElement('w:outlineLvl')
    ol.set(qn('w:val'), str(level - 1))
    pPr.append(ol)
    return p


def add_para(doc, text, size=10.5, bold=False, color=None,
              space_before=0, space_after=4, align=None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(space_before)
    p.paragraph_format.space_after = Pt(space_after)
    p.paragraph_format.line_spacing = 1.25
    if align:
        p.alignment = align
    r = p.add_run(text)
    _set_run(r, size=size, bold=bold, color=color)
    return p


def add_bullet(doc, text, size=10.5, bold_lead=None):
    """List bullet. SECOND positional arg is a LABEL string, not a size.

    Guard: if `size` is actually a str, treat it as the bold lead-in.
    """
    if isinstance(size, str):
        bold_lead = size
        size = 10.5
    p = doc.add_paragraph(style='List Bullet')
    p.paragraph_format.space_after = Pt(2)
    p.paragraph_format.line_spacing = 1.15
    if bold_lead:
        r = p.add_run(bold_lead + '：')
        _set_run(r, size=size, bold=True, color=STEEL)
        r2 = p.add_run(text)
        _set_run(r2, size=size)
    else:
        r = p.add_run(text)
        _set_run(r, size=size)
    return p


def _shade(cell, hexcolor):
    tcPr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), hexcolor)
    tcPr.append(shd)


def _borders(cell):
    tcPr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement('w:tcBorders')
    for edge in ('top', 'left', 'bottom', 'right'):
        e = OxmlElement(f'w:{edge}')
        e.set(qn('w:val'), 'single')
        e.set(qn('w:sz'), '4')
        e.set(qn('w:space'), '0')
        e.set(qn('w:color'), 'B0B0B0')
        borders.append(e)
    tcPr.append(borders)


def add_table(doc, rows, fontsize=9, header_bg=STEEL_HEX, first_col_bold=False):
    """Render a list-of-lists as a branded, bordered, zebra-striped table."""
    if not rows:
        return None
    nrows = len(rows)
    ncols = max(len(r) for r in rows)
    t = doc.add_table(rows=nrows, cols=ncols)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    t.autofit = True
    t.style = 'Table Grid'
    for i, row in enumerate(rows):
        for j in range(ncols):
            cell = t.cell(i, j)
            cell.text = ''
            _borders(cell)
            val = row[j] if j < len(row) else ''
            p = cell.paragraphs[0]
            p.paragraph_format.space_before = Pt(1)
            p.paragraph_format.space_after = Pt(1)
            r = p.add_run(str(val))
            if i == 0:
                _shade(cell, header_bg)
                _set_run(r, size=fontsize, bold=True, color=RGBColor(0xFF, 0xFF, 0xFF))
            else:
                if first_col_bold and j == 0:
                    _set_run(r, size=fontsize, bold=True, color=STEEL)
                else:
                    _set_run(r, size=fontsize)
                if i % 2 == 0:
                    _shade(cell, "F2F5F8")
    return t


def add_tip(doc, text, label='提示', color=ORANGE):
    """Orange-left-border callout box (for 易混淆点 / 写法心得 / 比喻)."""
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(4)
    p.paragraph_format.space_after = Pt(6)
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement('w:pBdr')
    left = OxmlElement('w:left')
    left.set(qn('w:val'), 'single')
    left.set(qn('w:sz'), '18')
    left.set(qn('w:space'), '8')
    left.set(qn('w:color'), ORANGE_HEX)
    pbdr.append(left)
    pPr.append(pbdr)
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), 'FDF1E7')
    pPr.append(shd)
    r = p.add_run(f'【{label}】')
    _set_run(r, size=9.5, bold=True, color=color)
    r2 = p.add_run(text)
    _set_run(r2, size=9.5)
    return p


def add_toc(doc):
    """Insert a Word TOC field. MUST be called or there is no TOC.

    The user must update fields after opening: Ctrl+A → F9.
    """
    p = doc.add_paragraph()
    r1 = p.add_run()
    b = OxmlElement('w:fldChar')
    b.set(qn('w:fldCharType'), 'begin')
    instr = OxmlElement('w:instrText')
    instr.set(qn('xml:space'), 'preserve')
    instr.text = 'TOC \\o "1-3" \\h \\z \\u'
    sep = OxmlElement('w:fldChar')
    sep.set(qn('w:fldCharType'), 'separate')
    r1._r.append(b)
    r1._r.append(instr)
    r1._r.append(sep)
    r2 = p.add_run('（打开后按 Ctrl+A 全选 → 按 F9 更新域，目录即显示）')
    _set_run(r2, size=10, color=LIGHT)
    r3 = p.add_run()
    e = OxmlElement('w:fldChar')
    e.set(qn('w:fldCharType'), 'end')
    r3._r.append(e)


def add_cover(doc, title_cn, title_en=None, subtitle=None, meta_lines=None):
    """Branded cover page, followed by a page break."""
    doc.add_paragraph().paragraph_format.space_after = Pt(60)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(title_cn)
    _set_run(r, size=26, bold=True, color=STEEL)
    if title_en:
        p2 = doc.add_paragraph()
        p2.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r2 = p2.add_run(title_en)
        _set_run(r2, size=13, bold=False, color=ORANGE)
    if subtitle:
        p3 = doc.add_paragraph()
        p3.alignment = WD_ALIGN_PARAGRAPH.CENTER
        p3.paragraph_format.space_before = Pt(10)
        r3 = p3.add_run(subtitle)
        _set_run(r3, size=11, color=LIGHT)
    for line in (meta_lines or []):
        pm = doc.add_paragraph()
        pm.alignment = WD_ALIGN_PARAGRAPH.CENTER
        pm.paragraph_format.space_before = Pt(4)
        rm = pm.add_run(line)
        _set_run(rm, size=10.5, color=LIGHT)
    doc.add_page_break()
