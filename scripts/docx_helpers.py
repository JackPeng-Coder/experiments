# -*- coding: utf-8 -*-
"""DOCX 排版辅助函数：样式、表格、边框、字段、富文本。"""
import re
from docx.shared import Cm, Pt, RGBColor, Emu
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.oxml import parse_xml
from mathify import texify, latex_to_omml_xml, normalize_inline_chem

# ---------- 基础 ----------

def rgb(hexstr):
    hexstr = hexstr.lstrip('#')
    return RGBColor(int(hexstr[0:2], 16), int(hexstr[2:4], 16), int(hexstr[4:6], 16))

def mono_color(hexstr):
    """将任意颜色转为灰度色值：保证全文黑白灰、无彩色元素。"""
    if not hexstr:
        return hexstr
    h = hexstr.lstrip('#')
    if len(h) != 6:
        return hexstr
    try:
        r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    except ValueError:
        return hexstr
    # 保持很浅的边框/背景色仍为浅灰；文字色转深灰
    y = int(0.299 * r + 0.587 * g + 0.114 * b)
    if y > 225:
        y = 210
    return f'{y:02X}{y:02X}{y:02X}'

def set_run_font(run, east='宋体', ascii_f='Calibri', size=10.5, bold=None, italic=None, color=None):
    # 兼容直接以第6个位置参数传入颜色的调用
    if isinstance(italic, str) and color is None:
        color = italic; italic = None
    run.font.name = ascii_f
    run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color:
        run.font.color.rgb = rgb(mono_color(color))
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts'); rPr.insert(0, rFonts)
    rFonts.set(qn('w:eastAsia'), east)
    rFonts.set(qn('w:ascii'), ascii_f)
    rFonts.set(qn('w:hAnsi'), ascii_f)

def _inject_omml_rpr(root, size, color=None, east='宋体'):
    """为 OMML 中的每个 m:r 注入字号/颜色，使其与所在段落字号一致。"""
    sz = str(int(round(size * 2)))
    for r in root.iter(qn('m:r')):
        w_rPr = OxmlElement('w:rPr')
        rFonts = OxmlElement('w:rFonts')
        rFonts.set(qn('w:ascii'), 'Cambria Math'); rFonts.set(qn('w:hAnsi'), 'Cambria Math')
        rFonts.set(qn('w:eastAsia'), east); rFonts.set(qn('w:cs'), 'Cambria Math')
        w_rPr.append(rFonts)
        if color:
            c = OxmlElement('w:color'); c.set(qn('w:val'), mono_color(color)); w_rPr.append(c)
        szEl = OxmlElement('w:sz'); szEl.set(qn('w:val'), sz); w_rPr.append(szEl)
        szCs = OxmlElement('w:szCs'); szCs.set(qn('w:val'), sz); w_rPr.append(szCs)
        m_rPr = r.find(qn('m:rPr'))
        if m_rPr is not None:
            m_rPr.addnext(w_rPr)
        else:
            r.insert(0, w_rPr)

def append_omml(paragraph, latex, size=10.5, color=None):
    try:
        xml = latex_to_omml_xml(latex)
        el = parse_xml(xml)
        _inject_omml_rpr(el, size, color)
        paragraph._p.append(el)
    except Exception as e:
        r = paragraph.add_run(latex)
        set_run_font(r, size=size, color=color or '1F2933')

def add_rich(paragraph, text, east='宋体', ascii_f='Calibri', size=10.5, color='1F2933', bold=False,
             italic=False, primary=None, bold_color=None):
    """支持 **加粗** 与 $...$（自动识别公式并经 LaTeX→OMML 渲染）的富文本。"""
    text = texify(text or '')
    parts = re.split(r'(\*\*.*?\*\*)', text)
    for part in parts:
        if not part:
            continue
        is_bold = part.startswith('**') and part.endswith('**') and len(part) >= 4
        s = part[2:-2] if is_bold else part
        # 处理行内公式
        subparts = re.split(r'(\$[^$]+\$)', s)
        for sp in subparts:
            if not sp:
                continue
            if sp.startswith('$') and sp.endswith('$') and len(sp) >= 3:
                append_omml(paragraph, sp[1:-1], size=size, color=color)
            else:
                sp = normalize_inline_chem(sp)
                r = paragraph.add_run(sp)
                set_run_font(r, east=east, ascii_f=ascii_f, size=size,
                             bold=(True if is_bold else bold), italic=italic,
                             color=(bold_color if (is_bold and bold_color) else color))
    return paragraph

def para_fmt(p, before=0, after=0, line=1.18, align=None, keep_next=False, keep_together=False,
             left=None, first=None, right=None, page_break=False):
    pf = p.paragraph_format
    pf.space_before = Pt(before)
    pf.space_after = Pt(after)
    pf.line_spacing = line
    if align is not None:
        p.alignment = align
    pf.keep_with_next = keep_next
    pf.keep_together = keep_together
    pf.widow_control = True
    if left is not None:
        pf.left_indent = Cm(left)
    if right is not None:
        pf.right_indent = Cm(right)
    if first is not None:
        pf.first_line_indent = Cm(first)
    if page_break:
        pf.page_break_before = True
    return p

def add_bottom_border(paragraph, color='D9DEE5', sz=6, space=2):
    color = 'B3B3B3'
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = pPr.find(qn('w:pBdr'))
    if pBdr is None:
        pBdr = OxmlElement('w:pBdr'); pPr.append(pBdr)
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single'); bottom.set(qn('w:sz'), str(sz))
    bottom.set(qn('w:space'), str(space)); bottom.set(qn('w:color'), color)
    pBdr.append(bottom)

def add_top_border(paragraph, color='D9DEE5', sz=6, space=2):
    color = 'B3B3B3'
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = pPr.find(qn('w:pBdr'))
    if pBdr is None:
        pBdr = OxmlElement('w:pBdr'); pPr.append(pBdr)
    top = OxmlElement('w:top')
    top.set(qn('w:val'), 'single'); top.set(qn('w:sz'), str(sz))
    top.set(qn('w:space'), str(space)); top.set(qn('w:color'), color)
    pBdr.append(top)

def add_left_border(paragraph, color='1F4E79', sz=18, space=6):
    # 纯白极简：不使用装饰性左边条
    return paragraph

def add_para_border(paragraph, color='D9DEE5', sz=4, space=4):
    color = 'BFBFBF'
    pPr = paragraph._p.get_or_add_pPr()
    pBdr = OxmlElement('w:pBdr')
    for side in ('top', 'left', 'bottom', 'right'):
        el = OxmlElement('w:' + side)
        el.set(qn('w:val'), 'single'); el.set(qn('w:sz'), str(sz))
        el.set(qn('w:space'), str(space)); el.set(qn('w:color'), color)
        pBdr.append(el)
    pPr.append(pBdr)

def shade_paragraph(paragraph, fill='F3F5F7'):
    # 纯白背景：不使用段落底纹
    return paragraph

def add_page_number_field(paragraph, prefix='— 第 ', suffix=' 页 —', size=8.5, color='7A8494'):
    def _run(t):
        r = paragraph.add_run(t); set_run_font(r, size=size, color=color)
    _run(prefix)
    r = paragraph.add_run()
    fld_begin = OxmlElement('w:fldChar'); fld_begin.set(qn('w:fldCharType'), 'begin')
    instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = ' PAGE '
    fld_sep = OxmlElement('w:fldChar'); fld_sep.set(qn('w:fldCharType'), 'separate')
    t = OxmlElement('w:t'); t.text = '1'
    fld_end = OxmlElement('w:fldChar'); fld_end.set(qn('w:fldCharType'), 'end')
    r._r.append(fld_begin); r._r.append(instr); r._r.append(fld_sep); r._r.append(t); r._r.append(fld_end)
    set_run_font(r, size=size, color=color)
    _run(suffix)

def set_section_page_number(section, fmt='decimal', start=1):
    sectPr = section._sectPr
    for el in sectPr.findall(qn('w:pgNumType')):
        sectPr.remove(el)
    pgNum = OxmlElement('w:pgNumType')
    pgNum.set(qn('w:fmt'), fmt)
    pgNum.set(qn('w:start'), str(start))
    sectPr.insert_element_before(pgNum, 'w:cols', 'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg',
                                 'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid', 'w:printerSettings')
    return pgNum

# ---------- 表格 ----------

def set_cell_shading(cell, fill):
    # 纯白背景：所有单元格一律白底
    tcPr = cell._tc.get_or_add_tcPr()
    shd = tcPr.find(qn('w:shd'))
    if shd is None:
        shd = OxmlElement('w:shd'); tcPr.append(shd)
    shd.set(qn('w:val'), 'clear'); shd.set(qn('w:color'), 'auto'); shd.set(qn('w:fill'), 'FFFFFF')

def set_cell_width(cell, cm):
    cell.width = Cm(cm)
    tcPr = cell._tc.get_or_add_tcPr()
    tcW = tcPr.find(qn('w:tcW'))
    if tcW is None:
        tcW = OxmlElement('w:tcW'); tcPr.insert(0, tcW)
    tcW.set(qn('w:w'), str(int(cm * 567))); tcW.set(qn('w:type'), 'dxa')

def set_cell_margins(cell, top=40, bottom=40, left=80, right=80):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = tcPr.find(qn('w:tcMar'))
    if tcMar is None:
        tcMar = OxmlElement('w:tcMar'); tcPr.append(tcMar)
    for k, v in (('top', top), ('left', left), ('bottom', bottom), ('right', right)):
        el = tcMar.find(qn('w:' + k))
        if el is None:
            el = OxmlElement('w:' + k); tcMar.append(el)
        el.set(qn('w:w'), str(v)); el.set(qn('w:type'), 'dxa')

def set_table_cell_margins(table, top=40, bottom=40, left=80, right=80):
    tblPr = table._tbl.tblPr
    mar = tblPr.find(qn('w:tblCellMar'))
    if mar is None:
        mar = OxmlElement('w:tblCellMar'); tblPr.append(mar)
    for k, v in (('top', top), ('left', left), ('bottom', bottom), ('right', right)):
        el = mar.find(qn('w:' + k))
        if el is None:
            el = OxmlElement('w:' + k); mar.append(el)
        el.set(qn('w:w'), str(v)); el.set(qn('w:type'), 'dxa')

def set_cell_borders(cell, color='D9DEE5', sz=4, sides=('top', 'left', 'bottom', 'right')):
    color = 'BFBFBF'
    tcPr = cell._tc.get_or_add_tcPr()
    tcB = tcPr.find(qn('w:tcBorders'))
    if tcB is None:
        tcB = OxmlElement('w:tcBorders'); tcPr.append(tcB)
    for side in sides:
        el = tcB.find(qn('w:' + side))
        if el is None:
            el = OxmlElement('w:' + side); tcB.append(el)
        el.set(qn('w:val'), 'single'); el.set(qn('w:sz'), str(sz))
        el.set(qn('w:space'), '0'); el.set(qn('w:color'), color)

def set_table_borders(table, color='D9DEE5', sz=4, inside=True):
    color = 'BFBFBF'
    tblPr = table._tbl.tblPr
    borders = tblPr.find(qn('w:tblBorders'))
    if borders is None:
        borders = OxmlElement('w:tblBorders'); tblPr.append(borders)
    sides = ['top', 'left', 'bottom', 'right'] + (['insideH', 'insideV'] if inside else [])
    for side in sides:
        el = borders.find(qn('w:' + side))
        if el is None:
            el = OxmlElement('w:' + side); borders.append(el)
        el.set(qn('w:val'), 'single'); el.set(qn('w:sz'), str(sz))
        el.set(qn('w:space'), '0'); el.set(qn('w:color'), color)

def clear_table_borders(table):
    tblPr = table._tbl.tblPr
    borders = tblPr.find(qn('w:tblBorders'))
    if borders is None:
        borders = OxmlElement('w:tblBorders'); tblPr.append(borders)
    for side in ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']:
        el = borders.find(qn('w:' + side))
        if el is None:
            el = OxmlElement('w:' + side); borders.append(el)
        el.set(qn('w:val'), 'nil')

def set_table_fixed(table, widths_cm):
    table.autofit = False
    tblPr = table._tbl.tblPr
    layout = OxmlElement('w:tblLayout'); layout.set(qn('w:type'), 'fixed'); tblPr.append(layout)
    # total width
    tblW = tblPr.find(qn('w:tblW'))
    if tblW is None:
        tblW = OxmlElement('w:tblW'); tblPr.append(tblW)
    tblW.set(qn('w:w'), str(int(sum(widths_cm) * 567))); tblW.set(qn('w:type'), 'dxa')
    # grid col widths
    grid = table._tbl.tblGrid
    for gc, w in zip(grid.gridCol_lst, widths_cm):
        gc.set(qn('w:w'), str(int(w * 567)))
    for row in table.rows:
        for cell, w in zip(row.cells, widths_cm):
            set_cell_width(cell, w)

def set_row_cant_split(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn('w:cantSplit')) is None:
        trPr.append(OxmlElement('w:cantSplit'))

def set_repeat_header(row):
    trPr = row._tr.get_or_add_trPr()
    if trPr.find(qn('w:tblHeader')) is None:
        trPr.append(OxmlElement('w:tblHeader'))

def set_row_height(row, cm, rule='atLeast'):
    trPr = row._tr.get_or_add_trPr()
    h = OxmlElement('w:trHeight'); h.set(qn('w:val'), str(int(cm * 567))); h.set(qn('w:hRule'), rule)
    trPr.append(h)

def cell_para(cell, first=True, align=None, before=0, after=0, line=1.12):
    if first and cell.paragraphs and not cell.paragraphs[0].text and len(cell.paragraphs[0].runs) == 0:
        p = cell.paragraphs[0]
    else:
        p = cell.add_paragraph()
    para_fmt(p, before=before, after=after, line=line, align=align)
    return p

def remove_cell_para_spacing(cell):
    for p in cell.paragraphs:
        para_fmt(p, before=0, after=0, line=1.05)

def set_vertical_center(cell):
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

# ---------- 页面边框/栏 ----------

def set_cols(section, num=1, space_cm=0.6, sep=False):
    sectPr = section._sectPr
    cols = sectPr.find(qn('w:cols'))
    if cols is None:
        cols = OxmlElement('w:cols')
        sectPr.insert_element_before(cols, 'w:formProt', 'w:vAlign', 'w:noEndnote', 'w:titlePg',
                                     'w:textDirection', 'w:bidi', 'w:rtlGutter', 'w:docGrid', 'w:printerSettings')
    cols.set(qn('w:num'), str(num)); cols.set(qn('w:space'), str(int(space_cm * 567)))
    cols.set(qn('w:sep'), '1' if sep else '0')

def add_bookmark(paragraph, name, bid):
    start = OxmlElement('w:bookmarkStart'); start.set(qn('w:id'), str(bid)); start.set(qn('w:name'), name)
    end = OxmlElement('w:bookmarkEnd'); end.set(qn('w:id'), str(bid))
    paragraph._p.insert(0, start); paragraph._p.append(end)
