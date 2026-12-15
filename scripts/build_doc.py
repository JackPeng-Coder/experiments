# -*- coding: utf-8 -*-
import os, sys, math, json
from docx import Document
from docx.shared import Cm, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

sys.path.insert(0, os.path.dirname(__file__))
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', 'data'))
from docx_helpers import *
from physics_data import PHYSICS
from chemistry_data import CHEMISTRY
from biology_data import BIOLOGY
from biology_extra import BIO_QUICK, PRACTICE_BY_MODULE
from general_content import GENERAL_INTRO, GENERAL_SECTIONS, SAFETY_TABLE, PHENOMENA_TABLE, ANSWER_TABLE

OUT_DOCX = '高中理化生实验复习全书.docx'
FIG_DIR = 'assets/figs'

STYLES = {
    '物理': {'primary': '1F4E79', 'accent': '2E75B6', 'light': 'EAF2FA', 'pale': 'F6FAFD', 'mid': 'BDD7EE'},
    '化学': {'primary': 'B45309', 'accent': 'D97706', 'light': 'FDF1E5', 'pale': 'FFF9F2', 'mid': 'F8CBAD'},
    '生物学': {'primary': '2F6B3F', 'accent': '4C8C4A', 'light': 'EDF6E8', 'pale': 'F6FBF4', 'mid': 'C6E0B4'},
    '通用': {'primary': '1F2937', 'accent': '475569', 'light': 'F1F5F9', 'pale': 'F8FAFC', 'mid': 'CBD5E1'},
}
INK = '1F2933'; MUTED = '667085'; BORDER = 'D9DEE5'; WARM = 'FFF8E7'; WARM_BORDER = 'F0C36D'

# 生物学拆分为5个模块
BIO_INTROS = [
    '本册是生物实验方法的基础：显微镜使用、临时装片、物质鉴定、模型建构、对照实验、酒精提取色素、根尖装片等。高考重点集中在“试剂与颜色、条件与对照、操作步骤与目的、异常现象分析”。',
    '本册实验围绕遗传规律与分子遗传学展开：性状分离比模拟、减数分裂观察与模型、DNA结构模型、低温诱导染色体数目变化、抗生素选择等。重点理解“假说—演绎法、对照实验、模型建构”及减数分裂与遗传规律的联系。',
    '本册“探究·实践”只有两个：模拟生物体维持pH的稳定、探索植物生长调节剂的应用；但科学史实验（激素发现、生长素发现、兴奋传导）与实验方法（摘除/移植、饲喂、同位素标记、对照）是高考高频考点，一并整理在速查表中。',
    '本册为生态学实验方法：样方法、标志重捕法、抽样检测法、土壤小动物采集、微生物分解作用、生态缸制作等。重点掌握“随机取样、对照实验、计数规则、能量流动与物质循环”的分析与规范表述。',
    '本册为生物技术与工程实验：传统发酵、微生物纯培养、选择培养基与计数、植物组织培养、DNA粗提取、PCR与电泳。重点是无菌操作、选择培养基原理、组织培养过程、PCR循环与电泳鉴定。',
]
BIO_MODULE_NAMES = ['必修1 分子与细胞', '必修2 遗传与进化', '选择性必修1 稳态与调节', '选择性必修2 生物与环境', '选择性必修3 生物技术与工程']
BIO_TITLES = ['第一篇', '', '', '', '']

def build_bio_modules():
    all_exps = BIOLOGY[0]['exps']
    practice_all = {row[0]: row for row in BIOLOGY[0]['practice']}
    counts = [11, 4, 2, 4, 6]
    mods = []
    idx = 0
    for i, n in enumerate(counts):
        exps = all_exps[idx:idx + n]; idx += n
        pra = [practice_all[c] for c in PRACTICE_BY_MODULE[i]]
        mods.append({
            'module_no': f'模块{["一","二","三","四","五"][i]}',
            'module': BIO_MODULE_NAMES[i],
            'subject': '生物学',
            'intro': BIO_INTROS[i],
            'quick': BIO_QUICK[i],
            'practice': pra,
            'exps': exps,
        })
    return mods

SUBJECTS = [
    {
        'code': 'P', 'subject': '物理', 'part': '第一篇', 'en': 'PHYSICS',
        'title': '第一篇　物理实验',
        'kicker': 'PART 01  ·  PHYSICS',
        'lead': '物理实验是高考实验题的主体：以力学、电学为核心，延伸到热学、光学、原子物理。复习时把“实验原理—装置—操作—数据处理—误差分析”连成闭环，特别重视纸带、图像、电表和电路。',
        'modules': PHYSICS,
        'count': 24,
        'focus': '纸带与图像 · 电学实验 · 误差分析',
        'cards': [('核心实验', '24 个'), ('实验模块', '6 册'), ('高频题型', '读数 · 图像 · 电路 · 误差')],
    },
    {
        'code': 'C', 'subject': '化学', 'part': '第二篇', 'en': 'CHEMISTRY',
        'title': '第二篇　化学实验',
        'kicker': 'PART 02  ·  CHEMISTRY',
        'lead': '化学实验强调“操作—现象—本质—方程式—应用”的完整链条。元素化合物性质、气体制备、物质分离提纯、定量实验、电化学与有机官能团检验是高考高频方向。',
        'modules': CHEMISTRY,
        'count': 34,
        'focus': '操作规范 · 现象结论 · 定量计算',
        'cards': [('核心实验', '34 个'), ('实验模块', '5 册'), ('高频题型', '装置 · 现象 · 方程式 · 定量')],
    },
    {
        'code': 'B', 'subject': '生物学', 'part': '第三篇', 'en': 'BIOLOGY',
        'title': '第三篇　生物实验',
        'kicker': 'PART 03  ·  BIOLOGY',
        'lead': '生物实验重“材料、试剂、条件、对照、操作顺序”。教材“探究·实践”是高考实验题的直接来源；科学史中的经典实验则提供方法模板与逻辑推理素材。',
        'modules': build_bio_modules(),
        'count': 27,
        'focus': '显微观察 · 对照实验 · 教材实践',
        'cards': [('核心实验', '27 个'), ('模型/调查实践', '9 项'), ('高频题型', '试剂 · 步骤 · 对照 · 结论')],
    },
]

# ---------------- 基础样式 ----------------

def set_style_font(style, east='宋体', ascii_f='Calibri', size=10.5, bold=False, color=INK):
    style.font.name = ascii_f
    style.font.size = Pt(size)
    style.font.bold = bold
    style.font.color.rgb = rgb(color)
    rPr = style.element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts'); rPr.insert(0, rFonts)
    for attr in ['w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme']:
        rFonts.attrib.pop(qn(attr), None)
    rFonts.set(qn('w:ascii'), ascii_f); rFonts.set(qn('w:hAnsi'), ascii_f); rFonts.set(qn('w:eastAsia'), east)

def setup_styles(doc):
    st = doc.styles
    normal = st['Normal']
    set_style_font(normal, '宋体', 'Calibri', 10.5, False, INK)
    normal.paragraph_format.line_spacing = 1.22
    normal.paragraph_format.space_after = Pt(2)
    normal.paragraph_format.space_before = Pt(0)
    normal.paragraph_format.widow_control = True

    specs = {
        'Heading 1': ('微软雅黑', 'Calibri', 22, True, '132238', 0, 8, 1.1),
        'Heading 2': ('微软雅黑', 'Calibri', 16.5, True, '132238', 4, 5, 1.12),
        'Heading 3': ('微软雅黑', 'Calibri', 15, True, '132238', 0, 6, 1.12),
    }
    for name, (east, asc, size, bold, color, before, after, line) in specs.items():
        s = st[name]
        set_style_font(s, east, asc, size, bold, color)
        pf = s.paragraph_format
        pf.space_before = Pt(before); pf.space_after = Pt(after); pf.line_spacing = line
        pf.keep_with_next = True
        # 去掉主题字体属性
        rPr = s.element.get_or_add_rPr()
        rFonts = rPr.find(qn('w:rFonts'))
        if rFonts is not None:
            for attr in ['w:asciiTheme', 'w:hAnsiTheme', 'w:eastAsiaTheme', 'w:cstheme']:
                rFonts.attrib.pop(qn(attr), None)
            rFonts.set(qn('w:ascii'), asc); rFonts.set(qn('w:hAnsi'), asc)
            rFonts.set(qn('w:eastAsia'), east); rFonts.set(qn('w:cs'), asc)
        # 去掉默认主题色，使用显式颜色
        color_el = rPr.find(qn('w:color'))
        if color_el is not None:
            for attr in ['w:themeColor', 'w:themeShade', 'w:themeTint']:
                color_el.attrib.pop(qn(attr), None)

def setup_section(sec, top=1.55, bottom=1.45, left=1.9, right=1.9, header=0.75, footer=0.7):
    sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
    sec.top_margin = Cm(top); sec.bottom_margin = Cm(bottom)
    sec.left_margin = Cm(left); sec.right_margin = Cm(right)
    sec.header_distance = Cm(header); sec.footer_distance = Cm(footer)

def spacer(doc, pt=6):
    p = doc.add_paragraph()
    para_fmt(p, before=0, after=0, line=1.0)
    r = p.add_run(''); set_run_font(r, size=max(1, pt))
    p.paragraph_format.line_spacing = Pt(pt)
    return p

def add_page_header_footer(section, header=True):
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    hp = section.header.paragraphs[0]
    hp.text = ''
    para_fmt(hp, before=0, after=0, line=1.0)
    hp.paragraph_format.tab_stops.add_tab_stop(Cm(17.2), WD_TAB_ALIGNMENT.RIGHT)
    r = hp.add_run('高中理科实验全解'); set_run_font(r, '微软雅黑', 'Calibri', 8, False, MUTED)
    r = hp.add_run('\t高考实验复习全书 · 人教版（2019）'); set_run_font(r, '微软雅黑', 'Calibri', 8, False, MUTED)
    add_bottom_border(hp, BORDER, 4, 3)
    fp = section.footer.paragraphs[0]
    fp.text = ''
    para_fmt(fp, before=0, after=0, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_page_number_field(fp)

# ---------------- 封面 ----------------

def add_cover(doc):
    sec = doc.sections[0]
    setup_section(sec, top=1.3, bottom=1.2, left=1.9, right=1.9)
    # 三色顶条
    t = doc.add_table(rows=1, cols=3)
    set_table_fixed(t, [5.733, 5.733, 5.733]); clear_table_borders(t); set_table_cell_margins(t, 0, 0, 0, 0)
    for i, col in enumerate(['1F4E79', 'B45309', '2F6B3F']):
        set_cell_shading(t.cell(0, i), col); set_row_height(t.rows[0], 0.36)
        p = t.cell(0, i).paragraphs[0]; para_fmt(p, 0, 0, 1.0); r = p.add_run(''); set_run_font(r, size=1)
    spacer(doc, 14)
    p = doc.add_paragraph(); para_fmt(p, before=0, after=4, line=1.1)
    r = p.add_run('EXPERIMENT HANDBOOK  /  GAOKAO REVIEW'); set_run_font(r, 'Calibri', 'Calibri', 9.5, True, 'B45309')
    p = doc.add_paragraph(); para_fmt(p, before=0, after=2, line=1.05)
    r = p.add_run('高中理科实验全解'); set_run_font(r, '微软雅黑', 'Calibri', 37, True, '132238')
    p = doc.add_paragraph(); para_fmt(p, before=2, after=1, line=1.08)
    for i, (txt, col) in enumerate([('物理', '1F4E79'), (' · ', '9AA4B2'), ('化学', 'B45309'), (' · ', '9AA4B2'), ('生物', '2F6B3F')]):
        r = p.add_run(txt); set_run_font(r, '微软雅黑', 'Calibri', 23, True, col)
    p = doc.add_paragraph(); para_fmt(p, before=2, after=9, line=1.15)
    r = p.add_run('高考实验复习全书'); set_run_font(r, '微软雅黑', 'Calibri', 16, False, '475569')
    # 分隔线
    p = doc.add_paragraph(); para_fmt(p, before=0, after=6, line=1.0); add_bottom_border(p, '132238', 12, 1)
    p = doc.add_paragraph(); para_fmt(p, before=5, after=12, line=1.55, right=1.0)
    add_rich(p, '依据人民教育出版社《普通高中教科书》（2019年版）**16 册教材**编写，系统梳理 **85 个核心实验**与 **9 项模型·调查实践**。每个实验按“教材溯源—原理装置—操作流程—现象结论—易错注意—高考延伸”整页精讲，**不选编例题、不附练习题**，把所有时间留给实验本身。', size=11, color='334155', bold_color='132238')
    # 三个学科卡片
    cards = [
        ('物理', '1F4E79', '2E75B6', 'EAF2FA', '24 个核心实验', '力学 · 电学 · 热学 · 光学 · 原子物理', '纸带图像 / 电表电路 / 误差分析'),
        ('化学', 'B45309', 'D97706', 'FDF1E5', '34 个核心实验', '元素化合物 · 反应原理 · 有机 · 结构', '气体制备 / 现象方程式 / 定量实验'),
        ('生物', '2F6B3F', '4C8C4A', 'EDF6E8', '27 个核心实验', '分子细胞 · 遗传进化 · 稳态生态 · 工程', '显微观察 / 对照实验 / 教材实践'),
    ]
    t = doc.add_table(rows=1, cols=3); set_table_fixed(t, [5.733, 5.733, 5.733]); clear_table_borders(t); set_table_cell_margins(t, 110, 100, 150, 150)
    for i, (name, primary, accent, light, cnt, desc, kw) in enumerate(cards):
        c = t.cell(0, i); set_cell_shading(c, light); set_cell_borders(c, primary, 6, ('top',))
        p = c.paragraphs[0]; para_fmt(p, before=0, after=2, line=1.0)
        r = p.add_run(name); set_run_font(r, '微软雅黑', 'Calibri', 19, True, primary)
        p = c.add_paragraph(); para_fmt(p, before=2, after=2, line=1.1)
        r = p.add_run(cnt); set_run_font(r, '微软雅黑', 'Calibri', 11.5, True, '132238')
        p = c.add_paragraph(); para_fmt(p, before=1, after=2, line=1.25)
        r = p.add_run(desc); set_run_font(r, '宋体', 'Calibri', 8.8, False, '475569')
        p = c.add_paragraph(); para_fmt(p, before=2, after=0, line=1.25)
        r = p.add_run(kw); set_run_font(r, '宋体', 'Calibri', 8.5, False, MUTED)
    set_row_height(t.rows[0], 4.7)
    spacer(doc, 12)
    # 四个特色条
    t = doc.add_table(rows=1, cols=4); set_table_fixed(t, [4.3, 4.3, 4.3, 4.3]); clear_table_borders(t); set_table_cell_margins(t, 60, 60, 100, 100)
    feats = [('16 册', '教材实验全覆盖'), ('85 个', '核心实验整页精讲'), ('67 幅', '教材原图严格溯源'), ('3 科', '通用方法与答题模板')]
    for i, (num, lab) in enumerate(feats):
        c = t.cell(0, i); set_cell_shading(c, 'F8FAFC'); set_cell_borders(c, BORDER, 4, ('top', 'bottom'))
        p = c.paragraphs[0]; para_fmt(p, 2, 0, 1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
        r = p.add_run(num); set_run_font(r, '微软雅黑', 'Calibri', 15, True, '132238')
        p = c.add_paragraph(); para_fmt(p, 0, 2, 1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
        r = p.add_run(lab); set_run_font(r, '宋体', 'Calibri', 8.5, False, MUTED)
    spacer(doc, 12)
    p = doc.add_paragraph(); para_fmt(p, before=4, after=0, line=1.2); add_top_border(p, BORDER, 6, 6)
    r = p.add_run('所有插图均直接截取自教材  ·  不含例题与习题  ·  2026 高考复习版'); set_run_font(r, '微软雅黑', 'Calibri', 8.6, False, MUTED)

# ---------------- 编写说明与目录 ----------------

TEXTBOOKS = [
    ('物理', '必修第一册', '普通高中教科书·物理 必修第一册', 4, 0),
    ('物理', '必修第二册', '普通高中教科书·物理 必修第二册', 3, 0),
    ('物理', '必修第三册', '普通高中教科书·物理 必修第三册', 6, 0),
    ('物理', '选择性必修第一册', '普通高中教科书·物理 选择性必修第一册', 4, 0),
    ('物理', '选择性必修第二册', '普通高中教科书·物理 选择性必修第二册', 3, 0),
    ('物理', '选择性必修第三册', '普通高中教科书·物理 选择性必修第三册', 4, 0),
    ('化学', '必修第一册', '普通高中教科书·化学 必修第一册', 8, 0),
    ('化学', '必修第二册', '普通高中教科书·化学 必修第二册', 10, 0),
    ('化学', '选择性必修1', '普通高中教科书·化学 选择性必修1 化学反应原理', 9, 0),
    ('化学', '选择性必修2', '普通高中教科书·化学 选择性必修2 物质结构与性质', 1, 0),
    ('化学', '选择性必修3', '普通高中教科书·化学 选择性必修3 有机化学基础', 6, 0),
    ('生物学', '必修1', '普通高中教科书·生物学 必修1 分子与细胞', 11, 1),
    ('生物学', '必修2', '普通高中教科书·生物学 必修2 遗传与进化', 4, 4),
    ('生物学', '选择性必修1', '普通高中教科书·生物学 选择性必修1 稳态与调节', 2, 0),
    ('生物学', '选择性必修2', '普通高中教科书·生物学 选择性必修2 生物与环境', 4, 4),
    ('生物学', '选择性必修3', '普通高中教科书·生物学 选择性必修3 生物技术与工程', 6, 0),
]

def add_custom_title(doc, text, color='132238', size=23, before=0, after=10, page_break=False, border_color=None):
    p = doc.add_paragraph(); para_fmt(p, before=before, after=after, line=1.12, keep_next=True, page_break=page_break)
    r = p.add_run(text); set_run_font(r, '微软雅黑', 'Calibri', size, True, color)
    add_bottom_border(p, border_color or color, 12, 4)
    return p

def add_body_paragraph(doc, text, size=10.2, before=0, after=4, line=1.45, color=INK, indent=None, bold_color='132238', align=None):
    p = doc.add_paragraph(); para_fmt(p, before=before, after=after, line=line, align=align)
    add_rich(p, text, size=size, color=color, bold_color=bold_color)
    if indent:
        p.paragraph_format.first_line_indent = Cm(indent)
    return p

def add_bullet_para(container, text, size=9.8, color=INK, bullet='▪', bullet_color='1F4E79', left=0.45, before=0, after=1.5, line=1.28, bold_color='132238'):
    p = container.add_paragraph()
    para_fmt(p, before=before, after=after, line=line, left=left, first=-left)
    r = p.add_run(bullet + ' '); set_run_font(r, '宋体', 'Calibri', size, True, bullet_color)
    add_rich(p, text, size=size, color=color, bold_color=bold_color)
    return p

def add_front_matter(doc):
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    setup_section(sec, top=1.45, bottom=1.35, left=2.0, right=2.0)
    add_page_header_footer(sec)
    set_section_page_number(sec, 'lowerRoman', 1)
    # 编写说明
    add_custom_title(doc, '编写说明', '132238', 22.5, 0, 5)
    add_body_paragraph(doc, '这是一本专门为高考实验复习编写的“实验知识手册”，不是教材的替代品，也不是习题集。它把人教版高中物理、化学、生物学教材中的实验按“核心实验＋速查表”重新组织，帮你在有限时间内把实验原理、装置、操作、现象、结论、误差与拓展一次串清。', size=10.0, after=2.5, line=1.42)
    for label, text in [
        ('**覆盖范围**', '依据人民教育出版社 2019 年版普通高中教科书，共 16 册：物理 6 册、化学 5 册、生物学 5 册。正文精讲 85 个核心实验；生物学 9 项“模型·调查·实践”活动以精要表完整覆盖；各册其余演示实验、做一做、拓展学习与科学史经典实验收入“本册其他实验与科学史速查”。'),
        ('**体例结构**', '每个核心实验独立成页：页首为教材位置、实验类型、核心方法与高考指数；正文按“实验原理—器材/试剂与装置—操作流程—现象·数据·结论—易错·注意—高考延伸”展开；配图一律使用教材原图，并逐图注明教材、页码与图号。'),
        ('**使用建议**', '一轮复习按教材顺序逐页过，重点看“操作流程”和“易错·注意”；二轮复习按“高考延伸”和高频设问回扣原理；考前只看每页底部的黄色/浅色提示框、每册速查表与附录中的现象、安全、答题模板。'),
        ('**关于插图**', '全书所有插图均直接截取自所附人教版教材 PDF，仅裁去周围正文，保留图表本体，未重绘、未替换、未使用网络图片；部分图片保留教材原有图中文字与图注。每幅图下均标注教材出处，插图来源索引见附录四。'),
        ('**编写原则**', '不选编例题、不附练习题、不押题；对教材没有明确给出而高考常作拓展的内容（如误差方向、替代方案、定量计算），以“高考延伸”提示，做到“源于教材、略高于教材”。'),
    ]:
        add_body_paragraph(doc, f'{label}　{text}', size=9.65, after=2.5, line=1.38)
    spacer(doc, 2)
    p = doc.add_paragraph(); para_fmt(p, before=3, after=3, line=1.1, keep_next=True)
    r = p.add_run('本册覆盖的 16 册教材'); set_run_font(r, '微软雅黑', 'Calibri', 10.8, True, '132238')
    add_data_table(doc, ['学科', '模块', '教材全称', '核心实验', '模型/实践'], [[a, b, c, str(d), (str(e) if e else '—')] for a, b, c, d, e in TEXTBOOKS],
                   [1.4, 2.8, 8.6, 2.1, 2.1], header_fill='1F2937', body_size=8.0, header_size=8.2, alt_fill='F8FAFC', cell_tb=22)
    p = doc.add_paragraph(); para_fmt(p, before=3, after=0, line=1.15)
    add_rich(p, '注：生物学“模型/实践”为“探究·实践”中的模型建构、调查与实践类活动，合计 9 项，已全部收入正文精要表；其余科学史实验与演示实验收入各模块速查表。', size=8.2, color=MUTED)
    # 目录
    add_custom_title(doc, '目　录', '132238', 23, 0, 4, page_break=True)
    p = doc.add_paragraph(); para_fmt(p, before=0, after=8, line=1.2)
    r = p.add_run('目录按“篇—模块—实验”三级编排；页码与正文一致。'); set_run_font(r, '宋体', 'Calibri', 8.6, False, MUTED)
    toc_p = doc.add_paragraph(); para_fmt(toc_p, before=0, after=0, line=1.2)
    r = toc_p.add_run()
    fld_begin = OxmlElement('w:fldChar'); fld_begin.set(qn('w:fldCharType'), 'begin'); fld_begin.set(qn('w:dirty'), 'true')
    instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = ' TOC \\o "1-3" \\h \\z \\u '
    fld_sep = OxmlElement('w:fldChar'); fld_sep.set(qn('w:fldCharType'), 'separate')
    t = OxmlElement('w:t'); t.text = '请在 Word 中右键单击此处，选择“更新域”生成目录。'
    fld_end = OxmlElement('w:fldChar'); fld_end.set(qn('w:fldCharType'), 'end')
    r._r.append(fld_begin); r._r.append(instr); r._r.append(fld_sep); r._r.append(t); r._r.append(fld_end)
    set_run_font(r, size=9, color=MUTED)

# ---------------- 表格 ----------------

def add_data_table(doc, headers, rows, widths, header_fill='1F2937', header_color='FFFFFF', body_size=8.5, header_size=8.6,
                   alt_fill='F8FAFC', border_color=BORDER, first_col_bold=False, center_cols=(), bold_color='132238', body_line=1.2,
                   cell_tb=55):
    t = doc.add_table(rows=1, cols=len(headers))
    set_table_fixed(t, widths); set_table_borders(t, border_color, 4, True); set_table_cell_margins(t, cell_tb, cell_tb, 85, 85)
    t.alignment = WD_TABLE_ALIGNMENT.CENTER
    hdr = t.rows[0]; set_repeat_header(hdr); set_row_cant_split(hdr)
    for i, (c, h) in enumerate(zip(hdr.cells, headers)):
        set_cell_shading(c, header_fill); set_vertical_center(c)
        p = c.paragraphs[0]; para_fmt(p, 1, 1, 1.1, align=(WD_ALIGN_PARAGRAPH.CENTER if i in center_cols or i == 0 else None))
        r = p.add_run(h); set_run_font(r, '微软雅黑', 'Calibri', header_size, True, header_color)
    for ri, row in enumerate(rows):
        r = t.add_row(); set_row_cant_split(r)
        for ci, (c, val) in enumerate(zip(r.cells, row)):
            if alt_fill and ri % 2 == 1:
                set_cell_shading(c, alt_fill)
            set_vertical_center(c)
            p = c.paragraphs[0]; para_fmt(p, 1.2, 1.2, body_line, align=(WD_ALIGN_PARAGRAPH.CENTER if ci in center_cols else None))
            add_rich(p, str(val), size=body_size, color=INK, bold=(first_col_bold and ci == 0), bold_color=bold_color)
    return t

# ---------------- 总论 ----------------

def add_general(doc):
    c = STYLES['通用']
    add_h1(doc, '总论　实验探究方法与规范', kicker='GENERAL PRINCIPLES  ·  三科通用', color=c['primary'], kicker_color=c['accent'], page_break=False)
    p = doc.add_paragraph(); para_fmt(p, before=2, after=8, line=1.45, left=0.15, right=0.15)
    shade_paragraph(p, c['light']); add_left_border(p, c['accent'], 18, 7)
    add_rich(p, GENERAL_INTRO, size=10.0, color='334155', bold_color='132238')
    for s in GENERAL_SECTIONS:
        add_h2_plain(doc, s['title'], color=c['primary'], border=c['accent'])
        add_body_paragraph(doc, s['lead'], size=9.8, after=4, line=1.4)
        if 'table' in s:
            tb = s['table']
            add_data_table(doc, tb['headers'], tb['rows'], tb['widths'], header_fill=c['primary'], body_size=8.3, header_size=8.4,
                           alt_fill='F8FAFC', first_col_bold=True, bold_color=c['primary'])
        for b in s.get('after', []):
            add_bullet_para(doc, b, size=9.4, bullet_color=c['accent'], after=2, line=1.33)

def add_h1(doc, text, kicker=None, color='132238', kicker_color=None, page_break=True, sub=None):
    if kicker:
        p = doc.add_paragraph(); para_fmt(p, before=0, after=2, line=1.0, keep_next=True, page_break=page_break)
        r = p.add_run(kicker); set_run_font(r, 'Calibri', 'Calibri', 8.5, True, kicker_color or color)
        page_break = False
    p = doc.add_paragraph(style='Heading 1'); para_fmt(p, before=0, after=6, line=1.1, keep_next=True, page_break=page_break)
    r = p.add_run(text); set_run_font(r, '微软雅黑', 'Calibri', 22, True, color)
    add_bottom_border(p, color, 14, 5)
    if sub:
        sp = doc.add_paragraph(); para_fmt(sp, before=2, after=4, line=1.2, keep_next=True)
        r = sp.add_run(sub); set_run_font(r, '宋体', 'Calibri', 9.2, False, MUTED)
    return p

def add_h2_plain(doc, text, color='132238', border=None, page_break=False, before=10, after=4, size=14.2):
    p = doc.add_paragraph(style='Heading 2'); para_fmt(p, before=before, after=after, line=1.15, keep_next=True, page_break=page_break)
    r = p.add_run(text); set_run_font(r, '微软雅黑', 'Calibri', size, True, color)
    if border:
        add_bottom_border(p, border, 6, 2)
    return p

# ---------------- 学科/模块/实验 ----------------

def add_subject_intro(doc, S):
    cfg = STYLES[S['subject']]
    add_h1(doc, S['title'], kicker=S['kicker'], color=cfg['primary'], kicker_color=cfg['accent'], page_break=True)
    p = doc.add_paragraph(); para_fmt(p, before=4, after=8, line=1.42, left=0.15, right=0.15)
    shade_paragraph(p, cfg['light']); add_left_border(p, cfg['primary'], 20, 7)
    add_rich(p, S['lead'], size=10.2, color='334155', bold_color='132238')
    # 数据卡片
    t = doc.add_table(rows=1, cols=3); set_table_fixed(t, [5.73, 5.73, 5.73]); clear_table_borders(t); set_table_cell_margins(t, 95, 95, 130, 130)
    for i, (lab, val) in enumerate(S['cards']):
        c = t.cell(0, i); set_cell_shading(c, cfg['pale']); set_cell_borders(c, cfg['accent'], 6, ('top',))
        p = c.paragraphs[0]; para_fmt(p, 0, 2, 1.1, align=WD_ALIGN_PARAGRAPH.CENTER)
        r = p.add_run(lab); set_run_font(r, '微软雅黑', 'Calibri', 8.8, True, cfg['primary'])
        p = c.add_paragraph(); para_fmt(p, 1, 1, 1.15, align=WD_ALIGN_PARAGRAPH.CENTER)
        r = p.add_run(val); set_run_font(r, '微软雅黑', 'Calibri', 12.5, True, '132238')
    set_row_height(t.rows[0], 2.2)
    add_h2_plain(doc, '本学科实验复习主线', color=cfg['primary'], border=cfg['accent'], before=12, after=3, size=12.5)
    lines = {
        '物理': [
            '**力学实验是基础：**打点计时器、纸带、图像、控制变量、逐差法，是全卷实验题的“母题”。',
            '**电学实验是重头：**器材选择、电路设计、电表读数、图像处理、系统误差方向，要按“安全性—精确性—方便性”逐项判断。',
            '**热光原实验重思想：**油膜法（估算/模型）、布朗运动（间接推断）、双缝干涉（累积法）、光电效应（图像法），理解证据与结论之间的逻辑。',
            '**答题落点：**实验原理、操作目的、数据处理、误差来源、方案评价与改进；所有结论前先写“在误差允许范围内”。',
        ],
        '化学': [
            '**元素化合物实验：**按“反应物—条件—现象—产物—离子方程式”记忆，重点抓特征颜色、沉淀、气体与检验。',
            '**定量与原理实验：**配制溶液、中和热、中和滴定、速率与平衡、电化学，注意仪器的精度、操作顺序和误差方向。',
            '**有机实验：**抓官能团特征反应、反应条件（水浴/加热/催化剂）、产物分离提纯与检验干扰。',
            '**规范表达：**操作目的用“防……/使……/除……”，现象描述要完整，方程式注意配平、条件、沉淀气体符号与可逆号。',
        ],
        '生物学': [
            '**教材“探究·实践”是根本：**材料、试剂、步骤顺序、对照设置、现象结论都可能直接入题。',
            '**科学史实验是方法库：**同位素标记法、荧光标记法、假说—演绎法、减法原理、摘除/移植法，要能迁移到新情境。',
            '**显微与计数实验：**显微镜操作、装片制作、血细胞计数板、样方法、稀释涂布平板法，注意操作细节与计算。',
            '**规范表达：**材料“等量、生理状态相同”，条件“相同且适宜”，结果“测平均值”，结论“在一定范围内，随……”。',
        ],
    }[S['subject']]
    for line in lines:
        add_bullet_para(doc, line, size=9.8, bullet_color=cfg['accent'], after=3, line=1.36)
    p = doc.add_paragraph(); para_fmt(p, before=6, after=0, line=1.3)
    add_rich(p, f'**本学科高频关键词：**{S["focus"]}', size=9.2, color=cfg['primary'], bold_color=cfg['primary'])

def add_experiment(doc, exp, subject):
    cfg = STYLES[subject]; c_primary = cfg['primary']; c_accent = cfg['accent']; c_light = cfg['light']; c_pale = cfg['pale']
    labels = {
        '物理': ('实验原理', '器材与装置'),
        '化学': ('实验原理', '试剂与装置'),
        '生物学': ('实验原理', '材料与试剂'),
    }[subject]
    # 标题
    p = doc.add_paragraph(style='Heading 3'); para_fmt(p, before=0, after=4, line=1.1, keep_next=True, page_break=True)
    r = p.add_run(exp['id'] + '　'); set_run_font(r, '微软雅黑', 'Calibri', 12.5, True, c_accent)
    r = p.add_run(exp['title']); set_run_font(r, '微软雅黑', 'Calibri', 15.5, True, cfg['primary'])
    add_bottom_border(p, c_primary, 14, 4)
    # 元信息条
    t = doc.add_table(rows=1, cols=4); set_table_fixed(t, [5.35, 3.65, 5.35, 2.85]); set_table_cell_margins(t, 45, 45, 85, 80)
    clear_table_borders(t); set_row_cant_split(t.rows[0])
    metavals = [('教材位置', f"{exp['book']}　{exp['loc']}"), ('实验类型', exp['kind']), ('核心方法', exp['method']), ('高考指数', exp['level'])]
    for i, (lab, val) in enumerate(metavals):
        c = t.cell(0, i); set_cell_shading(c, c_light); set_cell_borders(c, c_accent, 4, ('top', 'bottom'))
        p = c.paragraphs[0]; para_fmt(p, 0, 0, 1.0)
        r = p.add_run(lab); set_run_font(r, '微软雅黑', 'Calibri', 6.8, False, MUTED)
        p = c.add_paragraph(); para_fmt(p, 0, 0, 1.05)
        r = p.add_run(val); set_run_font(r, '微软雅黑' if i == 3 else '宋体', 'Calibri', 8.8 if i < 3 else 8.6, i == 3 or i == 1, cfg['primary'] if i == 3 else INK)
    # 主体表格
    has_fig = bool(exp.get('fig')) and os.path.exists(os.path.join(FIG_DIR, exp['fig'] + '.png'))
    if has_fig:
        bt = doc.add_table(rows=1, cols=2); set_table_fixed(bt, [6.1, 11.1]); clear_table_borders(bt); set_table_cell_margins(bt, 80, 0, 0, 0)
        lc, rc = bt.cell(0, 0), bt.cell(0, 1)
        set_cell_margins(rc, 80, 0, 160, 0)
        # 图片
        img_path = os.path.join(FIG_DIR, exp['fig'] + '.png')
        iw, ih = Image.open(img_path).size
        max_w, max_h = 5.55, 6.15
        ratio = ih / iw
        w_cm = max_w
        if w_cm * ratio > max_h:
            w_cm = max_h / ratio
        h_cm = w_cm * ratio
        p = lc.paragraphs[0]; para_fmt(p, 0, 2, 1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
        p.paragraph_format.left_indent = Cm(0.18); p.paragraph_format.right_indent = Cm(0.18)
        add_para_border(p, BORDER, 4, 4)
        r = p.add_run(); r.add_picture(img_path, width=Cm(w_cm), height=Cm(h_cm))
        p = lc.add_paragraph(); para_fmt(p, 3, 0, 1.15)
        r = p.add_run('▲ ' + exp['fig_cap']); set_run_font(r, '宋体', 'Calibri', 7.8, True, '475569')
        p = lc.add_paragraph(); para_fmt(p, 1, 0, 1.12)
        r = p.add_run('图片来源：' + exp['fig_src']); set_run_font(r, '宋体', 'Calibri', 6.9, False, MUTED)
        body_cell = rc
    else:
        bt = doc.add_table(rows=1, cols=1); set_table_fixed(bt, [17.2]); clear_table_borders(bt); set_table_cell_margins(bt, 80, 0, 0, 0)
        body_cell = bt.cell(0, 0)
    # 实验原理
    add_label_cell(body_cell, labels[0], cfg, first=True)
    for b in exp['principle']:
        add_bullet_para(body_cell, b, size=9.45, bullet_color=c_accent, left=0.4, after=1.2, line=1.25)
    add_label_cell(body_cell, labels[1], cfg, first=False, before=4)
    for b in exp['apparatus']:
        add_bullet_para(body_cell, b, size=9.15, color='334155', bullet='·', bullet_color=c_accent, left=0.4, after=0.8, line=1.22)
    # 操作流程
    add_label_doc(doc, '操作流程', cfg, before=6)
    for i, st in enumerate(exp['steps']):
        p = doc.add_paragraph(); para_fmt(p, before=0, after=1.2, line=1.24, left=0.62, first=-0.62)
        r = p.add_run('①②③④⑤⑥⑦⑧⑨⑩'[i] + ' '); set_run_font(r, '宋体', 'Calibri', 9.5, True, c_accent)
        add_rich(p, st, size=9.4, color=INK, bold_color=cfg['primary'])
    # 现象结论
    add_label_doc(doc, '现象·数据·结论', cfg, before=5)
    for b in exp['results']:
        add_bullet_para(doc, b, size=9.4, bullet_color=c_accent, left=0.45, after=1.1, line=1.24, bold_color=cfg['primary'])
    # 底部提示框
    spacer(doc, 3)
    has_notes = bool(exp.get('notes')); has_exam = bool(exp.get('exam'))
    cols = (1 if has_notes else 0) + (1 if has_exam else 0)
    if cols == 2:
        widths = [8.6, 8.6]
    else:
        widths = [17.2]
    bt2 = doc.add_table(rows=1, cols=cols); set_table_fixed(bt2, widths); clear_table_borders(bt2); set_table_cell_margins(bt2, 75, 75, 110, 110)
    idx = 0
    if has_notes:
        c = bt2.cell(0, idx); idx += 1
        set_cell_shading(c, WARM); set_cell_borders(c, WARM_BORDER, 6, ('top', 'left', 'bottom', 'right'))
        p = c.paragraphs[0]; para_fmt(p, 0, 2, 1.1)
        r = p.add_run('易错·注意'); set_run_font(r, '微软雅黑', 'Calibri', 8.8, True, '9A5B00')
        for b in exp['notes']:
            add_bullet_para(c, b, size=8.25, color='4B3A1F', bullet='▪', bullet_color='C98A12', left=0.36, after=1.0, line=1.2, bold_color='7A4A00')
    if has_exam:
        c = bt2.cell(0, idx)
        set_cell_shading(c, c_light); set_cell_borders(c, c_accent, 6, ('top', 'left', 'bottom', 'right'))
        p = c.paragraphs[0]; para_fmt(p, 0, 2, 1.1)
        r = p.add_run('高考延伸'); set_run_font(r, '微软雅黑', 'Calibri', 8.8, True, c_primary)
        for b in exp['exam']:
            add_bullet_para(c, b, size=8.25, color='27364A', bullet='▪', bullet_color=c_accent, left=0.36, after=1.0, line=1.2, bold_color=c_primary)

def add_label_cell(cell, text, cfg, first=False, before=0):
    if first and cell.paragraphs and not cell.paragraphs[0].text and len(cell.paragraphs[0].runs) == 0:
        p = cell.paragraphs[0]
    else:
        p = cell.add_paragraph()
    para_fmt(p, before=before, after=2, line=1.1, keep_next=True)
    r = p.add_run('▍' + text); set_run_font(r, '微软雅黑', 'Calibri', 10.2, True, cfg['primary'] if False else STYLES[cfg.get('_subject', '通用')]['primary'] if False else '1F2937')
    # 用主题色覆盖：仅“▍”着色
    p.runs[0].text = '▍'
    set_run_font(p.runs[0], '宋体', 'Calibri', 10.5, True, cfg.get('primary', '1F4E79'))
    r2 = p.add_run(text); set_run_font(r2, '微软雅黑', 'Calibri', 10.2, True, cfg.get('primary', '1F4E79'))
    return p

def add_label_doc(doc, text, cfg, before=5):
    p = doc.add_paragraph(); para_fmt(p, before=before, after=2, line=1.1, keep_next=True)
    r = p.add_run('▍'); set_run_font(r, '宋体', 'Calibri', 10.5, True, cfg['primary'])
    r = p.add_run(text); set_run_font(r, '微软雅黑', 'Calibri', 10.2, True, cfg['primary'])
    return p

def add_quick_section(doc, title, subtitle, items, subject, page_break=True):
    cfg = STYLES[subject]
    p = doc.add_paragraph(style='Heading 3'); para_fmt(p, before=0, after=4, line=1.1, keep_next=True, page_break=page_break)
    r = p.add_run(title); set_run_font(r, '微软雅黑', 'Calibri', 14.8, True, cfg['primary'])
    add_bottom_border(p, cfg['accent'], 10, 4)
    if subtitle:
        sp = doc.add_paragraph(); para_fmt(sp, before=2, after=5, line=1.35)
        add_rich(sp, subtitle, size=8.8, color=MUTED)
    add_data_table(doc, ['实验 / 栏目', '操作与现象', '结论 / 方法', '高考提示'], items, [3.2, 5.6, 4.6, 3.8],
                   header_fill=cfg['primary'], body_size=8.15, header_size=8.4, alt_fill=cfg['pale'], border_color=BORDER,
                   first_col_bold=True, bold_color=cfg['primary'], body_line=1.2)

def add_practice_section(doc, rows, subject='生物学', page_break=True):
    cfg = STYLES[subject]
    p = doc.add_paragraph(style='Heading 3'); para_fmt(p, before=0, after=4, line=1.1, keep_next=True, page_break=page_break)
    r = p.add_run('模型·调查·实践类实验精要'); set_run_font(r, '微软雅黑', 'Calibri', 14.8, True, cfg['primary'])
    add_bottom_border(p, cfg['accent'], 10, 4)
    sp = doc.add_paragraph(); para_fmt(sp, before=2, after=5, line=1.35)
    add_rich(sp, '以下为本册“探究·实践”中的模型建构、调查与实践类活动；与核心实验一样，它们同样可能成为高考实验题的情境来源。', size=8.8, color=MUTED)
    headers = ['编号 / 名称', '教材位置', '目的与方法', '结果与要点', '高考提示']
    body = [[f"{r[0]}\n{r[1]}", r[2], r[3].replace('目的：', '').replace('方法：', '\n方法：'), r[4].replace('结果：', '').replace('要点：', '\n要点：'), r[5]] for r in rows]
    t = add_data_table(doc, headers, body, [3.0, 2.5, 5.0, 4.5, 2.2], header_fill=cfg['primary'], body_size=8.05, header_size=8.4,
                       alt_fill=cfg['pale'], border_color=BORDER, first_col_bold=True, bold_color=cfg['primary'], body_line=1.2)
    return t

def add_module(doc, mod, S):
    subject = S['subject']; cfg = STYLES[subject]
    add_h2_plain(doc, f"{mod['module_no']}　{mod['module']}", color=cfg['primary'], border=cfg['accent'], page_break=True, before=0, after=6, size=17.5)
    # 导语框
    p = doc.add_paragraph(); para_fmt(p, before=3, after=7, line=1.42, left=0.15, right=0.15)
    shade_paragraph(p, cfg['light']); add_left_border(p, cfg['primary'], 20, 7)
    add_rich(p, mod['intro'], size=9.8, color='334155', bold_color='132238')
    # 本册核心实验一览
    p = doc.add_paragraph(); para_fmt(p, before=2, after=4, line=1.1, keep_next=True)
    r = p.add_run('本册核心实验一览'); set_run_font(r, '微软雅黑', 'Calibri', 11.2, True, cfg['primary'])
    rows = [[e['id'], e['title'], e['kind'], e['method'], e['level']] for e in mod['exps']]
    add_data_table(doc, ['编号', '实验名称', '类型 / 栏目', '核心方法', '指数'], rows, [1.9, 6.3, 3.2, 3.9, 1.9],
                   header_fill=cfg['primary'], body_size=8.45, header_size=8.4, alt_fill=cfg['pale'], first_col_bold=True,
                   bold_color=cfg['primary'])
    p = doc.add_paragraph(); para_fmt(p, before=5, after=0, line=1.3)
    add_rich(p, f"共 **{len(mod['exps'])}** 个核心实验。以下每个实验独立成页，建议先合上书本回忆装置与步骤，再对照本书批注遗漏点。", size=8.6, color=MUTED, bold_color=cfg['primary'])
    # 实验页
    for e in mod['exps']:
        add_experiment(doc, e, subject)
    # 实践活动（生物学）
    pra = mod.get('practice') or []
    if pra:
        add_practice_section(doc, pra, subject, page_break=True)
    # 其他实验速查
    q = mod.get('quick') or []
    if q:
        add_quick_section(doc, '本册其他实验与科学史速查', '覆盖本册演示实验、做一做、拓展学习与科学史经典实验；按“实验—操作/现象—结论/方法—高考提示”压缩整理，便于考前快速回看。', q, subject, page_break=True)

# ---------------- 附录 ----------------

def add_appendices(doc, figure_list):
    c = STYLES['通用']
    add_h1(doc, '附录　实验速查与答题规范', kicker='APPENDICES  ·  考前速查', color=c['primary'], kicker_color=c['accent'], page_break=True)
    add_body_paragraph(doc, '附录部分把最易混淆、最易失分的实验安全、现象、答题模板与插图出处集中成表，适合考前快速翻阅；其中“高频现象与试剂速查”按学科混排，便于跨模块对照记忆。', size=9.6, after=4, line=1.4)
    add_h2_plain(doc, '附录一　实验安全与意外处置速查', color=c['primary'], border=c['accent'], before=8, after=4, size=13.5)
    add_body_paragraph(doc, '安全是实验的第一原则。遇到意外先切断电源/火源、保持通风、撤离人员，再按规范处置；严重情况立即就医或报警。', size=9.2, after=4, line=1.35)
    add_data_table(doc, SAFETY_TABLE['headers'], SAFETY_TABLE['rows'], SAFETY_TABLE['widths'], header_fill='7F1D1D', body_size=8.2, header_size=8.4,
                   alt_fill='FEF7F5', first_col_bold=True, bold_color='7F1D1D')
    add_h2_plain(doc, '附录二　高频实验现象与试剂速查', color=c['primary'], border=c['accent'], before=0, after=4, size=13.5, page_break=True)
    add_body_paragraph(doc, '本表按“学科—项目—现象/条件—结论/易错”整理三科高频实验现象与试剂，适合与正文各实验页交叉对照；颜色、沉淀、气味、条件一个都不能少。', size=9.2, after=4, line=1.35)
    add_data_table(doc, PHENOMENA_TABLE['headers'], PHENOMENA_TABLE['rows'], PHENOMENA_TABLE['widths'], header_fill=c['primary'], body_size=8.05, header_size=8.4,
                   alt_fill='F8FAFC', first_col_bold=True, center_cols=(0,), bold_color=c['primary'])
    add_h2_plain(doc, '附录三　高考实验规范答题模板', color=c['primary'], border=c['accent'], before=0, after=4, size=13.5, page_break=True)
    add_body_paragraph(doc, '实验简答题的失分，很多不是“不会”，而是“没写全、没写准”。下表按设问类型拆解答题要素；考试时先判断设问类型，再按要素逐条落笔。', size=9.2, after=4, line=1.35)
    add_data_table(doc, ANSWER_TABLE['headers'], ANSWER_TABLE['rows'], ANSWER_TABLE['widths'], header_fill=c['primary'], body_size=8.15, header_size=8.4,
                   alt_fill='F8FAFC', first_col_bold=True, bold_color=c['primary'])
    add_h2_plain(doc, '附录四　教材插图来源索引', color=c['primary'], border=c['accent'], before=0, after=4, size=13.5, page_break=True)
    add_body_paragraph(doc, '下表列出正文所有插图的教材出处。所有图片均直接截取自人民教育出版社 2019 年版普通高中教科书，仅作体例统一裁剪，未改变图表内容。', size=9.0, after=4, line=1.35)
    rows = [[fig[0], fig[1], fig[2]] for fig in figure_list]
    add_data_table(doc, ['实验编号', '实验名称', '教材出处（人教版）'], rows, [2.1, 5.3, 9.8], header_fill=c['primary'], body_size=7.85, header_size=8.4,
                   alt_fill='F8FAFC', first_col_bold=True, bold_color=c['primary'], cell_tb=18)
    p = doc.add_paragraph(); para_fmt(p, before=7, after=0, line=1.2, align=WD_ALIGN_PARAGRAPH.CENTER)
    r = p.add_run('— 全书完 —'); set_run_font(r, '微软雅黑', 'Calibri', 9, False, MUTED)
    r = p.add_run('　愿你在每一次实验复习中，看见原理，也看见方法。'); set_run_font(r, '宋体', 'Calibri', 8.6, False, MUTED)

# ---------------- 主流程 ----------------

def main():
    doc = Document()
    setup_styles(doc)
    add_cover(doc)
    add_front_matter(doc)
    # 正文新节
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    setup_section(sec, top=1.65, bottom=1.45, left=1.9, right=1.9)
    add_page_header_footer(sec)
    set_section_page_number(sec, 'decimal', 1)
    add_general(doc)
    # 三篇
    for S in SUBJECTS:
        add_subject_intro(doc, S)
        for mod in S['modules']:
            add_module(doc, mod, S)
    # 插图列表
    figure_list = []
    for S in SUBJECTS:
        for mod in S['modules']:
            for e in mod['exps']:
                if e.get('fig') and os.path.exists(os.path.join(FIG_DIR, e['fig'] + '.png')):
                    figure_list.append((e['id'], e['title'], e['fig_src']))
    add_appendices(doc, figure_list)
    doc.save(OUT_DOCX)
    print('saved', OUT_DOCX, 'figures', len(figure_list))
    # 保存图源清单供核对
    json.dump([{'id': e['id'], 'title': e['title'], 'fig': e['fig'], 'fig_src': e['fig_src']}
               for S in SUBJECTS for mod in S['modules'] for e in mod['exps'] if e.get('fig') and os.path.exists(os.path.join(FIG_DIR, e['fig'] + '.png'))],
              open('work/figures_used.json', 'w', encoding='utf-8'), ensure_ascii=False, indent=1)

if __name__ == '__main__':
    main()
