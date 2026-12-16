# -*- coding: utf-8 -*-
import os, sys, re
from docx import Document
from docx.shared import Cm, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_TAB_ALIGNMENT
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.enum.section import WD_SECTION
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from PIL import Image

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
sys.path.insert(0, os.path.join(HERE, '..', 'data'))
from docx_helpers import *
import build_doc as bd
from build_doc import (spacer, add_custom_title, add_body_paragraph, add_bullet_para, add_data_table,
                       add_h1, add_h2_plain)
from workbook_physics import WORKBOOK_PHYSICS
from workbook_chemistry import WORKBOOK_CHEMISTRY
from workbook_biology import WORKBOOK_BIOLOGY

OUT_DOCX = '高中理化生实验配套习题册.docx'
FIG_DIR = 'assets/figs'
STYLES = bd.STYLES
INK, MUTED, BORDER, WARM, WARM_BORDER = bd.INK, bd.MUTED, bd.BORDER, bd.WARM, bd.WARM_BORDER

WORKBOOKS = [
    {'subject': '物理', 'title': '第一篇　物理实验训练', 'kicker': 'PART 01  ·  PHYSICS WORKBOOK', 'en': 'PHYSICS', 'modules': WORKBOOK_PHYSICS,
     'lead': '物理训练按教材六册编排，每模块 8 题：3 道选择、3 道填空与简答、2 道实验探究或综合应用。重点巩固纸带与图像、电学实验、误差分析和实验设计。'},
    {'subject': '化学', 'title': '第二篇　化学实验训练', 'kicker': 'PART 02  ·  CHEMISTRY WORKBOOK', 'en': 'CHEMISTRY', 'modules': WORKBOOK_CHEMISTRY,
     'lead': '化学训练按教材五册编排，每模块 8 题：3 道选择、3 道填空与简答、2 道实验探究或综合应用。重点巩固实验操作、现象与方程式、定量计算和实验方案评价。'},
    {'subject': '生物学', 'title': '第三篇　生物实验训练', 'kicker': 'PART 03  ·  BIOLOGY WORKBOOK', 'en': 'BIOLOGY', 'modules': WORKBOOK_BIOLOGY,
     'lead': '生物训练按教材五册编排，每模块 8 题：3 道选择、3 道填空与简答、2 道实验探究或综合应用。重点巩固教材“探究·实践”、科学史方法、对照实验与规范表述。'},
]

def subject_cfg(s): return STYLES[s]

# ---------------- 页眉页脚 ----------------

def add_wb_header_footer(section):
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    hp = section.header.paragraphs[0]; hp.text = ''
    para_fmt(hp, before=0, after=0, line=1.0)
    hp.paragraph_format.tab_stops.add_tab_stop(Cm(17.2), WD_TAB_ALIGNMENT.RIGHT)
    r = hp.add_run('高中理化生实验配套习题册'); set_run_font(r, '微软雅黑', 'Calibri', 8, False, MUTED)
    r = hp.add_run('\t同步训练 · 答案全解全析'); set_run_font(r, '微软雅黑', 'Calibri', 8, False, MUTED)
    add_bottom_border(hp, BORDER, 4, 3)
    fp = section.footer.paragraphs[0]; fp.text = ''
    para_fmt(fp, before=0, after=0, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_page_number_field(fp)

# ---------------- 封面 ----------------

def add_cover(doc):
    sec = doc.sections[0]
    bd.setup_section(sec, top=1.3, bottom=1.2, left=1.9, right=1.9)
    t = doc.add_table(rows=1, cols=3)
    set_table_fixed(t, [5.733, 5.733, 5.733]); clear_table_borders(t); set_table_cell_margins(t, 0, 0, 0, 0)
    for i, col in enumerate(['1F4E79', 'B45309', '2F6B3F']):
        set_cell_shading(t.cell(0, i), col); set_row_height(t.rows[0], 0.36)
        p = t.cell(0, i).paragraphs[0]; para_fmt(p, 0, 0, 1.0); r = p.add_run(''); set_run_font(r, size=1)
    spacer(doc, 14)
    p = doc.add_paragraph(); para_fmt(p, before=0, after=4, line=1.1)
    r = p.add_run('WORKBOOK  /  COMPANION EXERCISES'); set_run_font(r, 'Calibri', 'Calibri', 9.5, True, 'B45309')
    p = doc.add_paragraph(); para_fmt(p, before=0, after=2, line=1.05)
    r = p.add_run('高中理化生实验配套习题册'); set_run_font(r, '微软雅黑', 'Calibri', 35, True, '132238')
    p = doc.add_paragraph(); para_fmt(p, before=2, after=1, line=1.08)
    for txt, col in [('物理', '1F4E79'), (' · ', '9AA4B2'), ('化学', 'B45309'), (' · ', '9AA4B2'), ('生物', '2F6B3F')]:
        r = p.add_run(txt); set_run_font(r, '微软雅黑', 'Calibri', 23, True, col)
    p = doc.add_paragraph(); para_fmt(p, before=2, after=9, line=1.15)
    r = p.add_run('同步训练 · 实验探究 · 高考提升'); set_run_font(r, '微软雅黑', 'Calibri', 15.5, False, '475569')
    p = doc.add_paragraph(); para_fmt(p, before=0, after=6, line=1.0); add_bottom_border(p, '132238', 12, 1)
    p = doc.add_paragraph(); para_fmt(p, before=5, after=12, line=1.55, right=1.0)
    add_rich(p, '配套《高中理科实验全解》使用，按 **16 个教材模块**编排 **128 道实验题**（物理 48 题、化学 40 题、生物学 40 题）。每模块 8 题：3 道选择、3 道填空与简答、2 道实验探究或综合应用；题题标注对应实验，答案另册附全解全析。', size=11, color='334155', bold_color='132238')
    cards = [
        ('物理', '1F4E79', 'EAF2FA', '48 道', '6 个模块', '纸带图像 / 电学实验 / 误差分析', '选择题 18 · 填空简答 18 · 探究综合 12'),
        ('化学', 'B45309', 'FDF1E5', '40 道', '5 个模块', '气体制备 / 现象方程式 / 定量实验', '选择题 15 · 填空简答 15 · 探究综合 10'),
        ('生物', '2F6B3F', 'EDF6E8', '40 道', '5 个模块', '显微观察 / 对照实验 / 教材实践', '选择题 15 · 填空简答 15 · 探究综合 10'),
    ]
    t = doc.add_table(rows=1, cols=3); set_table_fixed(t, [5.733, 5.733, 5.733]); clear_table_borders(t); set_table_cell_margins(t, 110, 100, 150, 150)
    for i, (name, primary, light, cnt, mods, desc, detail) in enumerate(cards):
        c = t.cell(0, i); set_cell_shading(c, light); set_cell_borders(c, primary, 6, ('top',))
        p = c.paragraphs[0]; para_fmt(p, before=0, after=2, line=1.0)
        r = p.add_run(name); set_run_font(r, '微软雅黑', 'Calibri', 19, True, primary)
        p = c.add_paragraph(); para_fmt(p, before=2, after=2, line=1.1)
        r = p.add_run(cnt); set_run_font(r, '微软雅黑', 'Calibri', 14, True, '132238')
        r = p.add_run('　' + mods); set_run_font(r, '宋体', 'Calibri', 9, False, MUTED)
        p = c.add_paragraph(); para_fmt(p, before=1, after=2, line=1.25)
        r = p.add_run(desc); set_run_font(r, '宋体', 'Calibri', 8.8, False, '475569')
        p = c.add_paragraph(); para_fmt(p, before=2, after=0, line=1.25)
        r = p.add_run(detail); set_run_font(r, '宋体', 'Calibri', 8.2, False, MUTED)
    set_row_height(t.rows[0], 4.7)
    spacer(doc, 12)
    t = doc.add_table(rows=1, cols=4); set_table_fixed(t, [4.3, 4.3, 4.3, 4.3]); clear_table_borders(t); set_table_cell_margins(t, 60, 60, 100, 100)
    feats = [('128 道', '教材同步训练题'), ('16 个', '模块逐一对应'), ('8 题/模块', '选择 · 填空 · 探究'), ('全解全析', '答案与解析独立成篇')]
    for i, (num, lab) in enumerate(feats):
        c = t.cell(0, i); set_cell_shading(c, 'F8FAFC'); set_cell_borders(c, BORDER, 4, ('top', 'bottom'))
        p = c.paragraphs[0]; para_fmt(p, 2, 0, 1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
        r = p.add_run(num); set_run_font(r, '微软雅黑', 'Calibri', 14.5, True, '132238')
        p = c.add_paragraph(); para_fmt(p, 0, 2, 1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
        r = p.add_run(lab); set_run_font(r, '宋体', 'Calibri', 8.5, False, MUTED)
    spacer(doc, 12)
    p = doc.add_paragraph(); para_fmt(p, before=4, after=0, line=1.2); add_top_border(p, BORDER, 6, 6)
    r = p.add_run('所有实验配图均取自教材  ·  题题标注对应复习实验  ·  2026 高考复习版'); set_run_font(r, '微软雅黑', 'Calibri', 8.6, False, MUTED)

# ---------------- 编写说明与目录 ----------------

def add_front_matter(doc):
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    bd.setup_section(sec, top=1.5, bottom=1.35, left=2.0, right=2.0)
    add_wb_header_footer(sec)
    set_section_page_number(sec, 'lowerRoman', 1)
    add_custom_title(doc, '编写说明与使用指南', '132238', 22.5, 0, 6)
    add_body_paragraph(doc, '这本习题册是《高中理科实验全解》的配套训练用书。它不重复罗列知识点，而是把复习书中的 85 个核心实验转化为 128 道可练、可测、可反思的题目，帮助你在“做题—对照—回扣教材”中把实验真正掌握。', size=10.0, after=4, line=1.45)
    for label, text in [
        ('**编排结构**', '按物理 6 册、化学 5 册、生物学 5 册编排，共 16 个模块，每模块 8 题：选择题 3 道、填空与简答 3 道、实验探究或综合应用 2 道。每题均标注“对应复习”实验编号，可与《复习全书》同步使用。'),
        ('**答案设置**', '参考答案与解析集中放在全书最后，独立成篇：每模块先给出选择题答案速查，再逐题给出答案与解析。解析不只给结论，更说明“为什么这样做、易错在哪里”，方便自查与二次巩固。'),
        ('**使用建议**', '第一遍按模块限时完成，选择题与填空简答每题 1～2 分钟，实验探究题每题 5～8 分钟；第二遍只做错题，并在错题表中写明错因与对应复习实验；考前重点回看错题与解析中的规范表述。'),
        ('**答题要求**', '选择题将答案填在题号前的括号内；填空题在横线上作答，注意单位、有效数字、化学用语书写规范；实验探究题按“材料等量且相同→分组→对照→条件相同且适宜→观测指标→取平均→结论”的逻辑分点作答。'),
        ('**关于插图**', '本册少量实验配图全部直接截取自人教版教材，仅用于设置情境与识图题，每幅图下均标注教材、页码与图号/栏目；其余题目通过文字描述装置与数据，不依赖额外图片。'),
    ]:
        add_body_paragraph(doc, f'{label}　{text}', size=9.65, after=3, line=1.4)
    p = doc.add_paragraph(); para_fmt(p, before=5, after=3, line=1.1, keep_next=True)
    r = p.add_run('训练模块与题量一览'); set_run_font(r, '微软雅黑', 'Calibri', 11, True, '132238')
    rows = [
        ['物理', '6', '48', '18 / 18 / 12', '约 55 分钟', '实验原理、数据处理、电路与误差'],
        ['化学', '5', '40', '15 / 15 / 10', '约 45 分钟', '操作规范、现象方程式、定量计算'],
        ['生物学', '5', '40', '15 / 15 / 10', '约 45 分钟', '教材实践、对照实验、规范表述'],
        ['合计', '16', '128', '48 / 48 / 32', '—', '按模块逐练，答案全解全析'],
    ]
    add_data_table(doc, ['学科', '模块数', '题量', '选择 / 填空简答 / 探究综合', '建议用时', '训练重点'], rows, [1.5, 1.5, 1.4, 4.1, 2.3, 6.2],
                   header_fill='1F2937', body_size=8.0, header_size=8.1, alt_fill='F8FAFC', cell_tb=26, center_cols=(0, 1, 2, 3, 4))
    p = doc.add_paragraph(); para_fmt(p, before=5, after=0, line=1.3)
    add_rich(p, '**提示：**答案单独成篇，建议做完一个模块后先只核对答案，不急着看解析；对错题先自己找错因，再对照解析与《复习全书》对应实验页。', size=8.6, color=MUTED, bold_color='132238')
    # 目录
    add_custom_title(doc, '目　录', '132238', 23, 0, 4, page_break=True)
    p = doc.add_paragraph(); para_fmt(p, before=0, after=8, line=1.2)
    r = p.add_run('目录按“篇—模块”编排；题目按模块连续编号，答案与解析见书末。'); set_run_font(r, '宋体', 'Calibri', 8.6, False, MUTED)
    toc_p = doc.add_paragraph(); para_fmt(toc_p, before=0, after=0, line=1.2)
    r = toc_p.add_run()
    fld_begin = OxmlElement('w:fldChar'); fld_begin.set(qn('w:fldCharType'), 'begin'); fld_begin.set(qn('w:dirty'), 'true')
    instr = OxmlElement('w:instrText'); instr.set(qn('xml:space'), 'preserve'); instr.text = ' TOC \\o "1-2" \\h \\z \\u '
    fld_sep = OxmlElement('w:fldChar'); fld_sep.set(qn('w:fldCharType'), 'separate')
    t = OxmlElement('w:t'); t.text = '请在 Word 中右键单击此处，选择“更新域”生成目录。'
    fld_end = OxmlElement('w:fldChar'); fld_end.set(qn('w:fldCharType'), 'end')
    r._r.append(fld_begin); r._r.append(instr); r._r.append(fld_sep); r._r.append(t); r._r.append(fld_end)
    set_run_font(r, size=9, color=MUTED)

# ---------------- 题目 ----------------

def add_type_label(doc, text, subject):
    cfg = STYLES[subject]
    p = doc.add_paragraph(); para_fmt(p, before=7, after=3, line=1.1, keep_next=True)
    r = p.add_run('▍' + text); set_run_font(r, '微软雅黑', 'Calibri', 10.5, True, cfg['primary'])
    return p

def add_wb_figure(doc, fig, cap, src):
    path = os.path.join(FIG_DIR, fig + '.png')
    if not os.path.exists(path):
        return
    iw, ih = Image.open(path).size
    max_w, max_h = 8.2, 5.2
    w_cm = max_w
    if w_cm * ih / iw > max_h:
        w_cm = max_h * iw / ih
    h_cm = w_cm * ih / iw
    p = doc.add_paragraph(); para_fmt(p, before=3, after=1, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER, keep_next=True, left=0.65)
    p.paragraph_format.left_indent = Cm(2.2); p.paragraph_format.right_indent = Cm(1.0)
    add_para_border(p, BORDER, 4, 4)
    p.add_run().add_picture(path, width=Cm(w_cm), height=Cm(h_cm))
    p = doc.add_paragraph(); para_fmt(p, before=0, after=4, line=1.15, align=WD_ALIGN_PARAGRAPH.CENTER, keep_next=True)
    r = p.add_run('▲ ' + cap + '　（教材来源：' + src + '）'); set_run_font(r, '宋体', 'Calibri', 7.3, False, MUTED)
    return p

def add_wb_question(doc, q, n, subject):
    cfg = STYLES[subject]
    lines = [x for x in q['stem'].split('\n') if x.strip() != '']
    # 第一行（带题号）
    p = doc.add_paragraph(); para_fmt(p, before=6, after=1, line=1.3, left=0.68, first=-0.68, keep_next=True)
    r = p.add_run(f'{n}. '); set_run_font(r, 'Calibri', 'Calibri', 10.5, True, cfg['primary'])
    add_rich(p, lines[0], size=10.0, color=INK, bold_color='132238')
    for line in lines[1:]:
        p = doc.add_paragraph(); para_fmt(p, before=1, after=1, line=1.28, left=0.68, keep_next=True)
        add_rich(p, line, size=10.0, color=INK, bold_color='132238')
    # 元信息
    p = doc.add_paragraph(); para_fmt(p, before=0, after=2, line=1.05, left=0.68, keep_next=True)
    r = p.add_run(f"对应复习：{q.get('exp','—')}　|　{q['type']}　|　难度：{q['level']}"); set_run_font(r, '宋体', 'Calibri', 7.6, False, MUTED)
    # 配图
    if q.get('fig'):
        add_wb_figure(doc, q['fig'], q.get('fig_cap', ''), q.get('fig_src', ''))
    # 选项
    opts = q.get('options') or []
    if opts:
        for i, opt in enumerate(opts):
            p = doc.add_paragraph(); para_fmt(p, before=0, after=1, line=1.22, left=1.12, first=-0.42, keep_next=(i < len(opts) - 1))
            add_rich(p, opt, size=9.8, color=INK, bold_color='132238')
    else:
        spacer(doc, 6)

def add_question_module(doc, mod, S):
    subject = S['subject']; cfg = STYLES[subject]
    add_h2_plain(doc, f"{mod['module']}　实验训练", color=cfg['primary'], border=cfg['accent'], page_break=True, before=0, after=5, size=16.5)
    p = doc.add_paragraph(); para_fmt(p, before=2, after=3, line=1.38, left=0.15, right=0.15)
    shade_paragraph(p, cfg['light']); add_left_border(p, cfg['primary'], 20, 7)
    add_rich(p, mod['intro'], size=9.4, color='334155', bold_color='132238')
    # 小提示
    p = doc.add_paragraph(); para_fmt(p, before=1, after=1, line=1.15)
    r = p.add_run('本模块 8 题：1～3 选择题　4～6 填空与简答　7～8 实验探究/综合应用　　（答案见书末）'); set_run_font(r, '宋体', 'Calibri', 7.8, False, MUTED)
    qs = mod['questions']
    assert len(qs) == 8, (mod['module'], len(qs))
    add_type_label(doc, '一、选择题（每小题只有一个选项符合题意）', subject)
    for i in range(0, 3):
        add_wb_question(doc, qs[i], i + 1, subject)
    add_type_label(doc, '二、填空与简答', subject)
    for i in range(3, 6):
        add_wb_question(doc, qs[i], i + 1, subject)
    add_type_label(doc, '三、实验探究与综合应用', subject)
    for i in range(6, 8):
        add_wb_question(doc, qs[i], i + 1, subject)

# ---------------- 答案 ----------------

def add_answer_item(doc, q, n, subject):
    cfg = STYLES[subject]
    p = doc.add_paragraph(); para_fmt(p, before=4, after=1, line=1.28, left=0.62, first=-0.62, keep_together=True)
    r = p.add_run(f'{n}. '); set_run_font(r, 'Calibri', 'Calibri', 10.0, True, cfg['primary'])
    r = p.add_run('【答案】'); set_run_font(r, '微软雅黑', 'Calibri', 9.2, True, cfg['primary'])
    add_rich(p, q['answer'], size=9.2, color=INK, bold_color=cfg['primary'])
    p = doc.add_paragraph(); para_fmt(p, before=0, after=2, line=1.28, left=0.62, keep_together=True)
    r = p.add_run('【解析】'); set_run_font(r, '微软雅黑', 'Calibri', 8.9, True, cfg['accent'])
    add_rich(p, q['analysis'], size=8.75, color='334155', bold_color=cfg['primary'])

def add_answer_module(doc, mod, S, first=False):
    subject = S['subject']; cfg = STYLES[subject]
    add_h2_plain(doc, f"{subject} · {mod['module']}", color=cfg['primary'], border=cfg['accent'], page_break=True, before=0, after=5, size=15.5)
    qs = mod['questions']
    choice = '　'.join(f"{i+1}. {qs[i]['answer']}" for i in range(3))
    p = doc.add_paragraph(); para_fmt(p, before=2, after=5, line=1.25, left=0.12, right=0.12)
    shade_paragraph(p, cfg['light']); add_left_border(p, cfg['primary'], 18, 6)
    r = p.add_run('选择题答案速查：'); set_run_font(r, '微软雅黑', 'Calibri', 9.2, True, cfg['primary'])
    r = p.add_run(choice); set_run_font(r, 'Calibri', 'Calibri', 9.4, True, '132238')
    for i, q in enumerate(qs):
        add_answer_item(doc, q, i + 1, subject)

# ---------------- 错题记录 ----------------

def add_record_page(doc):
    c = STYLES['通用']
    add_h1(doc, '错题记录与二次巩固', kicker='REVIEW  ·  ERROR LOG', color=c['primary'], kicker_color=c['accent'], page_break=True)
    add_body_paragraph(doc, '做完一个模块后，先只对答案、不看解析，把错题按“知识性错误、审题性错误、表达性错误、计算性错误”分类，再对照解析和《复习全书》对应实验页完成二次巩固。', size=9.6, after=4, line=1.4)
    rows = [[str(i + 1), '', '', '', '', ''] for i in range(14)]
    add_data_table(doc, ['序号', '题号', '错因分类', '对应复习实验', '关键纠错点（一句话）', '再练日期'], rows, [1.2, 1.8, 2.6, 3.2, 6.2, 2.2],
                   header_fill='1F2937', body_size=8.4, header_size=8.4, alt_fill='F8FAFC', center_cols=(0, 1, 3, 5), cell_tb=80)
    spacer(doc, 8)
    p = doc.add_paragraph(); para_fmt(p, before=5, after=3, line=1.15)
    r = p.add_run('二次巩固清单'); set_run_font(r, '微软雅黑', 'Calibri', 11, True, '132238')
    for t in ['把错题对应的《复习全书》实验页重新看一遍，重点看“操作流程”和“易错·注意”。', '选择错的题，写出每个错误选项错在哪里；填空错的题，把正确答案遮住重写一遍。', '实验探究题失分，重点检查：是否写“等量、相同且适宜、重复、取平均”，是否先写依据再写结论。', '一周后只重做错题，能独立、规范、完整写出答案才算过关。']:
        add_bullet_para(doc, t, size=9.4, bullet_color=c['accent'], after=2, line=1.35)

# ---------------- 主流程 ----------------

def add_subject_intro(doc, S):
    cfg = STYLES[S['subject']]
    add_h1(doc, S['title'], kicker=S['kicker'], color=cfg['primary'], kicker_color=cfg['accent'], page_break=True)
    p = doc.add_paragraph(); para_fmt(p, before=4, after=8, line=1.42, left=0.15, right=0.15)
    shade_paragraph(p, cfg['light']); add_left_border(p, cfg['primary'], 20, 7)
    add_rich(p, S['lead'], size=10.0, color='334155', bold_color='132238')
    # 模块题量导航
    rows = []
    for m in S['modules']:
        types = {}
        for q in m['questions']: types[q['type']] = types.get(q['type'], 0) + 1
        rows.append([m['module'], '8', '3', '3', '2', ' / '.join(q.get('exp', '') for q in m['questions'][:3]) + ' 等'])
    add_data_table(doc, ['训练模块', '题量', '选择', '填空简答', '探究综合', '代表对应实验'], rows, [5.6, 1.4, 1.4, 1.8, 1.8, 5.2],
                   header_fill=cfg['primary'], body_size=8.6, header_size=8.6, alt_fill=cfg['pale'], center_cols=(1, 2, 3, 4))
    p = doc.add_paragraph(); para_fmt(p, before=6, after=0, line=1.3)
    add_rich(p, '**使用提示：**先独立完成一个模块的 8 道题，再翻到书末核对答案；错题不要只抄答案，回到《复习全书》对应实验页，把装置、步骤、现象与误差重新过一遍。', size=8.8, color=MUTED, bold_color=cfg['primary'])

def add_answers(doc):
    c = STYLES['通用']
    add_h1(doc, '参考答案与解析', kicker='ANSWER KEY  ·  全解全析', color=c['primary'], kicker_color=c['accent'], page_break=True)
    p = doc.add_paragraph(); para_fmt(p, before=4, after=8, line=1.42, left=0.15, right=0.15)
    shade_paragraph(p, c['light']); add_left_border(p, c['accent'], 20, 7)
    add_rich(p, '答案按“物理—化学—生物学”顺序分学科、分模块编排。每个模块先给出选择题答案速查，再逐题给出答案与解析；解析中的化学方程式与物理公式均以标准公式格式呈现。', size=9.8, color='334155', bold_color='132238')
    # 使用说明
    add_h2_plain(doc, '答案使用说明', color=c['primary'], border=c['accent'], before=4, after=4, size=13.5)
    for t in ['选择题做完后先只核对答案，错题在题号旁做记号，不急着看解析；先自己重新判断，再对照解析找错因。', '填空与简答题要注意“规范表述”：化学用语、离子方程式、物理公式与单位、生物学术语都要写完整。', '实验探究题若思路正确但表达失分，重点对照解析中的逻辑顺序与关键词，而不是只抄最终答案。']:
        add_bullet_para(doc, t, size=9.4, bullet_color=c['accent'], after=2, line=1.35)
    for S in WORKBOOKS:
        for mod in S['modules']:
            add_answer_module(doc, mod, S)

def main():
    doc = Document()
    bd.setup_styles(doc)
    add_cover(doc)
    add_front_matter(doc)
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    bd.setup_section(sec, top=1.65, bottom=1.45, left=1.9, right=1.9)
    add_wb_header_footer(sec)
    set_section_page_number(sec, 'decimal', 1)
    for S in WORKBOOKS:
        add_subject_intro(doc, S)
        for mod in S['modules']:
            add_question_module(doc, mod, S)
    add_answers(doc)
    add_record_page(doc)
    doc.save(OUT_DOCX)
    n_q = sum(len(m['questions']) for S in WORKBOOKS for m in S['modules'])
    print('saved', OUT_DOCX, 'questions', n_q)

if __name__ == '__main__':
    main()
