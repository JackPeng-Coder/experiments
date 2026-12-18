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
from gaokao_physics import WORKBOOK_KNOWLEDGE as _WK_P
from gaokao_chemistry import WORKBOOK_KNOWLEDGE as _WK_C
from gaokao_biology import WORKBOOK_KNOWLEDGE as _WK_B

WORKBOOK_KNOWLEDGE = {}
for _d in (_WK_P, _WK_C, _WK_B):
    for _subj, _mods in _d.items():
        WORKBOOK_KNOWLEDGE.setdefault(_subj, {}).update(_mods)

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
    add_bottom_border(hp, BORDER, 4, 3)
    fp = section.footer.paragraphs[0]; fp.text = ''
    para_fmt(fp, before=0, after=0, line=1.0, align=WD_ALIGN_PARAGRAPH.CENTER)
    add_page_number_field(fp)

# ---------------- 封面 ----------------

def add_cover(doc):
    sec = doc.sections[0]
    bd.setup_section(sec, top=2.2, bottom=1.8, left=2.2, right=2.2)
    p = doc.add_paragraph(); para_fmt(p, before=40, after=8, line=1.0)
    r = p.add_run('高考实验配套训练'); set_run_font(r, '微软雅黑', 'Calibri', 9.5, False, MUTED)
    p = doc.add_paragraph(); para_fmt(p, before=0, after=6, line=1.05)
    r = p.add_run('高中理化生实验配套习题册'); set_run_font(r, '微软雅黑', 'Calibri', 32, True, '111111')
    p = doc.add_paragraph(); para_fmt(p, before=0, after=2, line=1.15)
    for txt, col in [('物理', STYLES['物理']['primary']), (' · ', '555555'), ('化学', STYLES['化学']['primary']), (' · ', '555555'), ('生物', STYLES['生物学']['primary'])]:
        r = p.add_run(txt); set_run_font(r, '微软雅黑', 'Calibri', 20, True if txt.strip() != '·' else False, col)
    p = doc.add_paragraph(); para_fmt(p, before=0, after=14, line=1.15)
    r = p.add_run('同步训练 · 实验探究 · 高考提升'); set_run_font(r, '微软雅黑', 'Calibri', 14, False, '333333')
    p = doc.add_paragraph(); para_fmt(p, before=0, after=16, line=1.0); add_bottom_border(p, '111111', 8, 1)
    p = doc.add_paragraph(); para_fmt(p, before=0, after=12, line=1.55, right=0.5)
    add_rich(p, '配套《高中理科实验全解》使用。按16个教材模块编排128道实验题，每模块8题：选择题3道、填空与简答3道、实验探究或综合应用2道；每模块前设“高考相关知识回顾”，每题标注对应复习实验，参考答案与解析独立成篇。', size=11, color='222222')
    rows = [
        ['物理', '6个模块', '48道', '选择题18 · 填空简答18 · 探究综合12'],
        ['化学', '5个模块', '40道', '选择题15 · 填空简答15 · 探究综合10'],
        ['生物学', '5个模块', '40道', '选择题15 · 填空简答15 · 探究综合10'],
    ]
    tb = add_data_table(doc, ['学科', '模块', '题量', '题型分布'], rows, [2.0, 2.2, 1.8, 9.8], header_fill='1F2937', body_size=9.0, header_size=9.0, first_col_bold=True, center_cols=(0, 1, 2), cell_tb=60, body_line=1.3)
    for i, subj in enumerate(['物理', '化学', '生物学']):
        for rr in tb.rows[i + 1].cells[0].paragraphs[0].runs:
            rr.font.color.rgb = rgb(STYLES[subj]['primary'])
    spacer(doc, 26)
    p = doc.add_paragraph(); para_fmt(p, before=0, after=0, line=1.4)
    r = p.add_run('所有实验配图均取自教材  ·  题题标注对应复习实验  ·  2026 高考复习版'); set_run_font(r, '宋体', 'Calibri', 8.5, False, MUTED)

# ---------------- 编写说明与目录 ----------------

def add_front_matter(doc):
    sec = doc.add_section(WD_SECTION.NEW_PAGE)
    bd.setup_section(sec, top=1.5, bottom=1.35, left=2.0, right=2.0)
    add_wb_header_footer(sec)
    set_section_page_number(sec, 'lowerRoman', 1)
    add_custom_title(doc, '编写说明与使用指南', '132238', 22.5, 0, 6)
    add_body_paragraph(doc, '这本习题册是《高中理科实验全解》的配套训练用书。每个模块先以“高考相关知识回顾”梳理本模块核心概念、公式、方法与易错点，再以 128 道可练、可测、可反思的题目落实复习书中的 85 个核心实验，帮助你在“回顾知识—做题—对照解析—回扣教材”中把实验真正掌握。', size=10.0, after=4, line=1.45)
    for label, text in [
        ('**编排结构**', '按物理 6 册、化学 5 册、生物学 5 册编排，共 16 个模块，每模块 8 题：选择题 3 道、填空与简答 3 道、实验探究或综合应用 2 道。每个模块前设“高考相关知识回顾”，每题均标注“对应复习”实验编号，可与《复习全书》同步使用。'),
        ('**答案设置**', '参考答案与解析集中放在全书最后，独立成篇：每模块先给出选择题答案速查，再逐题给出答案与解析。解析不只给结论，更说明“为什么这样做、易错在哪里”，方便自查与二次巩固。'),
        ('**使用建议**', '每个模块先读“高考相关知识回顾”再限时训练：选择题与填空简答每题 1～2 分钟，实验探究题每题 5～8 分钟；第二遍只做错题，并在错题表中写明错因与对应复习实验；考前重点回看错题、解析中的规范表述以及《复习全书》附录六、附录七。'),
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
    p = doc.add_paragraph(); para_fmt(p, before=8, after=3, line=1.1, keep_next=True)
    r = p.add_run(text); set_run_font(r, '微软雅黑', 'Calibri', 10.5, True, cfg['primary'])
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
    r = p.add_run(cap + '　（教材来源：' + src + '）'); set_run_font(r, '宋体', 'Calibri', 7.3, False, MUTED)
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
    # 高考相关知识回顾
    mk = WORKBOOK_KNOWLEDGE.get(subject, {}).get(mod['module']) or []
    if mk:
        p = doc.add_paragraph(); para_fmt(p, before=3, after=1, line=1.1, keep_next=True)
        r = p.add_run('高考相关知识回顾'); set_run_font(r, '微软雅黑', 'Calibri', 9.5, True, cfg['primary'])
        for b in mk:
            add_bullet_para(doc, b, size=8.55, color='222222', bullet='·', bullet_color=cfg['accent'], left=0.38, after=0.8, line=1.2, bold_color=cfg['primary'])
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
    add_h2_plain(doc, f"{subject} · {mod['module']}", color=cfg['primary'], border=cfg['accent'], page_break=not first, before=0, after=5, size=15.5)
    qs = mod['questions']
    choice = '　'.join(f"{i+1}. {qs[i]['answer']}" for i in range(3))
    p = doc.add_paragraph(); para_fmt(p, before=2, after=5, line=1.25, left=0.12, right=0.12)
    shade_paragraph(p, cfg['light']); add_left_border(p, cfg['primary'], 18, 6)
    r = p.add_run('选择题答案速查：'); set_run_font(r, '微软雅黑', 'Calibri', 9.2, True, cfg['primary'])
    r = p.add_run(choice); set_run_font(r, 'Calibri', 'Calibri', 9.4, True, '111111')
    for i, q in enumerate(qs):
        add_answer_item(doc, q, i + 1, subject)

# ---------------- 错题记录 ----------------

def add_record_page(doc):
    add_h1(doc, '错题记录与二次巩固', color='1F2937', page_break=True)
    add_body_paragraph(doc, '错题按“知识性错误、审题性错误、表达性错误、计算性错误”分类，再对照解析和《复习全书》对应实验页完成二次巩固。', size=9.5, after=4, line=1.4)
    rows = [[str(i + 1), '', '', '', '', ''] for i in range(14)]
    add_data_table(doc, ['序号', '题号', '错因分类', '对应复习实验', '关键纠错点（一句话）', '再练日期'], rows, [1.2, 1.8, 2.6, 3.2, 6.2, 2.2],
                   header_fill='1F2937', body_size=8.4, header_size=8.4, center_cols=(0, 1, 3, 5), cell_tb=80)
    spacer(doc, 8)
    p = doc.add_paragraph(); para_fmt(p, before=5, after=3, line=1.15)
    r = p.add_run('二次巩固要点'); set_run_font(r, '微软雅黑', 'Calibri', 11, True, '111111')
    for t in ['重看错题对应的《复习全书》实验页，重点看“操作流程”和“易错·注意”。', '选择题写出每个错误选项错在哪里；填空与简答题遮住答案重写一遍。', '实验探究题检查是否写出“等量、相同且适宜、重复、取平均”，是否先依据后结论。', '一周后只重做错题，能独立、规范、完整写出答案再算过关。']:
        add_bullet_para(doc, t, size=9.3, bullet='·', bullet_color='111111', after=2, line=1.35)

# ---------------- 主流程 ----------------

def add_subject_intro(doc, S):
    cfg = STYLES[S['subject']]
    add_h1(doc, S['title'], color=cfg['primary'], page_break=True)
    p = doc.add_paragraph(); para_fmt(p, before=4, after=6, line=1.42, left=0.0, right=0.0)
    add_rich(p, S['lead'], size=9.9, color='111111', bold_color=cfg['primary'])
    rows = []
    for m in S['modules']:
        exps = '、'.join(q.get('exp', '') for q in m['questions'][:3])
        rows.append([m['module'], '8', '3', '3', '2', exps + ' 等'])
    add_data_table(doc, ['训练模块', '题量', '选择', '填空简答', '探究综合', '代表对应实验'], rows, [5.6, 1.4, 1.4, 1.8, 1.8, 5.2],
                   header_fill=cfg['primary'], body_size=8.6, header_size=8.6, center_cols=(1, 2, 3, 4))

def add_answers(doc):
    c = STYLES['通用']
    add_h1(doc, '参考答案与解析', color='1F2937', page_break=True)
    p = doc.add_paragraph(); para_fmt(p, before=2, after=4, line=1.4)
    add_rich(p, '答案按“物理—化学—生物学”顺序分学科、分模块编排：每个模块先给出选择题答案速查，再逐题给出答案与解析。', size=9.4, color='222222')
    first_ans = True
    for S in WORKBOOKS:
        for mod in S['modules']:
            add_answer_module(doc, mod, S, first=first_ans)
            first_ans = False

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
