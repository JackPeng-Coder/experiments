# -*- coding: utf-8 -*-
import sys, os, re
sys.path.insert(0, 'data'); sys.path.insert(0, 'scripts')
from workbook_physics import WORKBOOK_PHYSICS
from workbook_chemistry import WORKBOOK_CHEMISTRY
from workbook_biology import WORKBOOK_BIOLOGY
from mathify import texify
books = [('物理', WORKBOOK_PHYSICS), ('化学', WORKBOOK_CHEMISTRY), ('生物学', WORKBOOK_BIOLOGY)]
tot = 0
for subj, mods in books:
    n = sum(len(m['questions']) for m in mods); tot += n
    print(subj, 'modules', len(mods), 'questions', n)
    for m in mods:
        qs = m['questions']
        assert len(qs) == 8, (subj, m['module'], len(qs))
        for i, q in enumerate(qs):
            t = q['type']
            exp_type = '选择题' if i < 3 else ('填空题' if i < 6 else ('实验探究题' if t == '实验探究题' else '综合应用题'))
            if t != exp_type:
                print('  TYPE MISMATCH', m['module'], i + 1, t, 'expected', exp_type)
            if t == '选择题' and len(q.get('options', [])) != 4:
                print('  OPTIONS MISMATCH', m['module'], i + 1)
            if i < 3 and q['answer'] not in 'ABCD':
                print('  ANSWER BAD', m['module'], i + 1, q['answer'])
            if q.get('fig') and not os.path.exists('assets/figs/' + q['fig'] + '.png'):
                print('  MISSING FIG', m['module'], i + 1, q['fig'])
            # try texify
            try:
                for k in ['stem', 'answer', 'analysis']:
                    out = texify(q[k])
                    if out.count('$') % 2:
                        print('  UNBALANCED $', m['module'], i + 1, k)
            except Exception as e:
                print('  TEXIFY ERR', m['module'], i + 1, type(e).__name__, e)
            # leftover fullwidth equations or arrow eq with chemical formulas not converted
            if '＝' in q['stem'] and '$' not in texify(q['stem']):
                print('  LEFTOVER ＝', m['module'], i + 1, q['stem'][:60])
print('TOTAL', tot)
