# -*- coding: utf-8 -*-
import sys, re, os
sys.path.insert(0, 'data')
import physics_data, chemistry_data, biology_data, biology_extra

files = {'P': ('physics_data.py', physics_data.PHYSICS), 'C': ('chemistry_data.py', chemistry_data.CHEMISTRY), 'B': ('biology_data.py', biology_data.BIOLOGY)}
for name, (fn, mod) in files.items():
    exps = [e for m in mod for e in m['exps']]
    print(name, 'modules', len(mod), 'exps', len(exps))
    txt = open('data/' + fn, encoding='utf-8').read()
    bad = re.findall(r'[\u0400-\u04FF\uac00-\ud7af]+', txt)
    print('  cyrillic/hangul:', bad[:10])
    for m in mod:
        print('  ', m['module'], 'exps', len(m['exps']), 'quick', len(m['quick']))
    for e in exps:
        for key in ['id', 'title', 'principle', 'steps', 'results', 'notes', 'exam']:
            if key not in e or not e[key]:
                print('  MISSING', e.get('id'), key)
        if e.get('fig') and not os.path.exists('assets/figs/' + e['fig'] + '.png'):
            print('  NO FIG FILE', e['id'], e['fig'])
