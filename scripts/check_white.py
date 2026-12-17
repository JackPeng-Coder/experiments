# -*- coding: utf-8 -*-
"""检查正文/页眉页脚等实际 XML 中的底纹填充：应全部为纯白（或自动）。主题色仅用于文字、细线与边框。"""
import zipfile, re
for f in ['高中理化生实验复习全书.docx', '高中理化生实验配套习题册.docx']:
    z = zipfile.ZipFile(f)
    bad = []
    for n in z.namelist():
        if n.startswith('word/') and n.endswith('.xml') and n not in ('word/styles.xml', 'word/stylesWithEffects.xml'):
            x = z.read(n).decode('utf-8', 'ignore')
            fills = set(re.findall(r'w:fill="([0-9A-Fa-f]{6})"', x))
            badfills = [c for c in fills if c.upper() not in ('FFFFFF', 'AUTO')]
            if badfills:
                bad.append((n, badfills))
    print(f, 'non-white fills:', bad[:8])
