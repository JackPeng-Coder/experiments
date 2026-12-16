# -*- coding: utf-8 -*-
import zipfile, re
for f in ['高中理化生实验复习全书.docx', '高中理化生实验配套习题册.docx']:
    z = zipfile.ZipFile(f)
    bad = []
    for n in z.namelist():
        if n.startswith('word/') and n.endswith('.xml') and n not in ('word/styles.xml', 'word/stylesWithEffects.xml'):
            # 仅检查正文/页眉页脚/编号等实际使用的 XML；styles.xml 中未使用的内置样式定义不影响页面显示
            x = z.read(n).decode('utf-8', 'ignore')
            fills = set(re.findall(r'w:fill="([0-9A-Fa-f]{6})"', x))
            badfills = [c for c in fills if c.upper() not in ('FFFFFF', 'AUTO')]
            cols = set(re.findall(r'<w:color w:val="([0-9A-Fa-f]{6})"', x))
            badcols = [c for c in cols if not (c[0:2] == c[2:4] == c[4:6])]
            if badfills or badcols:
                bad.append((n, badfills, badcols))
    print(f, 'non-white fills / colored text:', bad[:8])
