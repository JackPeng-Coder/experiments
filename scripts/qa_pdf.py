# -*- coding: utf-8 -*-
import fitz, os, math
from PIL import Image, ImageDraw, ImageFont

pdf = '高中理化生实验复习全书.pdf'
d = fitz.open(pdf)
os.makedirs('work/qa', exist_ok=True)
# 1) 每页文本长度与异常页
for i, p in enumerate(d):
    txt = p.get_text().strip()
    if len(txt) < 260:
        print('SHORT PAGE', i + 1, 'chars', len(txt), '::', txt[:100].replace('\n', ' | '))
# 2) 全部页面缩略图，7列x6行=42页/张
dpi = 36
cols = 7; rows = 6
font = ImageFont.truetype('C:/Windows/Fonts/arial.ttf', 16)
per = cols * rows
for si in range(0, d.page_count, per):
    sheet = Image.new('RGB', (cols * 225, rows * 320), 'white')
    dr = ImageDraw.Draw(sheet)
    for k in range(per):
        pi = si + k
        if pi >= d.page_count: break
        p = d[pi]
        pix = p.get_pixmap(dpi=dpi)
        im = Image.frombytes('RGB', [pix.width, pix.height], pix.samples)
        im.thumbnail((215, 295))
        x = (k % cols) * 225 + 5; y = (k // cols) * 320 + 20
        dr.text((x, y - 18), f'{pi + 1}', fill=(180, 0, 0), font=font)
        sheet.paste(im, (x, y))
    fn = f'work/qa/all_{si // per + 1}.jpg'
    sheet.save(fn, quality=82)
    print(fn, sheet.size)
# 3) 选定页高分辨率
want = [1, 2, 4, 7, 11, 12, 13, 16, 17, 50, 62, 77, 90, 105, 130, 139, 140]
for pg in want:
    if 1 <= pg <= d.page_count:
        p = d[pg - 1]
        pix = p.get_pixmap(dpi=105)
        pix.save(f'work/qa/p{pg:03d}.png')
print('done')
