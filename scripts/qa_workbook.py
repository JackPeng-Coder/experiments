# -*- coding: utf-8 -*-
import fitz, os, math
from PIL import Image, ImageDraw, ImageFont
pdf = '高中理化生实验配套习题册.pdf'
d = fitz.open(pdf)
os.makedirs('work/qa_wb', exist_ok=True)
print('pages', d.page_count, 'MB', round(os.path.getsize(pdf) / 1e6, 2))
for i, p in enumerate(d):
    txt = p.get_text().strip()
    if len(txt) < 260:
        print('SHORT PAGE', i + 1, 'chars', len(txt), '::', txt[:80].replace('\n', ' | '))
dpi = 36; cols = 7; rows = 6; per = cols * rows
font = ImageFont.truetype('C:/Windows/Fonts/arial.ttf', 16)
for si in range(0, d.page_count, per):
    sheet = Image.new('RGB', (cols * 225, rows * 320), 'white'); dr = ImageDraw.Draw(sheet)
    for k in range(per):
        pi = si + k
        if pi >= d.page_count: break
        pix = d[pi].get_pixmap(dpi=dpi); im = Image.frombytes('RGB', [pix.width, pix.height], pix.samples); im.thumbnail((215, 295))
        x = (k % cols) * 225 + 5; y = (k // cols) * 320 + 20
        dr.text((x, y - 18), f'{pi + 1}', fill=(180, 0, 0), font=font); sheet.paste(im, (x, y))
    fn = f'work/qa_wb/all_{si // per + 1}.jpg'; sheet.save(fn, quality=82); print(fn, sheet.size)
