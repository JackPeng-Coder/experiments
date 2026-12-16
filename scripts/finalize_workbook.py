# -*- coding: utf-8 -*-
"""用 Word COM 更新习题册目录/域、规范目录样式，并导出 PDF。"""
import os, time
import win32com.client as win32

DOCX = os.path.abspath('高中理化生实验配套习题册.docx')
PDF = os.path.abspath('高中理化生实验配套习题册.pdf')

def rgb_int(hexstr):
    h = hexstr.lstrip('#')
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return r + (g << 8) + (b << 16)

def main():
    word = win32.DispatchEx('Word.Application'); word.Visible = False; word.DisplayAlerts = 0; word.ScreenUpdating = False
    doc = None
    try:
        doc = word.Documents.Open(DOCX, ConfirmConversions=False, ReadOnly=False, AddToRecentFiles=False)
        print('opened; paragraphs', doc.Paragraphs.Count, 'tables', doc.Tables.Count, 'tocs', doc.TablesOfContents.Count)
        doc.Fields.Update()
        if doc.TablesOfContents.Count > 0:
            doc.TablesOfContents(1).Update()
        doc.Repaginate(); time.sleep(1)
        doc.Fields.Update()
        if doc.TablesOfContents.Count > 0:
            doc.TablesOfContents(1).Update()
        doc.Repaginate(); time.sleep(1)
        n = 0
        for p in doc.Paragraphs:
            try: sname = p.Style.NameLocal or ''
            except Exception: continue
            if ('TOC' in sname.upper()) or ('目录' in sname):
                n += 1
                lvl = None
                for ch in sname[::-1]:
                    if ch.isdigit(): lvl = int(ch); break
                if lvl is None: lvl = 2
                if lvl == 1:
                    size, bold, color, before, after, left, east = 11.0, True, '132238', 4.5, 1, 0, '微软雅黑'
                else:
                    size, bold, color, before, after, left, east = 9.4, False, '1F4E79', 1, 0, 16, '微软雅黑'
                rng = p.Range
                rng.Font.Name = 'Calibri'; rng.Font.NameFarEast = east; rng.Font.Size = size
                rng.Font.Bold = 1 if bold else 0; rng.Font.Color = rgb_int(color); rng.Font.Underline = 0
                try: rng.Hyperlinks.Item(1).Range.Font.Underline = 0
                except Exception: pass
                pf = p.Format; pf.LeftIndent = left; pf.FirstLineIndent = 0; pf.SpaceBefore = before; pf.SpaceAfter = after
                pf.LineSpacingRule = 0; pf.LineSpacing = 12.2
        print('toc paragraphs styled:', n)
        doc.Repaginate(); doc.Save(); print('saved docx')
        doc.ExportAsFixedFormat(PDF, 17, False, 0, 0, 1, 1, 0, True, True, 0, True, True, False)
        print('exported pdf', PDF)
    finally:
        if doc is not None:
            try: doc.Close(False)
            except Exception: pass
        try: word.Quit()
        except Exception: pass

if __name__ == '__main__':
    main()
