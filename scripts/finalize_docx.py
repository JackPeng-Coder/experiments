# -*- coding: utf-8 -*-
"""用 Word COM 更新目录/域、规范目录样式，并导出 PDF。"""
import os, sys, time, traceback
import win32com.client as win32

DOCX = os.path.abspath('高中理化生实验复习全书.docx')
PDF = os.path.abspath('高中理化生实验复习全书.pdf')

def rgb_int(hexstr):
    h = hexstr.lstrip('#')
    r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
    return r + (g << 8) + (b << 16)

def main():
    word = win32.DispatchEx('Word.Application')
    word.Visible = False
    word.DisplayAlerts = 0
    word.ScreenUpdating = False
    doc = None
    try:
        doc = word.Documents.Open(DOCX, ConfirmConversions=False, ReadOnly=False, AddToRecentFiles=False)
        print('opened; paragraphs', doc.Paragraphs.Count, 'tables', doc.Tables.Count, 'tocs', doc.TablesOfContents.Count)
        # 更新所有域和目录
        doc.Fields.Update()
        if doc.TablesOfContents.Count > 0:
            toc = doc.TablesOfContents(1)
            toc.Update()
        doc.Repaginate()
        time.sleep(1)
        # 再更新一次，保证页码稳定
        doc.Fields.Update()
        if doc.TablesOfContents.Count > 0:
            doc.TablesOfContents(1).Update()
        doc.Repaginate()
        time.sleep(1)
        # 目录样式
        toc_count = 0
        for p in doc.Paragraphs:
            try:
                sname = p.Style.NameLocal or ''
            except Exception:
                continue
            if ('TOC' in sname.upper()) or ('目录' in sname):
                toc_count += 1
                # 级别：看样式名中的数字，否则按大纲级别
                lvl = None
                for ch in sname[::-1]:
                    if ch.isdigit():
                        lvl = int(ch); break
                if lvl is None:
                    lvl = 3
                if lvl == 1:
                    size, bold, color, before, after, left = 10.8, True, '132238', 6, 1.5, 0
                    east = '微软雅黑'
                elif lvl == 2:
                    size, bold, color, before, after, left = 9.6, True, '1F4E79', 3.5, 0.5, 12
                    east = '微软雅黑'
                else:
                    size, bold, color, before, after, left = 8.8, False, '334155', 0, 0, 30
                    east = '宋体'
                rng = p.Range
                rng.Font.Name = 'Calibri'
                rng.Font.NameFarEast = east
                rng.Font.Size = size
                rng.Font.Bold = 1 if bold else 0
                rng.Font.Color = rgb_int(color)
                rng.Font.Underline = 0
                # 去掉超链接字符样式带来的蓝色下划线
                try:
                    rng.Hyperlinks.Item(1).Range.Font.Underline = 0
                except Exception:
                    pass
                pf = p.Format
                pf.LeftIndent = left
                pf.FirstLineIndent = 0
                pf.SpaceBefore = before
                pf.SpaceAfter = after
                pf.LineSpacingRule = 0
                pf.LineSpacing = 11.5 if lvl == 3 else 13.5
        print('toc paragraphs styled:', toc_count)
        doc.Repaginate()
        # 保存
        doc.Save()
        print('saved docx')
        # 导出 PDF
        doc.ExportAsFixedFormat(PDF, 17, False, 0, 0, 1, 1, 0, True, True, 0, True, True, False)
        print('exported pdf', PDF)
    finally:
        if doc is not None:
            try:
                doc.Close(False)
            except Exception:
                pass
        try:
            word.Quit()
        except Exception:
            pass

if __name__ == '__main__':
    main()
