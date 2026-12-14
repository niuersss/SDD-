# -*- coding: utf-8 -*-
"""把目录（TOC）域结果里的西文字体统一为 Consolas。

Word 更新目录时会把标题样式的字体（中文楷体/仿宋）写进目录 run 的直接格式，
导致目录里的数字/英文变成楷体或仿宋。此脚本在 update_fields.ps1 之后运行。
用法：py -3.13 fix_toc_font.py 文档.docx [西文字体，默认 Consolas]
"""
import sys

import docx
from docx.oxml import OxmlElement
from docx.oxml.ns import qn


def main(path, font='Consolas'):
    d = docx.Document(path)
    count = 0
    for p in d.element.body.iter(qn('w:p')):
        pPr = p.find(qn('w:pPr'))
        pStyle = pPr.find(qn('w:pStyle')) if pPr is not None else None
        sid = (pStyle.get(qn('w:val')) or '') if pStyle is not None else ''
        if not sid.upper().startswith('TOC'):
            continue
        for r in p.iter(qn('w:r')):
            rPr = r.find(qn('w:rPr'))
            if rPr is None:
                rPr = OxmlElement('w:rPr')
                r.insert(0, rPr)
            rf = rPr.find(qn('w:rFonts'))
            if rf is None:
                rf = OxmlElement('w:rFonts')
                rPr.insert(0, rf)
            rf.set(qn('w:ascii'), font)
            rf.set(qn('w:hAnsi'), font)
            rf.set(qn('w:cs'), font)
            if rf.get(qn('w:hint')):
                rf.set(qn('w:hint'), 'default')
            count += 1
    d.save(path)
    print('TOC runs updated:', count)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else 'Consolas')
