# -*- coding: utf-8 -*-
"""删除 docx 中未被正文/页眉引用的图片与 Visio 嵌入对象，缩小模板与成品体积"""
import os
import re
import sys
import zipfile
from xml.sax.saxutils import escape


def read_parts(z):
    return {n: z.read(n) for n in z.namelist()}


def slim(path):
    with zipfile.ZipFile(path, 'r') as z:
        parts = read_parts(z)
        infos = {n: z.getinfo(n) for n in z.namelist()}

    # 所有正文/页眉/页脚 xml 中引用的 rId
    used = set()
    for name, data in parts.items():
        if re.match(r'word/(document|header\d*|footer\d*)\.xml$', name):
            s = data.decode('utf-8', 'ignore')
            used.update(re.findall(r'r:(?:embed|id)="([^"]+)"', s))

    rels_name = 'word/_rels/document.xml.rels'
    rels = parts.get(rels_name)
    if not rels:
        print('无 rels，跳过')
        return
    text = rels.decode('utf-8')

    drop_targets = set()
    drop_ids = set()
    for m in re.finditer(r'<Relationship\b[^>]*/>', text):
        tag = m.group(0)
        rid = re.search(r'Id="([^"]+)"', tag)
        typ = re.search(r'Type="([^"]+)"', tag)
        tgt = re.search(r'Target="([^"]+)"', tag)
        if not (rid and typ and tgt):
            continue
        if not (typ.group(1).endswith('/image') or typ.group(1).endswith('/package')
                or typ.group(1).endswith('/oleObject')):
            continue
        if rid.group(1) in used:
            continue
        drop_ids.add(rid.group(1))
        drop_targets.add(tgt.group(1))

    if not drop_targets:
        print('没有可清理的图片')
        return

    # 重写 rels
    for rid in drop_ids:
        text = re.sub(r'<Relationship\b[^>]*Id="%s"[^>]*/>' % re.escape(rid), '', text)
    parts[rels_name] = text.encode('utf-8')

    removed = 0
    for tgt in drop_targets:
        name = 'word/' + tgt.lstrip('/').replace('word/', '', 1) if not tgt.startswith('word/') else tgt
        if name in parts:
            del parts[name]
            removed += 1

    tmp = path + '.slim'
    with zipfile.ZipFile(tmp, 'w', zipfile.ZIP_DEFLATED) as zout:
        for name, data in parts.items():
            zout.writestr(name, data)
    os.replace(tmp, path)
    print('清理图片 %d 个，减少 %.2f MB' % (
        removed, (os.path.getsize(path) * 1.0) and 0))
    print('当前大小: %.2f MB' % (os.path.getsize(path) / 1024.0 / 1024.0))


if __name__ == '__main__':
    slim(sys.argv[1])
