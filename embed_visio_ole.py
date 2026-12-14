# -*- coding: utf-8 -*-
"""
embed_visio_ole.py —— 把原生 .vsdx 作为 OLE 对象嵌入 docx（Word 里双击可进 Visio 编辑）

原理与 Word 16 自己产出的结构一致：
  word/embeddings/Microsoft_Visio_Drawing.vsdx   （package 关系）
  word/media/imageN.emf                          （预览图）
  正文 <w:object>/<o:OLEObject ProgID="Visio.Drawing.15" DrawAspect="Content">

用法（CLI）：
  py -3.13 embed_visio_ole.py in.docx out.docx 图.vsdx [width_pt]
        [--emf preview.emf] [--placeholder "[[DIAGRAM]]"]

在代码里调用：
  from embed_visio_ole import embed
  embed('out.docx', 'flow.vsdx', width_pt=487.2, placeholder='[[DIAGRAM_2_2]]',
        emf_path=None)   # emf_path 为空时自动用 Visio 导出

依赖：
  - 标准库即可（zipfile/re）
  - 生成预览 EMF 需要 Visio；若已有 .emf，则连 Visio 都不需要
"""
import argparse
import os
import random
import re
import shutil
import sys
import tempfile
import zipfile

OLE_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"
IMG_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
PROG_ID = "Visio.Drawing.15"


def _export_emf(vsdx_path, emf_path):
    """用 Visio COM 把 vsdx 第一页导出为 EMF 预览图

    先复制一份临时副本再打开：用户在 Visio 里开着源文件时也不会冲突。
    """
    import win32com.client as win32
    import shutil
    import tempfile

    tmpdir = tempfile.mkdtemp(prefix="visio_emf_")
    copy_path = os.path.join(tmpdir, "src.vsdx")
    shutil.copyfile(vsdx_path, copy_path)
    visio = win32.DispatchEx("Visio.Application")
    try:
        visio.Visible = False
        visio.AlertResponse = 7
        doc = visio.Documents.OpenEx(copy_path, 64)  # visOpenRO
        try:
            doc.Pages(1).Export(emf_path)
        finally:
            doc.Close()
    finally:
        try:
            visio.Quit()
        except Exception:
            pass
        shutil.rmtree(tmpdir, ignore_errors=True)


def _page_size(vsdx_path):
    z = zipfile.ZipFile(vsdx_path)
    xml = z.read("visio/pages/pages.xml").decode("utf-8", "ignore")
    pw = float(re.search(r"<Cell N=['\"]PageWidth['\"] V=['\"]([\d.]+)['\"]", xml).group(1))
    ph = float(re.search(r"<Cell N=['\"]PageHeight['\"] V=['\"]([\d.]+)['\"]", xml).group(1))
    z.close()
    return pw, ph


def _object_xml(width_pt, height_pt, rid_img, rid_ole, shape_id):
    dxa, dya = int(width_pt * 20), int(height_pt * 20)
    object_id = "_%d" % random.randint(1000000000, 2147483647)
    style = "width:%.2fpt;height:%.2fpt" % (width_pt, height_pt)
    return (
        '<w:object w:dxaOrig="%d" w:dyaOrig="%d">'
        '<v:shapetype id="_x0000_t75" coordsize="21600,21600" o:spt="75" o:preferrelative="t" '
        'path="m@4@5l@4@11@9@11@9@5xe" filled="f" stroked="f"><v:stroke joinstyle="miter"/>'
        '<v:formulas><v:f eqn="if lineDrawn pixelLineWidth 0"/><v:f eqn="sum @0 1 0"/>'
        '<v:f eqn="sum 0 0 @1"/><v:f eqn="prod @2 1 2"/><v:f eqn="prod @3 21600 pixelWidth"/>'
        '<v:f eqn="prod @3 21600 pixelHeight"/><v:f eqn="sum @0 0 1"/><v:f eqn="prod @6 1 2"/>'
        '<v:f eqn="prod @7 21600 pixelWidth"/><v:f eqn="sum @8 21600 0"/>'
        '<v:f eqn="prod @7 21600 pixelHeight"/><v:f eqn="sum @10 21600 0"/></v:formulas>'
        '<v:path o:extrusionok="f" gradientshapeok="t" o:connecttype="rect"/>'
        '<o:lock v:ext="edit" aspectratio="t"/></v:shapetype>'
        '<v:shape id="%s" type="#_x0000_t75" style="%s" o:ole="">'
        '<v:imagedata r:id="%s" o:title=""/></v:shape>'
        '<o:OLEObject Type="Embed" ProgID="%s" ShapeID="%s" '
        'DrawAspect="Content" ObjectID="%s" r:id="%s"/></w:object>'
    ) % (dxa, dya, shape_id, style, rid_img, PROG_ID, shape_id, object_id, rid_ole)


def embed(docx_path, vsdx_path, width_pt=487.2, placeholder="[[DIAGRAM]]", emf_path=None):
    """把 vsdx 作为 OLE 对象替换 docx 中的占位段落（原地修改文件）"""
    docx_path = os.path.abspath(docx_path)
    vsdx_path = os.path.abspath(vsdx_path)
    if not os.path.exists(vsdx_path):
        raise IOError("找不到 vsdx: %s" % vsdx_path)

    pw, ph = _page_size(vsdx_path)
    height_pt = width_pt * ph / pw

    tmpdir = tempfile.mkdtemp(prefix="embed_vsdx_")
    try:
        if not emf_path:
            emf_path = os.path.join(tmpdir, "preview.emf")
            _export_emf(vsdx_path, emf_path)
        emf_bytes = open(emf_path, "rb").read()
        if emf_bytes[:4] != b"\x01\x00\x00\x00":
            raise ValueError("不是有效 EMF: %s" % emf_path)

        zin = zipfile.ZipFile(docx_path)
        parts = {n: zin.read(n) for n in zin.namelist()}
        names = zin.namelist()
        zin.close()

        doc_xml = parts["word/document.xml"].decode("utf-8")
        rels_xml = parts["word/_rels/document.xml.rels"].decode("utf-8")
        ct_xml = parts["[Content_Types].xml"].decode("utf-8")

        # 占位段落定位
        pat = re.compile(r"<w:p\b[^>]*>(?:(?!</w:p>).)*?" + re.escape(placeholder) + r".*?</w:p>", re.S)
        m = pat.search(doc_xml)
        if not m:
            raise RuntimeError("未找到占位段落: %s" % placeholder)

        # rId / media / 嵌入件 命名去重
        used = {int(x) for x in re.findall(r'Id="rId(\d+)"', rels_xml)}
        next_id = max(used) + 1 if used else 1
        rid_img, rid_ole = "rId%d" % next_id, "rId%d" % (next_id + 1)
        media_idx = 1 + max([int(x) for x in re.findall(r"word/media/image(\d+)\.", " ".join(names))] or [0])

        emb_name = "Microsoft_Visio_Drawing.vsdx"
        k = 2
        while ("word/embeddings/" + emb_name) in parts:
            emb_name = "Microsoft_Visio_Drawing_%d.vsdx" % k
            k += 1
        emb_target = "embeddings/" + emb_name
        img_name = "image%d.emf" % media_idx
        img_target = "media/" + img_name

        existing_sid = [int(x) for x in re.findall(r'id="_x0000_i(\d+)"', doc_xml)]
        shape_id = "_x0000_i%d" % ((max(existing_sid) + 1) if existing_sid else 1025)

        obj_xml = _object_xml(width_pt, height_pt, rid_img, rid_ole, shape_id)

        # 保留原段落的 pPr，并居中对齐
        seg = m.group(0)
        head = re.match(r"<w:p\b[^>]*>(<w:pPr>.*?</w:pPr>)?", seg, re.S).group(0)
        if "<w:pPr>" in head:
            if "<w:jc " not in head:
                head = head.replace("<w:pPr>", '<w:pPr><w:jc w:val="center"/>', 1)
        else:
            head = head.replace(">", '><w:pPr><w:jc w:val="center"/></w:pPr>', 1)
        new_p = head + "<w:r>" + obj_xml + "</w:r></w:p>"
        doc_xml = doc_xml[:m.start()] + new_p + doc_xml[m.end():]

        add_rels = (
            '<Relationship Id="%s" Type="%s" Target="%s"/>'
            '<Relationship Id="%s" Type="%s" Target="%s"/>'
        ) % (rid_img, IMG_REL_TYPE, img_target, rid_ole, OLE_REL_TYPE, emb_target)
        rels_xml = rels_xml.replace("</Relationships>", add_rels + "</Relationships>")

        if 'Extension="emf"' not in ct_xml:
            ct_xml = ct_xml.replace("<Default ", '<Default Extension="emf" ContentType="image/x-emf"/><Default ', 1)
        if 'Extension="vsdx"' not in ct_xml:
            ct_xml = ct_xml.replace(
                "<Default ",
                '<Default Extension="vsdx" ContentType="application/vnd.ms-visio.drawing"/><Default ', 1)

        parts["word/document.xml"] = doc_xml.encode("utf-8")
        parts["word/_rels/document.xml.rels"] = rels_xml.encode("utf-8")
        parts["[Content_Types].xml"] = ct_xml.encode("utf-8")
        parts["word/" + emb_target] = open(vsdx_path, "rb").read()
        parts["word/" + img_target] = emf_bytes

        order = ["[Content_Types].xml"] + [n for n in names if n != "[Content_Types].xml"] + \
                ["word/" + emb_target, "word/" + img_target]
        tmp_out = docx_path + ".tmp"
        with zipfile.ZipFile(tmp_out, "w", zipfile.ZIP_DEFLATED) as zo:
            for n in order:
                if n in parts:
                    zo.writestr(n, parts[n])
        os.replace(tmp_out, docx_path)
        return {"width_pt": width_pt, "height_pt": height_pt, "embedding": emb_name}
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("out")
    ap.add_argument("vsdx")
    ap.add_argument("width_pt", nargs="?", type=float, default=487.2)
    ap.add_argument("--emf", default=None)
    ap.add_argument("--placeholder", default="[[DIAGRAM_PLACEHOLDER]]")
    a = ap.parse_args()

    shutil.copyfile(a.src, a.out)
    info = embed(a.out, a.vsdx, a.width_pt, a.placeholder, a.emf)
    print("[done] %s  显示尺寸 %.1fx%.1f pt  嵌入件 %s" % (a.out, info["width_pt"], info["height_pt"], info["embedding"]))


if __name__ == "__main__":
    main()
