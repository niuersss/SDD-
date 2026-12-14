"""
文档解析与 Token 瘦身预处理模块
支持 .docx / .pdf / .xlsx / .md / .txt，自动提取文本、表格与内嵌截图，
并剔除 PDD 标准模板中的固定说明废话，以大幅降低 DeepSeek API 的 Token 消耗。
"""
import io
import os
import re
import uuid
import zipfile
from pathlib import Path
from typing import Dict, List, Tuple

import openpyxl
from docx import Document
from docx.oxml.ns import qn
from pypdf import PdfReader

import comlock

# 常见 PDD/SOP 模板中的固定说明性废话（命中整段直接剔除，节省 Input Token）
BOILERPLATE_PATTERNS = [
    r"流程定义文档\s*\(PDD\)\s*描述了要在\s*RPA\s*中开发的业务流程信息.*",
    r"文档中包含自动化的业务流程、流程中使用的目标系统.*",
    r"注意[:：]\s*如果要使用现有的流程文档（SOP）.*",
    r"审查现有流程文件,\s*以确保它是最新的版本.*",
    r"现有的流程文档提供了自动化所需的相同程度的细节信息.*",
    r"与业务商定的作为准确描述的手动流程.*",
    r"简要描述本次需自动化流程覆盖的所有部门信息.*",
    r"部门职责主要分为[:：]流程建设、流程使用.*",
    r"业务范围主要是定义对应部门在整个流程中涉及的业务范围.*",
    r"流程在该部门流转时间，指该流程在指定部门.*",
    r"模块[:：]根据权限最小化原则.*",
    r"系统联系人[:：]用于后续协调测试环境.*",
    r"备注[:：]涉及系统/应用名称对应的使用要求.*",
    r"本节应包含对手动流程的详细说明.*",
    r"如果SOP已包含全部或部分流程信息.*",
    r"详细说明预期的业务异常/技术异常.*",
    r"执行过程中的重要业务节点可重点说明.*",
]


def clean_text_for_tokens(text: str, strip_boilerplate: bool = True) -> str:
    """清洗冗余空白行与模板废话，压缩输入体积。"""
    lines = [line.strip() for line in text.splitlines()]
    cleaned: List[str] = []
    for line in lines:
        if not line:
            continue
        if strip_boilerplate and any(re.match(p, line) for p in BOILERPLATE_PATTERNS):
            continue
        # 压缩连续多个空格或制表符
        line = re.sub(r"[ \t]{2,}", " ", line)
        cleaned.append(line)
    return "\n".join(cleaned)


def _extract_images_from_paragraph(paragraph, doc: Document, img_dir: Path, counter: List[int]) -> List[str]:
    """从 Word 段落中按顺序提取内嵌图片并保存，返回占位标记列表。"""
    tags: List[str] = []
    blips = paragraph._element.xpath(".//a:blip")
    for blip in blips:
        r_id = blip.get(qn("r:embed"))
        if not r_id or r_id not in doc.part.related_parts:
            continue
        part = doc.part.related_parts[r_id]
        ext = part.content_type.split("/")[-1].replace("jpeg", "jpg")
        if ext not in ("png", "jpg", "gif", "bmp", "webp"):
            ext = "png"
        counter[0] += 1
        filename = f"img_{counter[0]:02d}.{ext}"
        (img_dir / filename).write_bytes(part.blob)
        tags.append(f"[截图:{filename}]")
    return tags


class ParseError(RuntimeError):
    """上传文件无法解析，界面上给出可操作的中文提示。"""


_SIG_OLE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_SIG_ZIP = b"PK\x03\x04"
_SIG_PDF = b"%PDF-"
_SIG_RTF = b"{\\rtf"


def _tmp_path(img_dir: Path, suffix: str) -> Path:
    """每次解析用独立临时文件，避免多标签页/多次上传互相覆盖。"""
    img_dir = Path(img_dir)
    img_dir.mkdir(parents=True, exist_ok=True)
    # Word COM 不认相对路径，临时文件一律用绝对路径
    return (img_dir / ("_upload_%s%s" % (uuid.uuid4().hex[:10], suffix))).resolve()


def detect_kind(file_bytes: bytes, filename: str) -> str:
    """按文件头判断真实格式（扩展名经常骗人，例如 .doc 改名成 .docx）。"""
    if not file_bytes:
        raise ParseError("上传的文件是空的，请重新选择文件。")
    head = file_bytes[:8]
    if head.startswith(_SIG_OLE):
        # OLE2 复合文档：可能是老版 .doc / .xls / .ppt
        ext = Path(filename).suffix.lower()
        return {"xls": "xls", "ppt": "ppt"}.get(ext, "doc")
    if head.startswith(_SIG_ZIP):
        try:
            with zipfile.ZipFile(io.BytesIO(file_bytes)) as zf:
                names = set(zf.namelist())
        except zipfile.BadZipFile:
            raise ParseError("文件看起来是压缩包，但内容已损坏，无法读取。")
        if "word/document.xml" in names:
            return "docx"
        if "xl/workbook.xml" in names:
            return "xlsx"
        raise ParseError("这是一个 zip 压缩包，但不是有效的 Word / Excel 文档。")
    if head.startswith(_SIG_PDF):
        return "pdf"
    if file_bytes[:5].startswith(_SIG_RTF):
        return "rtf"
    text_head = file_bytes[:256].decode("utf-8", errors="ignore").lstrip().lower()
    if text_head.startswith(("<html", "<!doctype html", "{\\rtf")):
        return "text"
    return {"docx": "doc", "pdf": "pdf", "xlsx": "xlsx"}.get(
        Path(filename).suffix.lower(), "text"
    )


def _convert_with_word(file_bytes: bytes, img_dir: Path, src_ext: str) -> bytes:
    """旧版 .doc / .rtf 用本机 Word 转成 .docx 后继续走正常解析。"""
    src = _tmp_path(img_dir, src_ext)
    dst = _tmp_path(img_dir, ".docx")
    src.write_bytes(file_bytes)
    word = None
    try:
        import pythoncom
        import win32com.client as win32

        with comlock.LOCK:  # Word COM 串行化，避免多人并发时互相抢占
            pythoncom.CoInitialize()
            try:
                word = win32.DispatchEx("Word.Application")
                word.Visible = False
                word.DisplayAlerts = 0
                doc = word.Documents.Open(str(src), False, True, False)
                try:
                    doc.SaveAs2(str(dst), FileFormat=16)  # wdFormatDocumentDefault = .docx
                finally:
                    doc.Close(False)
            finally:
                pythoncom.CoUninitialize()
        return dst.read_bytes()
    except Exception as exc:
        raise ParseError(
            "检测到这是旧版 Word（%s）文件，自动转换为 .docx 失败：%s: %s。"
            "请用 Word 打开后「另存为」.docx 再上传。" % (src_ext, type(exc).__name__, exc)
        )
    finally:
        for p in (src, dst):
            try:
                if p.exists():
                    p.unlink()
            except OSError:
                pass
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass


def parse_docx(file_bytes: bytes, img_dir: Path) -> Tuple[str, List[str]]:
    """解析 .docx 文件，按文档阅读顺序提取段落、表格与图片。"""
    tmp_path = _tmp_path(img_dir, ".docx")
    tmp_path.write_bytes(file_bytes)
    try:
        try:
            doc = Document(str(tmp_path))
        except Exception as exc:
            raise ParseError(
                "Word 文档内容无法读取（%s）。文件可能已损坏或设置了打开密码，"
                "请用 Word 打开后另存为新的 .docx 再上传。" % type(exc).__name__
            )

        img_counter = [0]
        output_lines: List[str] = []

        # 按 body 子元素顺序遍历，保持段落与表格的相对位置
        for child in doc.element.body:
            tag = child.tag.split("}")[-1]
            if tag == "p":
                for p in doc.paragraphs:
                    if p._element is child:
                        text = p.text.strip()
                        img_tags = _extract_images_from_paragraph(p, doc, img_dir, img_counter)
                        if text:
                            output_lines.append(text)
                        if img_tags:
                            output_lines.append(" ".join(img_tags))
                        break
            elif tag == "tbl":
                for tbl in doc.tables:
                    if tbl._element is child:
                        for row in tbl.rows:
                            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
                            if any(cells):
                                output_lines.append(" | ".join(cells))
                        break
    finally:
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except OSError:
            pass

    saved_images = sorted(
        p.name for p in img_dir.iterdir() if p.is_file() and p.name.startswith("img_")
    )
    return "\n".join(output_lines), saved_images


def parse_pdf(file_bytes: bytes, img_dir: Path) -> Tuple[str, List[str]]:
    """解析 .pdf 文本内容。"""
    tmp_path = _tmp_path(img_dir, ".pdf")
    tmp_path.write_bytes(file_bytes)
    try:
        reader = PdfReader(str(tmp_path))
        pages = [page.extract_text() or "" for page in reader.pages]
    except Exception as exc:
        raise ParseError("PDF 内容无法读取（%s: %s），请确认文件未加密。" % (type(exc).__name__, exc))
    finally:
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except OSError:
            pass
    return "\n".join(pages), []


def parse_xlsx(file_bytes: bytes, img_dir: Path) -> Tuple[str, List[str]]:
    """解析 .xlsx 所有 Sheet 的非空行。"""
    tmp_path = _tmp_path(img_dir, ".xlsx")
    tmp_path.write_bytes(file_bytes)
    try:
        wb = openpyxl.load_workbook(str(tmp_path), data_only=True)
        lines: List[str] = []
        for sheet in wb.worksheets:
            lines.append(f"[Sheet: {sheet.title}]")
            for row in sheet.iter_rows(values_only=True):
                vals = [str(v).strip() for v in row if v is not None and str(v).strip()]
                if vals:
                    lines.append(" | ".join(vals))
    except Exception as exc:
        raise ParseError("Excel 内容无法读取（%s: %s）。" % (type(exc).__name__, exc))
    finally:
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except OSError:
            pass
    return "\n".join(lines), []


def parse_uploaded_file(
    filename: str,
    file_bytes: bytes,
    img_dir: Path,
    strip_boilerplate: bool = True,
) -> Dict[str, object]:
    """统一解析入口，返回清洗后文本、提取图片列表及统计信息。"""
    img_dir.mkdir(parents=True, exist_ok=True)
    # 清理旧图片
    for old in img_dir.glob("img_*"):
        old.unlink()

    kind = detect_kind(file_bytes, filename)
    if kind in ("doc", "rtf"):
        # 文件名虽然叫 .docx，内容其实是 Word 97-2003 / RTF：先用本机 Word 转成 docx
        converted = _convert_with_word(file_bytes, img_dir, ".doc" if kind == "doc" else ".rtf")
        raw_text, images = parse_docx(converted, img_dir)
    elif kind == "docx":
        raw_text, images = parse_docx(file_bytes, img_dir)
    elif kind == "pdf":
        raw_text, images = parse_pdf(file_bytes, img_dir)
    elif kind == "xlsx":
        raw_text, images = parse_xlsx(file_bytes, img_dir)
    elif kind in ("xls", "ppt"):
        raise ParseError(
            "上传的是旧版 Excel / PowerPoint 文件（%s），暂不支持解析，请另存为 .xlsx 后上传。" % kind
        )
    else:
        raw_text = file_bytes.decode("utf-8-sig", errors="ignore")
        images = []

    cleaned = clean_text_for_tokens(raw_text, strip_boilerplate=strip_boilerplate)
    return {
        "raw_chars": len(raw_text),
        "cleaned_chars": len(cleaned),
        "cleaned_text": cleaned,
        "images": images,
    }


def estimate_tokens(text: str) -> int:
    """粗略估算中英文混合文本的 Token 数（中文约 1.5~2 字/token，保守按 1 字≈0.8 token 估算）。"""
    if not text:
        return 0
    return int(len(text) * 0.8) + 50
