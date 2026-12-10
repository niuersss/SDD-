"""
文档解析与 Token 瘦身预处理模块
支持 .docx / .pdf / .xlsx / .md / .txt，自动提取文本、表格与内嵌截图，
并剔除 PDD 标准模板中的固定说明废话，以大幅降低 DeepSeek API 的 Token 消耗。
"""
import os
import re
from pathlib import Path
from typing import Dict, List, Tuple

import openpyxl
from docx import Document
from docx.oxml.ns import qn
from pypdf import PdfReader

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


def parse_docx(file_bytes: bytes, img_dir: Path) -> Tuple[str, List[str]]:
    """解析 .docx 文件，按文档阅读顺序提取段落、表格与图片。"""
    tmp_path = img_dir / "_upload_tmp.docx"
    tmp_path.write_bytes(file_bytes)
    doc = Document(str(tmp_path))

    img_counter = [0]
    output_lines: List[str] = []

    # 按 body 子元素顺序遍历，保持段落与表格的相对位置
    for child in doc.element.body:
        tag = child.tag.split("}")[-1]
        if tag == "p":
            # 匹配对应的 Paragraph 对象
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

    if tmp_path.exists():
        tmp_path.unlink()

    saved_images = sorted(
        p.name for p in img_dir.iterdir() if p.is_file() and p.name.startswith("img_")
    )
    return "\n".join(output_lines), saved_images


def parse_pdf(file_bytes: bytes, img_dir: Path) -> Tuple[str, List[str]]:
    """解析 .pdf 文本内容。"""
    tmp_path = img_dir / "_upload_tmp.pdf"
    tmp_path.write_bytes(file_bytes)
    reader = PdfReader(str(tmp_path))
    pages = [page.extract_text() or "" for page in reader.pages]
    if tmp_path.exists():
        tmp_path.unlink()
    return "\n".join(pages), []


def parse_xlsx(file_bytes: bytes, img_dir: Path) -> Tuple[str, List[str]]:
    """解析 .xlsx 所有 Sheet 的非空行。"""
    tmp_path = img_dir / "_upload_tmp.xlsx"
    tmp_path.write_bytes(file_bytes)
    wb = openpyxl.load_workbook(str(tmp_path), data_only=True)
    lines: List[str] = []
    for sheet in wb.worksheets:
        lines.append(f"[Sheet: {sheet.title}]")
        for row in sheet.iter_rows(values_only=True):
            vals = [str(v).strip() for v in row if v is not None and str(v).strip()]
            if vals:
                lines.append(" | ".join(vals))
    if tmp_path.exists():
        tmp_path.unlink()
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

    ext = Path(filename).suffix.lower()
    if ext == ".docx":
        raw_text, images = parse_docx(file_bytes, img_dir)
    elif ext == ".pdf":
        raw_text, images = parse_pdf(file_bytes, img_dir)
    elif ext == ".xlsx":
        raw_text, images = parse_xlsx(file_bytes, img_dir)
    else:
        raw_text = file_bytes.decode("utf-8", errors="ignore")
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
