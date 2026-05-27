"""Word 文档解析服务。

负责把 `.docx` 中的段落、表格、图片、公式和目录按原始顺序抽取为结构化元素。
这些元素是后续“结构识别、人工复核、自动排版”的统一输入。
"""
import json
import re
import uuid
from pathlib import Path
from typing import Any, Dict, Iterator, List, Optional, Union

from docx import Document
from docx.document import Document as DocxDocument
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.table import Table
from docx.text.paragraph import Paragraph


MATH_XPATH = ".//*[local-name()='oMath' or local-name()='oMathPara']"


def parse_docx(file_path: str, media_dir: Optional[str] = None) -> Dict[str, Any]:
    """解析 Word 文件，并返回按文档顺序排列的段落/表格/图片/公式元素。"""
    doc = Document(file_path)
    paragraphs = []
    elements = []
    tables = []
    figures = []
    word_count = 0
    element_index = 0
    in_toc = False

    # 解析模块的核心原则：保留 Word 中的原始顺序。
    # 后续排版不是简单按“段落列表”输出，而是要让表格、图片、公式仍回到原本出现的位置。
    for block in _iter_block_items(doc):
        # python-docx 默认会分开访问段落和表格；这里按 body XML 顺序迭代，保证导出时顺序不乱。
        if isinstance(block, Paragraph):
            toc_paragraph = _is_toc_paragraph(block, in_toc)
            if toc_paragraph:
                text = block.text.strip()
                if text:
                    toc_item = _parse_paragraph(block, element_index, text, include_xml=True)
                    elements.append(
                        {
                            "index": element_index,
                            "text": json.dumps(
                                {
                                    "text": toc_item["text"],
                                    "paragraph_xml": toc_item.get("paragraph_xml", ""),
                                },
                                ensure_ascii=False,
                            ),
                            "element_type": "toc",
                            "source": "parser",
                            "confidence": 1.0,
                        }
                    )
                    element_index += 1
                in_toc = True
                continue
            if in_toc:
                in_toc = False
            for item in _parse_paragraph_with_images(block, doc, media_dir, element_index):
                if item.get("element_type") == "figure":
                    image = item["image"]
                    figures.append(image)
                    elements.append(
                        {
                            "index": item["index"],
                            "text": json.dumps(image, ensure_ascii=False),
                            "element_type": "figure",
                            "source": "parser",
                            "confidence": 1.0,
                        }
                    )
                else:
                    para_item = item["paragraph"]
                    word_count += len(para_item["text"])
                    if item.get("element_type") == "formula":
                        elements.append(
                            {
                                "index": item["index"],
                                "text": json.dumps(
                                    {
                                        "type": "omml",
                                        "text": para_item["text"],
                                        "paragraph_xml": para_item.get("paragraph_xml", ""),
                                    },
                                    ensure_ascii=False,
                                ),
                                "element_type": "formula",
                                "source": "parser",
                                "confidence": 1.0,
                            }
                        )
                    else:
                        paragraphs.append(para_item)
                        elements.append(para_item)
                element_index = item["index"] + 1
        elif isinstance(block, Table):
            table_item = _parse_table(block, element_index)
            tables.append(table_item)
            elements.append(
                {
                    "index": element_index,
                    "text": json.dumps(table_item, ensure_ascii=False),
                    "element_type": "table",
                    "source": "parser",
                    "confidence": 1.0,
                }
            )
            element_index += 1

    return {
        "paragraphs": paragraphs,
        "tables": tables,
        "figures": figures,
        "elements": elements,
        "word_count": word_count,
        "paragraph_count": len(paragraphs),
    }


def _iter_block_items(parent: DocxDocument) -> Iterator[Union[Paragraph, Table]]:
    """按 Word 正文中的真实顺序迭代段落和表格。"""
    body = parent.element.body
    for child in body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, parent)
        elif child.tag == qn("w:tbl"):
            yield Table(child, parent)


def _parse_paragraph_with_images(
    para: Paragraph,
    doc: DocxDocument,
    media_dir: Optional[str],
    start_index: int,
) -> List[Dict[str, Any]]:
    """
    按 run 顺序返回段落文本和段落内嵌图片。

    Word 常把浮动图片锚定在附近段落里；如果统一先输出图片再输出文字，
    导出文档时图文顺序会错位，所以这里尽量保留 python-docx 能看到的行内顺序。
    """
    items: List[Dict[str, Any]] = []
    text_buffer: List[str] = []
    element_index = start_index

    if _paragraph_has_math(para):
        text = _extract_paragraph_math_text(para) or para.text.strip() or "[公式]"
        items.append(
            {
                "index": element_index,
                "element_type": "formula",
                "paragraph": _parse_paragraph(para, element_index, text, include_xml=True),
            }
        )
        return items

    def flush_text() -> None:
        nonlocal element_index, text_buffer
        text = "".join(text_buffer).strip()
        text_buffer = []
        if not text:
            return
        items.append(
            {
                "index": element_index,
                "element_type": "paragraph",
                "paragraph": _parse_paragraph(para, element_index, text),
            }
        )
        element_index += 1

    for run in para.runs:
        blips = run._r.xpath(".//a:blip")
        if not blips:
            text_buffer.append(run.text)
            continue

        if run.text:
            text_buffer.append(run.text)
        flush_text()
        for image in _extract_images_from_blips(blips, para, doc, media_dir, element_index):
            items.append({"index": element_index, "element_type": "figure", "image": image})
            element_index += 1

    flush_text()
    return items


def _parse_paragraph(para: Paragraph, index: int, text: str, include_xml: bool = False) -> Dict[str, Any]:
    """抽取段落文本、样式、字体、对齐和数学公式等基础特征。"""
    style_name = para.style.name if para.style else "Normal"
    font_size = None
    is_bold = False
    is_italic = False
    alignment = _alignment_name(para.alignment)

    for run in para.runs:
        if run.font.size:
            font_size = run.font.size.pt
        if run.font.bold:
            is_bold = True
        if run.font.italic:
            is_italic = True

    result = {
        "index": index,
        "text": text,
        "style_name": style_name,
        "font_size": font_size,
        "is_bold": is_bold,
        "is_italic": is_italic,
        "alignment": alignment,
        "char_count": len(text),
    }
    if include_xml:
        result["paragraph_xml"] = para._p.xml
    return result


def _is_toc_paragraph(para: Paragraph, in_toc: bool = False) -> bool:
    text = para.text.strip()
    style_name = (para.style.name if para.style else "").lower()
    xml = para._p.xml
    if text == "\u76ee\u5f55":
        return True
    if "toc" in style_name or "\u76ee\u5f55" in style_name:
        return True
    if "TOC" in xml or r"TOC \o" in xml:
        return True
    if in_toc and _looks_like_toc_entry(text):
        return True
    return False


def _looks_like_toc_entry(text: str) -> bool:
    if not text or len(text) > 160:
        return False
    return bool(
        re.search(r"(\.{2,}|\u2026{1,}|\t)\s*[ivxlcdmIVXLCDM0-9]+\s*$", text)
        or re.match(r"^(\u6458\u8981|Abstract|\u7eea\u8bba|\u7ed3\u8bba|\u53c2\u8003\u6587\u732e|"
                    r"\u81f4\u8c22|\u7b2c\s*[\u4e00-\u9fff0-9]+\s*\u7ae0|"
                    r"\d+(?:\.\d+){0,3}\s+).+\s+[ivxlcdmIVXLCDM0-9]+$", text)
    )


def _paragraph_has_math(para: Paragraph) -> bool:
    return bool(para._p.xpath(MATH_XPATH))


def _extract_paragraph_math_text(para: Paragraph) -> str:
    texts = []
    for node in para._p.xpath(".//*[local-name()='t']"):
        if node.text:
            texts.append(node.text)
    return "".join(texts).strip()


def _alignment_name(alignment) -> Optional[str]:
    if alignment == WD_ALIGN_PARAGRAPH.CENTER:
        return "CENTER"
    if alignment == WD_ALIGN_PARAGRAPH.RIGHT:
        return "RIGHT"
    if alignment == WD_ALIGN_PARAGRAPH.JUSTIFY:
        return "JUSTIFY"
    if alignment == WD_ALIGN_PARAGRAPH.LEFT:
        return "LEFT"
    return None


def _parse_table(table: Table, index: int) -> Dict[str, Any]:
    """把 Word 表格转换为 JSON 载荷，尽量保留单元格段落和公式信息。"""
    data = []
    cell_paragraphs = []
    has_formula_cells = False
    for row in table.rows:
        data_row = []
        paragraph_row = []
        for cell in row.cells:
            data_row.append(cell.text.strip())
            paragraphs = []
            cell_has_math = False
            for paragraph in cell.paragraphs:
                paragraph_has_math = _paragraph_has_math(paragraph)
                cell_has_math = cell_has_math or paragraph_has_math
                text = (
                    _extract_paragraph_math_text(paragraph)
                    if paragraph_has_math
                    else paragraph.text.strip()
                )
                if text or paragraph_has_math:
                    paragraphs.append(
                        {
                            "text": text,
                            "paragraph_xml": paragraph._p.xml,
                            "has_math": paragraph_has_math,
                        }
                    )
            if cell_has_math:
                has_formula_cells = True
                paragraph_row.append(paragraphs)
            else:
                paragraph_row.append(None)
        data.append(data_row)
        cell_paragraphs.append(paragraph_row)
    result = {
        "index": index,
        "rows": len(data),
        "cols": max((len(row) for row in data), default=0),
        "data": data,
    }
    if has_formula_cells:
        result["cell_paragraphs"] = cell_paragraphs
    return result


def _extract_images_from_paragraph(
    para: Paragraph,
    doc: DocxDocument,
    media_dir: Optional[str],
    index: int,
) -> List[Dict[str, Any]]:
    blips = para._p.xpath(".//a:blip")
    return _extract_images_from_blips(blips, para, doc, media_dir, index)


def _extract_images_from_blips(
    blips: List[Any],
    para: Paragraph,
    doc: DocxDocument,
    media_dir: Optional[str],
    index: int,
) -> List[Dict[str, Any]]:
    images = []
    if not blips:
        return images

    target_dir = Path(media_dir) if media_dir else None
    if target_dir:
        target_dir.mkdir(parents=True, exist_ok=True)

    for blip in blips:
        rel_id = blip.get(qn("r:embed")) or blip.get(qn("r:link"))
        if not rel_id or rel_id not in doc.part.related_parts:
            continue
        part = doc.part.related_parts[rel_id]
        ext = Path(part.partname).suffix or ".png"
        image_id = str(uuid.uuid4())
        filename = f"{image_id}{ext}"
        saved_path = ""
        if target_dir:
            saved_path = str(target_dir / filename)
            with open(saved_path, "wb") as f:
                f.write(part.blob)

        images.append(
            {
                "index": index,
                "image_id": image_id,
                "filename": filename,
                "path": saved_path,
                "original_partname": str(part.partname),
                "alt_text": para.text.strip(),
            }
        )
    return images


def heuristic_classify(paragraphs: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """
    使用确定性规则给段落打初始结构标签。

    它既是无大模型配置时的兜底方案，也是本地模型和大模型判断时的上下文特征。
    """
    results = []
    # 规则优先识别高确定性结构，例如摘要、关键词、图表题、参考文献和多级标题。
    # 低确定性的普通段落会交给本地模型/大模型继续判断。
    for p in paragraphs:
        text = p["text"].strip()
        normalized = re.sub(r"\s+", " ", text)
        style = (p.get("style_name") or "").lower()
        font_size = p.get("font_size") or 12
        is_bold = bool(p.get("is_bold"))
        label = "paragraph"

        if _looks_like_chapter_heading(normalized):
            label = "heading1"
        elif _looks_like_abstract(normalized):
            label = "abstract"
        elif _looks_like_keywords(normalized):
            label = "keywords"
        elif _looks_like_reference_heading(normalized) or _looks_like_reference(normalized):
            label = "reference"
        elif _looks_like_figure_caption(normalized):
            label = "figure_caption"
        elif _looks_like_table_caption(normalized):
            label = "table_caption"
        elif "heading 1" in style or "标题 1" in style or "heading1" in style:
            label = "heading1"
        elif "heading 2" in style or "标题 2" in style or "heading2" in style:
            label = "heading2"
        elif "heading 3" in style or "标题 3" in style or "heading3" in style:
            label = "heading3"
        elif "heading 4" in style or "标题 4" in style or "heading4" in style:
            label = "heading4"
        elif "title" in style or style in ("标题", "题名"):
            label = "title"
        elif _looks_like_heading(normalized):
            label = _heading_level(normalized)
        elif font_size >= 16 and is_bold and len(normalized) < 80:
            label = "title"
        elif font_size >= 14 and is_bold and len(normalized) < 100:
            label = "heading1"
        elif font_size >= 13 and is_bold and len(normalized) < 100:
            label = "heading2"
        elif font_size >= 12 and is_bold and len(normalized) < 80:
            label = "heading3"
        elif _looks_like_list_item(normalized):
            label = "list_item"

        results.append({**p, "heuristic_label": label})

    return results


def _looks_like_abstract(text: str) -> bool:
    return bool(re.match(r"^(摘要|摘\s*要|Abstract|ABSTRACT)\b|^(摘要|摘\s*要)[:：]", text))


def _looks_like_keywords(text: str) -> bool:
    return bool(re.match(r"^(关键词|关键字|Key words|Keywords|KEY WORDS)\b|^(关键词|关键字)[:：]", text))


def _looks_like_reference_heading(text: str) -> bool:
    return text in {"参考文献", "References", "REFERENCES"} or text.startswith(("参考文献", "References", "REFERENCES"))


def _looks_like_reference(text: str) -> bool:
    return bool(re.match(r"^\s*\[[0-9]+\]\s*.+", text)) and len(text) > 5


def _looks_like_figure_caption(text: str) -> bool:
    return len(text) < 120 and bool(re.match(r"^(图|Fig\.|Figure)\s*[0-9一二三四五六七八九十IVXivx.-]*", text))


def _looks_like_table_caption(text: str) -> bool:
    return len(text) < 120 and bool(re.match(r"^(表|Table|TABLE)\s*[0-9一二三四五六七八九十IVXivx.-]*", text))


def _looks_like_chapter_heading(text: str) -> bool:
    return len(text) < 80 and bool(re.match(r"^第\s*[0-9一二三四五六七八九十]+\s*[章节章]\s+", text))


def _looks_like_heading(text: str) -> bool:
    if len(text) > 100 or len(text) < 2:
        return False
    chinese_prefixes = ("一、", "二、", "三、", "四、", "五、", "六、", "七、", "八、", "九、", "十、")
    bracket_prefixes = ("（一）", "（二）", "（三）", "（四）", "（五）", "(一)", "(二)", "(三)", "(四)", "(五)")
    if text.startswith(chinese_prefixes + bracket_prefixes):
        return True
    return bool(re.match(r"^\d+(?:\.\d+){0,3}\s+.+", text))


def _heading_level(text: str) -> str:
    if text.startswith(("一、", "二、", "三、", "四、", "五、", "六、", "七、", "八、", "九、", "十、")):
        return "heading1"
    if text.startswith(("（一）", "（二）", "（三）", "（四）", "（五）", "(一)", "(二)", "(三)", "(四)", "(五)")):
        return "heading2"
    if re.match(r"^\d+\.\d+\.\d+\s+", text):
        return "heading3"
    if re.match(r"^\d+\.\d+\s+", text):
        return "heading2"
    return "heading3"

def _looks_like_abstract(text: str) -> bool:
    return bool(re.match(r"^(\u6458\s*\u8981|Abstract|ABSTRACT)\b|^(\u6458\s*\u8981)[:\uff1a]", text))


def _looks_like_keywords(text: str) -> bool:
    return bool(re.match(r"^(\u5173\u952e\u8bcd|\u5173\u952e\u5b57|Key words|Keywords|KEY WORDS)\b|^(\u5173\u952e\u8bcd|\u5173\u952e\u5b57)[:\uff1a]", text))


def _looks_like_reference_heading(text: str) -> bool:
    return text in {"\u53c2\u8003\u6587\u732e", "References", "REFERENCES"} or text.startswith(("\u53c2\u8003\u6587\u732e", "References", "REFERENCES"))


def _looks_like_figure_caption(text: str) -> bool:
    return len(text) < 120 and bool(re.match(r"^(\u56fe|Fig\.|Figure)\s*[0-9\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341IVXivx.-]*", text))


def _looks_like_table_caption(text: str) -> bool:
    return len(text) < 120 and bool(re.match(r"^(\u8868|Table|TABLE)\s*[0-9\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341IVXivx.-]*", text))


def _looks_like_chapter_heading(text: str) -> bool:
    return len(text) < 80 and bool(re.match(r"^\u7b2c\s*[0-9\u4e00\u4e8c\u4e09\u56db\u4e94\u516d\u4e03\u516b\u4e5d\u5341]+\s*[\u7ae0\u8282]\s*", text))


def _looks_like_list_item(text: str) -> bool:
    return bool(re.match(r"^([-•·]|[0-9]+[)）])\s*", text))
