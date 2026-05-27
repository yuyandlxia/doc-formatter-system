"""模板规则解析服务。

支持两类模板来源：上传 `.docx` 模板，或输入文字版排版要求。
解析结果会转换成 formatter.py 可直接使用的页面和样式规则。
"""
import copy
import re
from typing import Any, Dict, Optional

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn


ELEMENT_TYPES = [
    "paragraph",
    "heading1",
    "heading2",
    "heading3",
    "heading4",
    "title",
    "abstract",
    "keywords",
    "reference",
    "list_item",
    "table",
    "figure",
    "figure_caption",
    "table_caption",
    "formula",
    "author",
    "affiliation",
    "unknown",
]

STYLE_NAME_HINTS = {
    "Heading 1": "heading1",
    "Heading 2": "heading2",
    "Heading 3": "heading3",
    "Heading 4": "heading4",
    "标题 1": "heading1",
    "标题 2": "heading2",
    "标题 3": "heading3",
    "标题 4": "heading4",
    "Title": "title",
    "标题": "title",
    "Abstract": "abstract",
    "摘要": "abstract",
    "Caption": "figure_caption",
    "图注": "figure_caption",
    "图名": "figure_caption",
    "表注": "table_caption",
    "表名": "table_caption",
    "Bibliography": "reference",
    "参考文献 正文": "reference",
}

FONT_SIZE_MAP = {
    "初号": 42.0,
    "小初": 36.0,
    "一号": 26.0,
    "小一": 24.0,
    "二号": 22.0,
    "小二": 18.0,
    "三号": 16.0,
    "小三": 15.0,
    "四号": 14.0,
    "小四": 12.0,
    "五号": 10.5,
    "小五": 9.0,
    "六号": 7.5,
    "小六": 6.5,
    "七号": 5.5,
    "八号": 5.0,
}

ALIGN_MAP = {
    WD_ALIGN_PARAGRAPH.CENTER: "center",
    WD_ALIGN_PARAGRAPH.LEFT: "left",
    WD_ALIGN_PARAGRAPH.RIGHT: "right",
    WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
    None: "left",
}


def extract_style_from_docx(file_path: str) -> Dict[str, Any]:
    """从 Word 模板中抽取页面设置和段落样式规则。"""
    doc = Document(file_path)
    raw_styles: Dict[str, Dict[str, Any]] = {}
    result_styles: Dict[str, Dict[str, Any]] = {}

    # 页面设置先从 Word 节属性读取；如果模板没有明确设置，则使用常见 A4 默认值。
    page_cfg = {"top": 2.54, "bottom": 2.54, "left": 3.17, "right": 3.17, "paper_size": "A4"}
    if doc.sections:
        section = doc.sections[0]
        page_cfg = {
            "top": round(section.top_margin.cm, 3),
            "bottom": round(section.bottom_margin.cm, 3),
            "left": round(section.left_margin.cm, 3),
            "right": round(section.right_margin.cm, 3),
            "width": round(section.page_width.cm, 3),
            "height": round(section.page_height.cm, 3),
        }
        if abs(section.page_width.cm - 21.0) < 0.2 and abs(section.page_height.cm - 29.7) < 0.2:
            page_cfg["paper_size"] = "A4"

    # 第一轮读取 Word 样式库，依靠样式名识别“标题 1、摘要、图注、参考文献”等结构。
    for style in doc.styles:
        if style.type not in (WD_STYLE_TYPE.PARAGRAPH, WD_STYLE_TYPE.CHARACTER):
            continue
        raw_styles[style.name] = _extract_style_cfg(style)
        elem_type = STYLE_NAME_HINTS.get(style.name)
        if elem_type and elem_type not in result_styles:
            result_styles[elem_type] = raw_styles[style.name]

    # 第二轮读取模板正文示例，补充样式库中无法直接体现的字号、缩进、对齐等实际排版特征。
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            continue
        elem_type = _infer_template_element_type(para)
        if not elem_type:
            continue
        cfg = _extract_para_cfg(para)
        base = result_styles.get(elem_type, {})
        merged = {**base, **{k: v for k, v in cfg.items() if v is not None}}
        result_styles[elem_type] = merged

    _apply_thesis_template_fallbacks(result_styles, raw_styles)

    default = result_styles.get("paragraph", _default_paragraph_cfg())
    for etype in ELEMENT_TYPES:
        result_styles.setdefault(etype, dict(default))

    return {
        "name": "自定义模板",
        "page": page_cfg,
        "styles": result_styles,
        "raw_styles": raw_styles,
    }


def extract_style_from_text(requirements: str) -> Dict[str, Any]:
    """从自然语言排版要求中解析模板规则，用于快速创建自定义模板。"""
    text = _normalize_text(requirements)
    if len(text) < 10:
        raise ValueError("文字排版要求过短，无法解析")

    template = {
        "name": "文字规则模板",
        "page": {"top": 2.54, "bottom": 2.54, "left": 3.17, "right": 3.17, "paper_size": "A4"},
        "styles": {etype: copy.deepcopy(_default_paragraph_cfg()) for etype in ELEMENT_TYPES},
        "metadata": {"source_type": "text_rules", "raw_text": requirements, "features": {}},
    }

    # 文字规则解析按功能拆分：页面 -> 正文 -> 标题 -> 图表/公式/参考文献 -> 页码。
    # 每个子解析器只覆盖自己负责的模板字段，最后统一补齐默认样式。
    _parse_page_rules(text, template)
    _parse_body_rules(text, template)
    _parse_heading_rules(text, template)
    _parse_title_rules(text, template)
    _parse_caption_rules(text, template)
    _parse_formula_rules(text, template)
    _parse_reference_rules(text, template)
    _parse_page_number_rules(text, template)
    _normalize_style_defaults(template["styles"])
    return template


def _extract_style_cfg(style) -> Dict[str, Any]:
    font_cn, font_en = _extract_style_font_names(style)
    cfg: Dict[str, Any] = {
        "font": font_cn,
        "font_en": font_en,
        "size": _pt_or_none(style.font.size) or 12.0,
        "bold": bool(style.font.bold) if style.font.bold is not None else False,
        "italic": bool(style.font.italic) if style.font.italic is not None else False,
        "color": _extract_color(style),
    }
    try:
        pf = style.paragraph_format
        cfg.update(_extract_paragraph_format_cfg(pf))
    except Exception:
        cfg.update({"align": "left", "space_before": 0, "space_after": 0})
    return cfg


def _extract_para_cfg(para) -> Dict[str, Any]:
    cfg: Dict[str, Any] = {}
    try:
        cfg.update(_extract_paragraph_format_cfg(para.paragraph_format))
    except Exception:
        pass

    for run in para.runs:
        if not run.text.strip():
            continue
        try:
            if run.font.size:
                cfg["size"] = round(run.font.size.pt, 2)
            if run.font.bold is not None:
                cfg["bold"] = bool(run.font.bold)
            if run.font.italic is not None:
                cfg["italic"] = bool(run.font.italic)
            r_pr = run._r.find(qn("w:rPr"))
            if r_pr is not None:
                r_fonts = r_pr.find(qn("w:rFonts"))
                if r_fonts is not None:
                    cfg["font"] = r_fonts.get(qn("w:eastAsia")) or cfg.get("font")
                    cfg["font_en"] = r_fonts.get(qn("w:ascii")) or cfg.get("font_en")
        except Exception:
            pass
        break
    return cfg


def _extract_paragraph_format_cfg(pf) -> Dict[str, Any]:
    return {
        "align": ALIGN_MAP.get(pf.alignment, "left"),
        "space_before": _pt_or_none(pf.space_before) or 0,
        "space_after": _pt_or_none(pf.space_after) or 0,
        "line_spacing": _line_spacing_value(pf.line_spacing),
        "first_line_indent": _cm_or_none(pf.first_line_indent),
        "indent_left": _positive_cm(pf.left_indent),
        "indent_right": _positive_cm(pf.right_indent),
    }


def _infer_template_element_type(para) -> Optional[str]:
    """根据模板段落内容和样式名推断它代表哪一种结构元素。"""
    text = re.sub(r"\s+", " ", para.text.strip())
    if not text:
        return None
    style_name = para.style.name if para.style else ""

    if _looks_like_instruction_text(text):
        return None
    if text in {"论文/设计题目", "毕业论文题目（中文）"} or "题目名称" in text:
        return "title"
    if text.startswith(("摘要：", "摘要:")):
        return "abstract"
    if text.startswith(("关键词：", "关键词:")):
        return "keywords"
    if text == "Title":
        return "title"
    if text.startswith(("Abstract：", "Abstract:")):
        return "abstract"
    if text.startswith(("Key words:", "Keywords:")):
        return "keywords"
    if re.match(r"^\d+\.\d+\.\d+\s+.+", text):
        return "heading3"
    if re.match(r"^\d+\.\d+\s+.+", text):
        return "heading2"
    if re.match(r"^\d+\s+.+", text):
        return "heading1"
    if text.startswith(("图 ", "图", "Fig.", "Figure")) and len(text) < 100:
        return "figure_caption"
    if text.startswith(("表 ", "表", "Table")) and len(text) < 100:
        return "table_caption"
    if style_name == "参考文献 正文" or re.match(r"^\[[0-9]+\]", text):
        return "reference"
    if len(text) > 80:
        return "paragraph"
    return None


def _looks_like_instruction_text(text: str) -> bool:
    markers = ("格式", "字体", "字号", "段前", "段后", "固定值", "此处", "示例", "请在")
    return text.startswith(("（", "(")) and any(marker in text for marker in markers)


def _apply_thesis_template_fallbacks(result_styles: Dict[str, Dict[str, Any]], raw_styles: Dict[str, Dict[str, Any]]) -> None:
    body_style = raw_styles.get("正文文本缩进 2 字符") or raw_styles.get("Body Text Indent 2")
    if body_style:
        result_styles["paragraph"] = {
            **body_style,
            "font": body_style.get("font", "宋体"),
            "font_en": body_style.get("font_en", "Times New Roman"),
            "size": 12.0,
            "bold": False,
            "align": "justify",
            "first_line_indent_chars": body_style.get("first_line_indent_chars") or 2,
            "first_line_indent": None,
            "line_spacing": body_style.get("line_spacing") or 22.0,
            "space_before": body_style.get("space_before", 0),
            "space_after": body_style.get("space_after", 0),
        }

    result_styles["title"] = {
        **result_styles.get("title", {}),
        "font": "黑体",
        "font_en": "Times New Roman",
        "size": max(result_styles.get("title", {}).get("size", 0) or 0, 24.0),
        "bold": True,
        "align": "center",
        "space_before_lines": 0.5,
        "space_after_lines": 0.5,
        "line_spacing": result_styles.get("title", {}).get("line_spacing", 22.0),
        "first_line_indent": None,
        "indent_left": None,
    }

    result_styles["abstract"] = {
        **result_styles.get("paragraph", _default_paragraph_cfg()),
        "font": "宋体",
        "font_en": "Times New Roman",
        "size": 12.0,
        "bold": False,
        "align": "justify",
        "first_line_indent_chars": None,
        "first_line_indent": 0,
        "line_spacing": 22.0,
    }
    result_styles["keywords"] = {
        **result_styles["abstract"],
        "align": "left",
        "first_line_indent": None,
        "space_before": 0,
        "space_after": 0,
        "space_before_lines": None,
        "space_after_lines": None,
        "insert_blank_before": True,
    }

    h1 = raw_styles.get("1-1级") or raw_styles.get("Heading 1") or {}
    result_styles["heading1"] = {
        **h1,
        "font": "黑体",
        "font_en": "Times New Roman",
        "size": 18.0,
        "bold": True,
        "align": "center",
        "space_before_lines": 0.5,
        "space_after_lines": 0.5,
        "line_spacing": 22.0,
        "first_line_indent": None,
        "indent_left": None,
        "page_break_before": True,
    }
    result_styles["heading2"] = {
        **result_styles.get("paragraph", _default_paragraph_cfg()),
        "font": "黑体",
        "font_en": "Times New Roman",
        "size": 14.0,
        "bold": True,
        "align": "left",
        "first_line_indent": None,
        "space_before_lines": 0.5,
        "space_after_lines": 0.5,
        "line_spacing": 22.0,
    }
    result_styles["heading3"] = {
        **result_styles["heading2"],
        "font": "宋体",
        "size": 12.0,
        "bold": True,
    }
    result_styles["heading4"] = dict(result_styles["heading3"])

    if "图名" in raw_styles:
        result_styles["figure_caption"] = {**raw_styles["图名"], "font": "黑体", "align": "center"}
    if "表名" in raw_styles:
        result_styles["table_caption"] = {**raw_styles["表名"], "align": "center"}
    if "参考文献 正文" in raw_styles:
        result_styles["reference"] = {**raw_styles["参考文献 正文"], "align": "left", "line_spacing": 22.0}


def _extract_style_font_names(style) -> tuple[str, str]:
    font_cn = "宋体"
    font_en = "Times New Roman"
    try:
        font = style.font
        if font.name:
            font_en = font.name
        r_fonts = font._element.find(qn("w:rFonts"))
        if r_fonts is not None:
            font_cn = r_fonts.get(qn("w:eastAsia")) or font_cn
            font_en = r_fonts.get(qn("w:ascii")) or font_en
    except Exception:
        pass
    return font_cn, font_en


def _extract_color(style) -> Optional[str]:
    try:
        color = style.font.color.rgb
        return str(color) if color else None
    except Exception:
        return None


def _pt_or_none(val) -> Optional[float]:
    try:
        return round(val.pt, 2) if val is not None else None
    except Exception:
        return None


def _cm_or_none(val) -> Optional[float]:
    try:
        return round(val.cm, 3) if val is not None else None
    except Exception:
        return None


def _line_spacing_value(val):
    if val is None:
        return None
    try:
        return round(val.pt, 2)
    except Exception:
        return val


def _positive_cm(val) -> Optional[float]:
    cm = _cm_or_none(val)
    return cm if cm and cm > 0 else None


def _default_paragraph_cfg() -> Dict[str, Any]:
    return {
        "font": "宋体",
        "font_en": "Times New Roman",
        "size": 12.0,
        "bold": False,
        "italic": False,
        "align": "justify",
        "space_before": 0,
        "space_after": 0,
        "first_line_indent_chars": 2,
        "first_line_indent": None,
        "line_spacing": 22.0,
        "color": None,
    }


def _normalize_text(text: str) -> str:
    return text.replace("\r\n", "\n").replace("\r", "\n").replace("\u3000", " ")


def _parse_page_rules(text: str, template: Dict[str, Any]) -> None:
    page = template["page"]
    if re.search(r"\bA4\b|A4\s*纸", text, flags=re.IGNORECASE):
        page["paper_size"] = "A4"
    for key, words in {
        "top": ["上", "上边距"],
        "bottom": ["下", "下边距"],
        "left": ["左", "左边距"],
        "right": ["右", "右边距"],
    }.items():
        for word in words:
            match = re.search(word + r".{0,8}?([0-9]+(?:\.[0-9]+)?)\s*cm", text, flags=re.IGNORECASE)
            if match:
                page[key] = float(match.group(1))
                break


def _parse_body_rules(text: str, template: Dict[str, Any]) -> None:
    cfg = template["styles"]["paragraph"]
    body_text = _section_text(text, ["正文", "段落"], ["标题", "目录", "图表", "公式", "参考文献", "页码"])
    _apply_inline_style_rules(body_text or text, cfg)
    template["styles"]["unknown"].update(cfg)
    template["styles"]["list_item"].update(cfg)
    template["styles"]["list_item"]["indent_left"] = cfg.get("first_line_indent", 0.74)


def _parse_heading_rules(text: str, template: Dict[str, Any]) -> None:
    for etype, patterns in {
        "heading1": [r"一级标题", r"标题\s*1"],
        "heading2": [r"二级标题", r"标题\s*2"],
        "heading3": [r"三级标题", r"标题\s*3"],
        "heading4": [r"四级标题", r"标题\s*4"],
    }.items():
        snippet = _line_near_patterns(text, patterns)
        if snippet:
            _apply_inline_style_rules(snippet, template["styles"][etype])


def _parse_title_rules(text: str, template: Dict[str, Any]) -> None:
    snippet = _line_near_patterns(text, [r"题名", r"论文标题", r"标题格式", r"标题"])
    if snippet:
        cfg = template["styles"]["title"]
        _apply_inline_style_rules(snippet, cfg)
        if "居中" in snippet:
            cfg["align"] = "center"


def _parse_caption_rules(text: str, template: Dict[str, Any]) -> None:
    if "图" in text or "表" in text:
        for etype in ("figure_caption", "table_caption"):
            template["styles"][etype].update({"font": "宋体", "font_en": "Times New Roman", "size": 10.5, "bold": False, "align": "center"})


def _parse_formula_rules(text: str, template: Dict[str, Any]) -> None:
    if "公式" in text:
        template["styles"]["formula"].update({"align": "center", "font_en": "Cambria Math", "italic": True})


def _parse_reference_rules(text: str, template: Dict[str, Any]) -> None:
    if "参考文献" in text:
        cfg = template["styles"]["reference"]
        cfg.update(template["styles"]["paragraph"])
        cfg["first_line_indent"] = None
        cfg["hang_indent"] = 0.74


def _parse_page_number_rules(text: str, template: Dict[str, Any]) -> None:
    if "页码" in text:
        template["metadata"]["features"]["page_number"] = {"raw": "detected"}


def _apply_inline_style_rules(text: str, cfg: Dict[str, Any]) -> None:
    font = _extract_cn_font(text)
    size = _extract_font_size(text)
    line_spacing = _extract_line_spacing(text)
    if font:
        cfg["font"] = font
    if size:
        cfg["size"] = size
    if line_spacing:
        cfg["line_spacing"] = line_spacing
    if "加粗" in text or "粗体" in text:
        cfg["bold"] = True
    if "居中" in text:
        cfg["align"] = "center"
    elif "右对齐" in text:
        cfg["align"] = "right"
    elif "两端对齐" in text:
        cfg["align"] = "justify"


def _extract_cn_font(text: str) -> Optional[str]:
    for font in ["宋体", "黑体", "楷体", "仿宋", "微软雅黑", "方正小标宋简体", "Times New Roman"]:
        if font in text:
            return font
    return None


def _extract_font_size(text: str) -> Optional[float]:
    for name, pt in FONT_SIZE_MAP.items():
        if name in text:
            return pt
    match = re.search(r"([0-9]+(?:\.[0-9]+)?)\s*(?:pt|磅)", text, flags=re.IGNORECASE)
    if match:
        return float(match.group(1))
    return None


def _extract_line_spacing(text: str) -> Optional[float]:
    if "单倍行距" in text:
        return 1.0
    match = re.search(r"固定值\s*([0-9]+(?:\.[0-9]+)?)\s*磅", text)
    if match:
        return float(match.group(1))
    match = re.search(r"([0-9]+(?:\.[0-9]+)?)\s*倍行距", text)
    if match:
        return float(match.group(1))
    return None


def _section_text(text: str, starts: list[str], stops: list[str]) -> str:
    start_idx = -1
    for marker in starts:
        idx = text.find(marker)
        if idx >= 0 and (start_idx < 0 or idx < start_idx):
            start_idx = idx
    if start_idx < 0:
        return ""
    end_idx = len(text)
    for marker in stops:
        idx = text.find(marker, start_idx + 1)
        if idx >= 0:
            end_idx = min(end_idx, idx)
    return text[start_idx:end_idx]


def _line_near_patterns(text: str, patterns: list[str]) -> str:
    lines = [line.strip() for line in text.split("\n") if line.strip()]
    matches = []
    for i, line in enumerate(lines):
        if any(re.search(pattern, line) for pattern in patterns):
            matches.append(" ".join(lines[i : min(len(lines), i + 3)]))
    return " ".join(matches)


def _normalize_style_defaults(styles: Dict[str, Dict[str, Any]]) -> None:
    paragraph = styles.get("paragraph", _default_paragraph_cfg())
    for etype in ELEMENT_TYPES:
        merged = copy.deepcopy(paragraph)
        merged.update(styles.get(etype, {}))
        styles[etype] = merged
