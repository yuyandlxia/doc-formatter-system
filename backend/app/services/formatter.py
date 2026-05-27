"""
Word 自动排版引擎。

将结构识别后的元素映射到 JSON 风格模板规则，最终导出新的 `.docx`。
这是毕业设计的核心模块：标题、摘要、正文、图表、公式、参考文献和页眉页脚都在这里落版。
# 【内置模板样式说明】本文件第 20 行附近的 TEMPLATES 定义了默认内置模板；其中 academic 就是“学术论文排版”模板。
# 【查看重点】如果只想改默认论文样式，请搜索 TEMPLATES、academic、title、abstract、english_title、paragraph 等字段。
"""
import copy
import json
import os
import re
from typing import Any, Dict, List, Optional, Tuple

from PIL import Image
from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from docx.text.paragraph import Paragraph


# 内置模板总配置。导出 Word 时，结构识别结果中的 element_type 会在这里找到对应版式规则。
# 字段说明：
# - font：中文字体，写入 Word 的 eastAsia 字体槽。
# - font_en：西文字体，写入 Word 的 ascii/hAnsi 字体槽。
# - size：字号，单位为磅（pt）。
# - bold / italic：是否加粗、是否斜体。
# - align：段落对齐方式，可选 left、center、right、justify。
# - space_before / space_after：段前、段后间距，单位为磅。
# - space_before_lines / space_after_lines：段前、段后间距，按“行”计算，适合论文模板。
# - first_line_indent：首行缩进，单位为厘米。
# - first_line_indent_chars：首行缩进，单位为字符数，论文正文常用 2 字符。
# - indent_left / indent_right：左、右缩进，单位为厘米。
# - line_spacing：大于 10 时按固定值行距（pt）处理，小于等于 10 时按倍数行距处理。
# - page_break_before：该结构输出前是否强制分页。
# - outline_level：Word 大纲级别，用于目录和导航窗格。
# - insert_blank_before：输出该结构前额外插入一个空段。
TEMPLATES: Dict[str, Dict[str, Any]] = {
    # 默认内置学术论文模板，也是前端选择“学术论文排版”时使用的模板。
    "academic": {
        # 模板展示名称，接口返回模板列表时会显示它。
        "name": "西南科技大学计算机科学与技术学院模板",
        # 页面设置：上下左右页边距单位为厘米，paper_size=A4 会被转换为 21cm x 29.7cm。
        "page": {"top": 3.0, "bottom": 3.0, "left": 2.54, "right": 2.54, "paper_size": "A4"},
        # styles 中的每个 key 对应一种结构标签，例如 title、abstract、heading1。
        "styles": {
            # 中文论文题名：用于文档最前面的中文标题。
            "title": {
                "font": "黑体",  # 中文题名使用黑体。
                "font_en": "Times New Roman",  # 题名中英文字符使用 Times New Roman。
                "size": 24,  # 小一号，匹配学校检测模板对摘要页题名的要求。
                "bold": False,  # 黑体本身较粗，不额外加粗。
                "align": "center",  # 论文题名居中。
                "space_before_lines": 0.5,  # 题名前保留半行间距。
                "space_after_lines": 0.5,  # 题名后保留半行间距。
                "first_line_indent": 0,  # 标题不首行缩进。
                "indent_left": 0,  # 标题不左缩进。
                "line_spacing": 22,  # 标题固定 22pt 行距。
            },
            # 作者信息：如果结构识别中出现 author，会按此样式输出。
            "author": {
                "font": "楷体",  # 作者中文字体用楷体。
                "font_en": "Times New Roman",  # 作者英文/数字使用 Times New Roman。
                "size": 12,  # 小四号近似 12pt。
                "bold": False,  # 作者信息不加粗。
                "align": "center",  # 作者信息居中。
                "space_before": 6,  # 作者段前 6pt。
                "space_after": 6,  # 作者段后 6pt。
            },
            # 单位/学院等隶属信息。
            "affiliation": {
                "font": "宋体",  # 中文隶属信息使用宋体。
                "font_en": "Times New Roman",  # 西文使用 Times New Roman。
                "size": 10.5,  # 五号字约 10.5pt。
                "bold": False,  # 不加粗。
                "align": "center",  # 居中显示。
                "space_before": 0,  # 段前不额外留白。
                "space_after": 6,  # 段后 6pt。
            },
            # 日期信息，例如封面或题名页日期。
            "date": {
                "font": "宋体",  # 日期中文字体使用宋体。
                "font_en": "Times New Roman",  # 日期中的数字/英文使用 Times New Roman。
                "size": 12,  # 小四号近似 12pt。
                "bold": False,  # 日期不加粗。
                "align": "center",  # 日期居中。
                "space_before": 6,  # 段前 6pt。
                "space_after": 6,  # 段后 6pt。
            },
            # 中英文摘要正文。注意“摘要：”和“Abstract:”标签会在运行时单独做行内加粗。
            "abstract": {
                "font": "宋体",  # 中文摘要后续正文使用宋体；带“摘要：”的首段在运行时单独设为黑体。
                "font_en": "Times New Roman",  # 英文摘要正文使用 Times New Roman。
                "size": 12,  # 摘要正文小四号。
                "bold": False,  # 摘要正文默认不加粗。
                "align": "justify",  # 摘要正文两端对齐，避免右侧参差。
                "space_before": 0,  # 段前不额外留白。
                "space_after": 0,  # 段后不额外留白。
                "first_line_indent": 0,  # 摘要第一段不使用厘米首行缩进。
                "first_line_indent_chars": None,  # 摘要不按字符首行缩进。
                "indent_left": 0,  # 摘要不左缩进。
                "line_spacing": 22,  # 摘要固定 22pt 行距。
            },
            # 独立中文“摘要”标题。若输入是“摘要：正文”，会转成 abstract 正文，不走此样式。
            "abstract_heading": {
                "font": "黑体",  # “摘要”独立标题使用黑体。
                "font_en": "Times New Roman",  # 标题中的英文使用 Times New Roman。
                "size": 12,  # 独立摘要标题小四号。
                "bold": False,  # 黑体不额外加粗。
                "align": "left",  # 中文摘要标题左对齐。
                "space_before_lines": 0.5,  # 标题前半行间距。
                "space_after_lines": 0.5,  # 标题后半行间距。
                "first_line_indent": 0,  # 标题不缩进。
                "first_line_indent_chars": None,  # 不使用字符缩进。
                "indent_left": 0,  # 不左缩进。
                "line_spacing": 22,  # 固定 22pt 行距。
            },
            # 中英文关键词段落。标签“关键词：/Key words:”会在运行时单独处理。
            "keywords": {
                "font": "宋体",  # 关键词内容中文使用宋体。
                "font_en": "Times New Roman",  # 英文关键词使用 Times New Roman。
                "size": 12,  # 关键词小四号。
                "bold": False,  # 内容默认不加粗，标签由运行时加粗。
                "align": "left",  # 关键词左对齐。
                "space_before": None,  # 中文关键词使用半行段前。
                "space_after": None,  # 中文关键词使用半行段后。
                "space_before_lines": 0.5,  # 中文关键词段前半行。
                "space_after_lines": 0.5,  # 中文关键词段后半行。
                "first_line_indent": 0,  # 关键词不首行缩进。
                "indent_left": 0,  # 关键词不左缩进。
                "line_spacing": 22,  # 固定 22pt 行距。
                "insert_blank_before": True,  # 中文摘要关键词前保留一个空白行。
            },
            # 英文题名。中文摘要结束后遇到英文题名会强制分页。
            "english_title": {
                "font": "黑体",  # 中文字体槽保留黑体，防止混入中文时无样式。
                "font_en": "Times New Roman",  # 英文题名使用 Times New Roman。
                "size": 16,  # 英文题名字号 16pt。
                "bold": True,  # 英文题名加粗。
                "align": "center",  # 英文题名居中。
                "space_before_lines": 0.5,  # 题名前半行间距。
                "space_after_lines": 0.5,  # 题名后半行间距。
                "first_line_indent": 0,  # 英文题名不缩进。
                "indent_left": 0,  # 英文题名不左缩进。
                "line_spacing": 20,  # 英文题名固定 20pt 行距，避免多行标题过松。
            },
            # 独立英文“Abstract”标题。若输入是“Abstract: 正文”，会转成 abstract 正文。
            "english_abstract_heading": {
                "font": "宋体",  # 中文字体槽使用宋体。
                "font_en": "Times New Roman",  # 英文 Abstract 标题使用 Times New Roman。
                "size": 12,  # 小四号。
                "bold": True,  # Abstract 标题加粗。
                "align": "left",  # 左对齐，匹配“Abstract: 正文”行内格式。
                "space_before": 0,  # 段前不额外留白。
                "space_after": 0,  # 段后不额外留白。
                "first_line_indent": 0,  # 不首行缩进。
                "first_line_indent_chars": None,  # 不按字符缩进。
                "indent_left": 0,  # 不左缩进。
                "line_spacing": 22,  # 固定 22pt 行距。
            },
            # 一级标题：正文大章标题，例如“1 绪论”。
            "heading1": {
                "font": "黑体",  # 一级标题中文字体。
                "font_en": "Times New Roman",  # 一级标题西文字体。
                "size": 18,  # 一级标题字号。
                "bold": False,  # 黑体不额外加粗。
                "align": "center",  # 一级标题居中。
                "space_before_lines": 0.5,  # 标题前半行间距。
                "space_after_lines": 0.5,  # 标题后半行间距。
                "first_line_indent": 0,  # 一级标题不缩进。
                "indent_left": 0,  # 一级标题不左缩进。
                "line_spacing": 22,  # 固定 22pt 行距。
                "page_break_before": True,  # 每章标题前分页。
                "outline_level": 1,  # Word 大纲 1 级，用于目录。
            },
            # 二级标题：例如“1.1 研究背景”。
            "heading2": {
                "font": "黑体",  # 二级标题中文字体。
                "font_en": "Times New Roman",  # 二级标题西文字体。
                "size": 14,  # 二级标题字号。
                "bold": False,  # 不额外加粗。
                "align": "left",  # 二级标题左对齐。
                "space_before_lines": 0.5,  # 标题前半行间距。
                "space_after_lines": 0.5,  # 标题后半行间距。
                "first_line_indent": 0,  # 二级标题不缩进。
                "indent_left": 0,  # 二级标题不左缩进。
                "line_spacing": 22,  # 固定 22pt 行距。
                "outline_level": 2,  # Word 大纲 2 级。
            },
            # 三级标题：例如“1.1.1 系统目标”。
            "heading3": {
                "font": "黑体",  # 三级标题中文字体。
                "font_en": "Times New Roman",  # 三级标题西文字体。
                "size": 12,  # 三级标题字号。
                "bold": False,  # 不额外加粗。
                "align": "left",  # 三级标题左对齐。
                "space_before_lines": 0.5,  # 标题前半行间距。
                "space_after_lines": 0.5,  # 标题后半行间距。
                "first_line_indent": 0,  # 不首行缩进。
                "indent_left": 0,  # 不左缩进。
                "line_spacing": 22,  # 固定 22pt 行距。
                "outline_level": 3,  # Word 大纲 3 级。
            },
            # 四级标题：少数文档会用到，例如“1.1.1.1”。
            "heading4": {
                "font": "黑体",  # 四级标题中文字体。
                "font_en": "Times New Roman",  # 四级标题西文字体。
                "size": 12,  # 四级标题字号。
                "bold": False,  # 不额外加粗。
                "align": "left",  # 四级标题左对齐。
                "space_before_lines": 0.5,  # 标题前半行间距。
                "space_after_lines": 0.5,  # 标题后半行间距。
                "first_line_indent": 0,  # 不首行缩进。
                "indent_left": 0,  # 不左缩进。
                "line_spacing": 22,  # 固定 22pt 行距。
                "outline_level": 4,  # Word 大纲 4 级。
            },
            # 正文普通段落。
            "paragraph": {
                "font": "宋体",  # 正文中文使用宋体。
                "font_en": "Times New Roman",  # 正文英文/数字使用 Times New Roman。
                "size": 12,  # 正文小四号。
                "bold": False,  # 正文不加粗。
                "align": "justify",  # 正文两端对齐。
                "space_before": 0,  # 正文段前 0pt。
                "space_after": 0,  # 正文段后 0pt。
                "first_line_indent_chars": 2,  # 正文首行缩进 2 字符。
                "line_spacing": 22,  # 正文固定 22pt 行距。
            },
            # 代码块段落。
            "code_block": {
                "font": "宋体",  # 代码块中文字体。
                "font_en": "Consolas",  # 代码块英文使用等宽字体 Consolas。
                "size": 10.5,  # 代码块五号字。
                "bold": False,  # 代码块不加粗。
                "align": "left",  # 代码块左对齐。
                "space_before": 0,  # 段前 0pt。
                "space_after": 0,  # 段后 0pt。
                "first_line_indent": 0,  # 代码块不首行缩进。
                "indent_left": 0,  # 代码块不左缩进。
                "line_spacing": 18,  # 代码块固定 18pt 行距。
            },
            # 列表项段落。
            "list_item": {
                "font": "宋体",  # 列表中文字体。
                "font_en": "Times New Roman",  # 列表西文字体。
                "size": 12,  # 列表小四号。
                "bold": False,  # 列表不加粗。
                "align": "left",  # 列表左对齐。
                "space_before": 0,  # 段前 0pt。
                "space_after": 0,  # 段后 0pt。
                "indent_left": 0.74,  # 列表整体左缩进约 2 字符。
            },
            # 公式段落。
            "formula": {
                "font": "宋体",  # 公式段中文字体。
                "font_en": "Cambria Math",  # 公式西文字体使用数学字体。
                "size": 12,  # 公式字号。
                "bold": False,  # 公式不加粗。
                "align": "center",  # 公式居中。
                "space_before": 0,  # 段前 0pt。
                "space_after": 0,  # 段后 0pt。
                "italic": False,  # 不强制斜体。
                "line_spacing": 22,  # 固定 22pt 行距。
                "first_line_indent": 0,  # 公式不首行缩进。
            },
            # 表格正文单元格/表格段落基础样式。
            "table": {
                "font": "宋体",  # 表格中文字体。
                "font_en": "Times New Roman",  # 表格西文字体。
                "size": 10.5,  # 表格五号字。
                "bold": False,  # 表格正文不加粗。
                "align": "center",  # 表格对象居中。
                "space_before": 0,  # 段前 0pt。
                "space_after": 0,  # 段后 0pt。
                "first_line_indent": 0,  # 表格不首行缩进。
                "indent_left": 0,  # 表格不左缩进。
                "line_spacing": 1.0,  # 表格内采用单倍行距。
            },
            # 图片段落样式。
            "figure": {
                "font": "宋体",  # 图片段落中文字体。
                "font_en": "Times New Roman",  # 图片段落西文字体。
                "size": 10.5,  # 图片相关文字五号字。
                "bold": False,  # 图片段落不加粗。
                "align": "center",  # 图片居中。
                "space_before": 6,  # 图片前 6pt。
                "space_after": 6,  # 图片后 6pt。
                "first_line_indent": 0,  # 图片不首行缩进。
                "indent_left": 0,  # 图片不左缩进。
                "line_spacing": 1.0,  # 图片段落单倍行距。
                "max_width_cm": 14.5,  # 图片最大宽度，避免超出正文版心。
            },
            # 表题样式，例如“表 1-1 xxx”。
            "table_caption": {
                "font": "宋体",  # 表题中文字体。
                "font_en": "Times New Roman",  # 表题西文字体。
                "size": 10.5,  # 表题五号字。
                "bold": True,  # 表题加粗。
                "align": "center",  # 表题居中。
                "space_before": 0,  # 段前 0pt。
                "space_after": 0,  # 段后 0pt。
                "first_line_indent": 0,  # 表题不缩进。
                "indent_left": 0,  # 表题不左缩进。
                "line_spacing": 22,  # 固定 22pt 行距。
            },
            # 图题样式，例如“图 1-1 xxx”。
            "figure_caption": {
                "font": "宋体",  # 图题中文字体。
                "font_en": "Times New Roman",  # 图题西文字体。
                "size": 10.5,  # 图题五号字。
                "bold": True,  # 图题加粗。
                "align": "center",  # 图题居中。
                "space_before": 0,  # 段前 0pt。
                "space_after": 0,  # 段后 0pt。
                "first_line_indent": 0,  # 图题不缩进。
                "indent_left": 0,  # 图题不左缩进。
                "line_spacing": 22,  # 固定 22pt 行距。
            },
            # 参考文献条目。
            "reference": {
                "font": "宋体",  # 参考文献中文字体。
                "font_en": "Times New Roman",  # 参考文献西文字体。
                "size": 10.5,  # 参考文献五号字。
                "bold": False,  # 参考文献不加粗。
                "align": "left",  # 参考文献左对齐。
                "space_before": 0,  # 段前 0pt。
                "space_after": 0,  # 段后 0pt。
                "first_line_indent": 0,  # 编号由编号样式控制，不首行缩进。
                "indent_left": 0,  # 不左缩进。
                "line_spacing": 22,  # 固定 22pt 行距。
            },
            # “参考文献”标题。
            "references_heading": {
                "font": "黑体",  # 参考文献标题中文字体。
                "font_en": "Times New Roman",  # 参考文献标题西文字体。
                "size": 18,  # 标题字号。
                "bold": False,  # 不额外加粗。
                "align": "center",  # 标题居中。
                "space_before_lines": 0.5,  # 标题前半行。
                "space_after_lines": 0.5,  # 标题后半行。
                "first_line_indent": 0,  # 不缩进。
                "indent_left": 0,  # 不左缩进。
                "line_spacing": 22,  # 固定 22pt 行距。
                "page_break_before": True,  # 参考文献前分页。
                "outline_level": 1,  # 作为一级结构进入目录。
            },
            # “致谢”标题。
            "acknowledgements_heading": {
                "font": "黑体",  # 致谢标题中文字体。
                "font_en": "Times New Roman",  # 致谢标题西文字体。
                "size": 18,  # 致谢一级标题小二号。
                "bold": False,  # 不额外加粗。
                "align": "center",  # 致谢标题居中。
                "space_before_lines": 0.5,  # 标题前半行。
                "space_after_lines": 0.5,  # 标题后半行。
                "first_line_indent": 0,  # 不使用厘米缩进。
                "first_line_indent_chars": None,  # 不使用字符缩进。
                "indent_left": 0,  # 不左缩进。
                "line_spacing": 22,  # 固定 22pt 行距。
                "page_break_before": True,  # 致谢前分页。
                "outline_level": 1,  # 作为一级结构进入目录。
            },
            # 致谢正文。
            "acknowledgements": {
                "font": "宋体",  # 致谢正文中文字体。
                "font_en": "Times New Roman",  # 致谢正文西文字体。
                "size": 12,  # 致谢正文小四号。
                "bold": False,  # 致谢正文不加粗。
                "align": "justify",  # 两端对齐。
                "space_before": 0,  # 段前 0pt。
                "space_after": 0,  # 段后 0pt。
                "first_line_indent_chars": 2,  # 首行缩进 2 字符。
                "indent_left": 0,  # 不左缩进。
                "line_spacing": 22,  # 固定 22pt 行距。
            },
            # 页眉样式和默认页眉文本。
            "header": {
                "font": "华文行楷",  # 页眉中文字体。
                "font_en": "Times New Roman",  # 页眉西文字体。
                "size": 10.5,  # 页眉五号字。
                "bold": False,  # 页眉不加粗。
                "align": "center",  # 页眉居中。
                "space_before": 0,  # 段前 0pt。
                "space_after": 0,  # 段后 0pt。
                "text": "西南科技大学本科生毕业论文（设计）",  # 默认页眉内容。
            },
            # 页脚页码样式。
            "footer": {
                "font": "宋体",  # 页脚中文字体。
                "font_en": "Times New Roman",  # 页脚西文字体。
                "size": 9,  # 页脚小五号左右。
                "bold": False,  # 页脚不加粗。
                "align": "center",  # 页脚居中。
                "space_before": 0,  # 段前 0pt。
                "space_after": 0,  # 段后 0pt。
            },
            # 未识别结构的兜底样式。
            "unknown": {
                "font": "宋体",  # 兜底中文字体。
                "font_en": "Times New Roman",  # 兜底西文字体。
                "size": 12,  # 兜底字号。
                "bold": False,  # 兜底不加粗。
                "align": "left",  # 兜底左对齐，避免未知内容被强制居中。
                "space_before": 0,  # 段前 0pt。
                "space_after": 0,  # 段后 0pt。
            },
        },
    },
    # 政府公文模板：用于正式通知、报告、请示、函件等公文类文档。
    "official": {
        "name": "政府公文模板",  # 模板显示名称，前端模板列表会展示该名称。
        "page": {"top": 3.7, "bottom": 3.5, "left": 2.8, "right": 2.6},  # 公文页边距，单位为厘米。
        "styles": {  # 政府公文模板下各结构标签的样式配置。
            # 公文标题样式：通常用于红头下方或正文首页的主标题。
            "title": {
                "font": "方正小标宋简体",  # 公文标题常用方正小标宋简体。
                "font_en": "Times New Roman",  # 标题中的英文、数字使用 Times New Roman。
                "size": 22,  # 标题字号，约等于二号字。
                "bold": False,  # 小标宋本身较醒目，不额外加粗。
                "align": "center",  # 公文标题居中。
                "space_before": 0,  # 标题段前不额外留白。
                "space_after": 22,  # 标题段后 22pt，拉开标题和正文。
                "color": "CC0000",  # 标题颜色为红色，常见于公文红头/标题风格。
            },
            # 一级标题样式：用于“一、总体要求”这类一级层次。
            "heading1": {
                "font": "黑体",  # 一级标题中文使用黑体。
                "font_en": "Times New Roman",  # 一级标题英文、数字使用 Times New Roman。
                "size": 16,  # 一级标题三号字左右。
                "bold": False,  # 黑体不额外加粗。
                "align": "left",  # 一级标题左对齐。
                "space_before": 6,  # 一级标题段前 6pt。
                "space_after": 6,  # 一级标题段后 6pt。
            },
            # 二级标题样式：用于“（一）工作目标”这类二级层次。
            "heading2": {
                "font": "楷体_GB2312",  # 二级标题中文使用楷体_GB2312，符合常见公文层级习惯。
                "font_en": "Times New Roman",  # 二级标题英文、数字使用 Times New Roman。
                "size": 16,  # 二级标题三号字左右。
                "bold": False,  # 不额外加粗。
                "align": "left",  # 二级标题左对齐。
                "space_before": 6,  # 二级标题段前 6pt。
                "space_after": 6,  # 二级标题段后 6pt。
            },
            # 公文正文样式：用于普通正文段落。
            "paragraph": {
                "font": "仿宋_GB2312",  # 公文正文常用仿宋_GB2312。
                "font_en": "Times New Roman",  # 正文中的英文、数字使用 Times New Roman。
                "size": 16,  # 正文三号字左右。
                "bold": False,  # 正文不加粗。
                "align": "justify",  # 正文两端对齐。
                "space_before": 0,  # 正文段前 0pt。
                "space_after": 0,  # 正文段后 0pt。
                "first_line_indent": 0.74,  # 首行缩进约 2 个汉字，单位为厘米。
                "line_spacing": 28,  # 固定 28pt 行距，接近公文常用行距。
            },
            # 参考文献或附注条目样式：公文模板中较少使用，但保留兜底配置。
            "reference": {
                "font": "仿宋_GB2312",  # 参考条目中文使用仿宋_GB2312。
                "font_en": "Times New Roman",  # 参考条目英文、数字使用 Times New Roman。
                "size": 14,  # 参考条目字号略小于正文。
                "bold": False,  # 参考条目不加粗。
                "align": "left",  # 参考条目左对齐。
                "space_before": 0,  # 段前 0pt。
                "space_after": 0,  # 段后 0pt。
            },
        },
    },
    "report": {
        "name": "企业报告模板",
        "page": {"top": 2.54, "bottom": 2.54, "left": 2.54, "right": 2.54},
        "styles": {
            "title": {
                "font": "微软雅黑",
                "font_en": "Calibri",
                "size": 20,
                "bold": True,
                "align": "center",
                "space_before": 0,
                "space_after": 12,
                "color": "1F4E79",
            },
            "heading1": {
                "font": "微软雅黑",
                "font_en": "Calibri",
                "size": 14,
                "bold": True,
                "align": "left",
                "space_before": 12,
                "space_after": 6,
                "color": "2E75B6",
            },
            "heading2": {
                "font": "微软雅黑",
                "font_en": "Calibri",
                "size": 12,
                "bold": True,
                "align": "left",
                "space_before": 9,
                "space_after": 3,
                "color": "2E75B6",
            },
            "paragraph": {
                "font": "微软雅黑",
                "font_en": "Calibri",
                "size": 11,
                "bold": False,
                "align": "left",
                "space_before": 0,
                "space_after": 6,
                "line_spacing": 1.3,
            },
            "reference": {
                "font": "微软雅黑",
                "font_en": "Calibri",
                "size": 10,
                "bold": False,
                "align": "left",
                "space_before": 0,
                "space_after": 3,
            },
        },
    },
}

STYLE_NAMES = {
    "title": "DocStruct Title",
    "author": "DocStruct Author",
    "affiliation": "DocStruct Affiliation",
    "date": "DocStruct Date",
    "abstract": "DocStruct Abstract",
    "abstract_heading": "DocStruct Abstract Heading",
    "keywords": "DocStruct Keywords",
    "english_title": "DocStruct English Title",
    "english_abstract_heading": "DocStruct English Abstract Heading",
    "heading1": "DocStruct Heading 1",
    "heading2": "DocStruct Heading 2",
    "heading3": "DocStruct Heading 3",
    "heading4": "DocStruct Heading 4",
    "paragraph": "DocStruct Body",
    "code_block": "DocStruct Code Block",
    "list_item": "DocStruct List",
    "formula": "DocStruct Formula",
    "table": "DocStruct Table",
    "figure": "DocStruct Figure",
    "table_caption": "DocStruct Table Caption",
    "figure_caption": "DocStruct Figure Caption",
    "reference": "DocStruct Reference",
    "header": "DocStruct Header",
    "footer": "DocStruct Footer",
    "unknown": "DocStruct Unknown",
    "references_heading": "DocStruct References Heading",
    "acknowledgements_heading": "DocStruct Acknowledgements Heading",
    "acknowledgements": "DocStruct Acknowledgements",
}

FONT_NAME_ALIASES = {
    # 将常见别名统一为 Word 中稳定可用的中文字体名。
    "宋体": "宋体",
    "黑体": "黑体",
    "楷体": "楷体",
    "楷体_GB2312": "楷体_GB2312",
    "仿宋": "仿宋",
    "仿宋_GB2312": "仿宋_GB2312",
    "华文行楷": "华文行楷",
    "微软雅黑": "微软雅黑",
    "方正小标宋简体": "方正小标宋简体",
}


TITLE_TRANSLATIONS = {
    "基于大语言模型的智能文档结构化识别与自动排版系统设计与实现": (
        "Design and Implementation of Intelligent Document Structured Recognition "
        "and Automatic Typesetting System Based on Large Language Model"
    )
}


def get_template(name: str) -> Dict[str, Any]:
    return TEMPLATES.get(name, TEMPLATES["academic"])


def apply_custom_template_rules(template: Dict[str, Any], custom_rules: Dict[str, Any]) -> Dict[str, Any]:
    """把用户上传或文字解析出的自定义规则合并到内置模板上。"""
    result = copy.deepcopy(template)
    if "page" in custom_rules:
        result["page"].update(custom_rules["page"])
    if "styles" in custom_rules:
        result.setdefault("styles", {})
        for etype, rules in custom_rules["styles"].items():
            if isinstance(rules, dict):
                result["styles"].setdefault(etype, {})
                result["styles"][etype].update(rules)
    return result


def get_all_templates() -> List[Dict[str, str]]:
    """返回前端可展示的内置模板列表。"""
    return [{"id": key, "name": value["name"]} for key, value in TEMPLATES.items()]


def _set_rfonts(element, font_cn: str, font_en: str) -> None:
    rpr = element.get_or_add_rPr()
    r_fonts = rpr.find(qn("w:rFonts"))
    if r_fonts is None:
        r_fonts = OxmlElement("w:rFonts")
        rpr.insert(0, r_fonts)
    r_fonts.set(qn("w:eastAsia"), font_cn)
    r_fonts.set(qn("w:ascii"), font_en)
    r_fonts.set(qn("w:hAnsi"), font_en)
    r_fonts.set(qn("w:cs"), font_en)


def _set_font_size_cs(element, size: float) -> None:
    rpr = element.get_or_add_rPr()
    half_points = str(int(round(size * 2)))
    sz_cs = rpr.find(qn("w:szCs"))
    if sz_cs is None:
        sz_cs = OxmlElement("w:szCs")
        rpr.append(sz_cs)
    sz_cs.set(qn("w:val"), half_points)


def _normalize_font_name(font_name: Optional[str], fallback: str) -> str:
    if not font_name:
        return fallback
    return FONT_NAME_ALIASES.get(font_name, font_name)


def _set_font(run, font_cn: str, font_en: str, size: float, bold: bool, italic: bool = False, color_hex: Optional[str] = None) -> None:
    font_cn = _normalize_font_name(font_cn, "宋体")
    font_en = _normalize_font_name(font_en, "Times New Roman")
    run.font.name = font_en
    run.font.size = Pt(size)
    _set_font_size_cs(run._r, size)
    run.font.bold = bold
    run.font.italic = italic
    if color_hex:
        r, g, b = int(color_hex[0:2], 16), int(color_hex[2:4], 16), int(color_hex[4:6], 16)
        run.font.color.rgb = RGBColor(r, g, b)
    _set_rfonts(run._r, font_cn, font_en)


def _set_style_font(style, cfg: Dict[str, Any]) -> None:
    font_cn = _normalize_font_name(cfg.get("font"), "宋体")
    font_en = _normalize_font_name(cfg.get("font_en"), "Times New Roman")
    style.font.name = font_en
    style.font.size = Pt(cfg.get("size", 12))
    _set_font_size_cs(style._element, cfg.get("size", 12))
    style.font.bold = bool(cfg.get("bold", False))
    style.font.italic = bool(cfg.get("italic", False))
    if cfg.get("color"):
        color = cfg["color"]
        style.font.color.rgb = RGBColor(int(color[0:2], 16), int(color[2:4], 16), int(color[4:6], 16))
    _set_rfonts(style._element, font_cn, font_en)


def _set_style_outline_level(style, outline_level: Optional[int]) -> None:
    if outline_level is None:
        return
    try:
        level = int(outline_level)
    except (TypeError, ValueError):
        return
    if level < 1 or level > 9:
        return

    style_el = style._element
    p_pr = style_el.get_or_add_pPr()
    outline = p_pr.find(qn("w:outlineLvl"))
    if outline is None:
        outline = OxmlElement("w:outlineLvl")
        p_pr.append(outline)
    outline.set(qn("w:val"), str(level - 1))

    if style_el.find(qn("w:qFormat")) is None:
        style_el.append(OxmlElement("w:qFormat"))


def _set_paragraph_outline_value(para, value: int) -> None:
    p_pr = para._p.get_or_add_pPr()
    outline = p_pr.find(qn("w:outlineLvl"))
    if outline is None:
        outline = OxmlElement("w:outlineLvl")
        p_pr.append(outline)
    outline.set(qn("w:val"), str(value))


def _force_zero_paragraph_spacing(para) -> None:
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(0)
    p_pr = para._p.get_or_add_pPr()
    spacing = p_pr.find(qn("w:spacing"))
    if spacing is None:
        spacing = OxmlElement("w:spacing")
        p_pr.append(spacing)
    spacing.attrib.pop(qn("w:beforeLines"), None)
    spacing.attrib.pop(qn("w:afterLines"), None)
    spacing.set(qn("w:before"), "0")
    spacing.set(qn("w:after"), "0")


def _force_no_paragraph_indent(para) -> None:
    para.paragraph_format.first_line_indent = Cm(0)
    para.paragraph_format.left_indent = Cm(0)
    p_pr = para._p.get_or_add_pPr()
    ind = p_pr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        p_pr.append(ind)
    for attr in ("firstLineChars", "hanging", "hangingChars", "right"):
        ind.attrib.pop(qn(f"w:{attr}"), None)
    ind.set(qn("w:firstLine"), "0")
    ind.set(qn("w:left"), "0")


def _set_first_line_indent_chars(para, chars: float) -> None:
    p_pr = para._p.get_or_add_pPr()
    ind = p_pr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        p_pr.append(ind)
    for attr in ("firstLine", "hanging", "hangingChars"):
        ind.attrib.pop(qn(f"w:{attr}"), None)
    ind.set(qn("w:firstLineChars"), str(int(round(chars * 100))))


def _clear_first_line_indent_chars(para) -> None:
    p_pr = para._p.get_or_add_pPr()
    ind = p_pr.find(qn("w:ind"))
    if ind is None:
        return
    ind.attrib.pop(qn("w:firstLineChars"), None)


def _apply_style(para, cfg: Dict[str, Any]) -> None:
    pf = para.paragraph_format
    align_map = {
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }
    alignment = align_map.get(cfg.get("align", "left"), WD_ALIGN_PARAGRAPH.LEFT)
    para.alignment = alignment
    pf.alignment = alignment

    if cfg.get("space_before") is not None and cfg.get("space_before_lines") is None:
        p_pr = para._p.get_or_add_pPr()
        spacing = p_pr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            p_pr.append(spacing)
        spacing.attrib.pop(qn("w:beforeLines"), None)
        pf.space_before = Pt(cfg["space_before"])
    if cfg.get("space_after") is not None and cfg.get("space_after_lines") is None:
        p_pr = para._p.get_or_add_pPr()
        spacing = p_pr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            p_pr.append(spacing)
        spacing.attrib.pop(qn("w:afterLines"), None)
        pf.space_after = Pt(cfg["space_after"])

    line_spacing = cfg.get("line_spacing")
    if line_spacing:
        if line_spacing > 10:
            p_pr = para._p.get_or_add_pPr()
            spacing = p_pr.find(qn("w:spacing"))
            if spacing is None:
                spacing = OxmlElement("w:spacing")
                p_pr.append(spacing)
            spacing.set(qn("w:line"), str(int(line_spacing * 20)))
            spacing.set(qn("w:lineRule"), "exact")
        else:
            pf.line_spacing_rule = WD_LINE_SPACING.MULTIPLE
            pf.line_spacing = line_spacing

    if cfg.get("space_before_lines") is not None or cfg.get("space_after_lines") is not None:
        p_pr = para._p.get_or_add_pPr()
        spacing = p_pr.find(qn("w:spacing"))
        if spacing is None:
            spacing = OxmlElement("w:spacing")
            p_pr.append(spacing)
        if cfg.get("space_before_lines") is not None:
            spacing.attrib.pop(qn("w:before"), None)
            spacing.set(qn("w:beforeLines"), str(int(round(float(cfg["space_before_lines"]) * 100))))
        if cfg.get("space_after_lines") is not None:
            spacing.attrib.pop(qn("w:after"), None)
            spacing.set(qn("w:afterLines"), str(int(round(float(cfg["space_after_lines"]) * 100))))

    if cfg.get("first_line_indent_chars") is not None:
        pf.first_line_indent = None
        _set_first_line_indent_chars(para, cfg["first_line_indent_chars"])
    elif cfg.get("first_line_indent") is not None:
        _clear_first_line_indent_chars(para)
        pf.first_line_indent = Cm(cfg["first_line_indent"])
    else:
        _clear_first_line_indent_chars(para)
        pf.first_line_indent = None
    if cfg.get("indent_left") is not None:
        pf.left_indent = Cm(cfg["indent_left"])
    else:
        pf.left_indent = None
    if cfg.get("indent_right") is not None:
        pf.right_indent = Cm(cfg["indent_right"])
    if cfg.get("hang_indent") is not None:
        pf.first_line_indent = Cm(-cfg["hang_indent"])
        pf.left_indent = Cm(cfg["hang_indent"])


def _configure_doc_styles(doc: Document, styles_map: Dict[str, Dict[str, Any]]) -> None:
    """将模板规则预先写入 Word 样式，后续段落只需引用对应样式。"""
    for etype, cfg in styles_map.items():
        style_name = STYLE_NAMES.get(etype)
        if not style_name:
            continue
        try:
            style = doc.styles[style_name]
        except KeyError:
            style = doc.styles.add_style(style_name, WD_STYLE_TYPE.PARAGRAPH)
        _set_style_font(style, cfg)
        _set_style_outline_level(style, cfg.get("outline_level"))
        fake_para = type("_ParaProxy", (), {})()
        fake_para.paragraph_format = style.paragraph_format
        fake_para.alignment = None
        fake_para._p = style._element
        try:
            _apply_style(fake_para, cfg)
        except Exception:
            pass


def _next_numbering_id(numbering_root, child_tag: str, attr_name: str) -> int:
    values = []
    for child in numbering_root.iterchildren():
        if child.tag != qn(child_tag):
            continue
        raw_value = child.get(qn(attr_name))
        if raw_value is None:
            continue
        try:
            values.append(int(raw_value))
        except ValueError:
            pass
    return (max(values) + 1) if values else 1


def _ensure_reference_numbering(doc: Document) -> int:
    numbering = doc.part.numbering_part.element
    abstract_num_id = _next_numbering_id(numbering, "w:abstractNum", "w:abstractNumId")
    num_id = _next_numbering_id(numbering, "w:num", "w:numId")

    abstract_num = OxmlElement("w:abstractNum")
    abstract_num.set(qn("w:abstractNumId"), str(abstract_num_id))

    multi_level_type = OxmlElement("w:multiLevelType")
    multi_level_type.set(qn("w:val"), "singleLevel")
    abstract_num.append(multi_level_type)

    lvl = OxmlElement("w:lvl")
    lvl.set(qn("w:ilvl"), "0")
    for tag, value in (
        ("w:start", "1"),
        ("w:numFmt", "decimal"),
        ("w:lvlText", "[%1]"),
        ("w:lvlJc", "left"),
        ("w:suff", "space"),
    ):
        child = OxmlElement(tag)
        child.set(qn("w:val"), value)
        lvl.append(child)

    p_pr = OxmlElement("w:pPr")
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), "0")
    ind.set(qn("w:hanging"), "0")
    p_pr.append(ind)
    lvl.append(p_pr)
    r_pr = OxmlElement("w:rPr")
    r_fonts = OxmlElement("w:rFonts")
    r_fonts.set(qn("w:ascii"), "Times New Roman")
    r_fonts.set(qn("w:hAnsi"), "Times New Roman")
    r_fonts.set(qn("w:eastAsia"), "宋体")
    r_pr.append(r_fonts)
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "21")
    r_pr.append(sz)
    sz_cs = OxmlElement("w:szCs")
    sz_cs.set(qn("w:val"), "21")
    r_pr.append(sz_cs)
    lvl.append(r_pr)
    abstract_num.append(lvl)
    numbering.append(abstract_num)

    num = OxmlElement("w:num")
    num.set(qn("w:numId"), str(num_id))
    abstract_num_ref = OxmlElement("w:abstractNumId")
    abstract_num_ref.set(qn("w:val"), str(abstract_num_id))
    num.append(abstract_num_ref)
    numbering.append(num)
    return num_id


def _apply_reference_numbering(para, num_id: int) -> None:
    p_pr = para._p.get_or_add_pPr()
    existing = p_pr.find(qn("w:numPr"))
    if existing is not None:
        p_pr.remove(existing)

    num_pr = OxmlElement("w:numPr")
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), "0")
    num_pr.append(ilvl)
    num_id_elem = OxmlElement("w:numId")
    num_id_elem.set(qn("w:val"), str(num_id))
    num_pr.append(num_id_elem)
    p_pr.append(num_pr)

    ind = p_pr.find(qn("w:ind"))
    if ind is None:
        ind = OxmlElement("w:ind")
        p_pr.append(ind)
    for attr in ("firstLine", "firstLineChars", "hanging", "hangingChars", "right"):
        ind.attrib.pop(qn(f"w:{attr}"), None)
    ind.set(qn("w:left"), "0")


def _add_field(run, instruction: str) -> None:
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    run._r.append(begin)

    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = instruction
    run._r.append(instr)

    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    run._r.append(separate)

    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    run._r.append(end)


def _clear_header_footer(section) -> None:
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    section.header.paragraphs[0].text = ""
    section.footer.paragraphs[0].text = ""


def _set_header_bottom_border(para) -> None:
    p_pr = para._p.get_or_add_pPr()
    borders = p_pr.find(qn("w:pBdr"))
    if borders is None:
        borders = OxmlElement("w:pBdr")
        p_pr.append(borders)
    bottom = borders.find(qn("w:bottom"))
    if bottom is None:
        bottom = OxmlElement("w:bottom")
        borders.append(bottom)
    bottom.set(qn("w:val"), "double")
    bottom.set(qn("w:sz"), "8")
    bottom.set(qn("w:space"), "1")
    bottom.set(qn("w:color"), "000000")


def _restart_page_numbering(section, start: int = 1, fmt: Optional[str] = None) -> None:
    sect_pr = section._sectPr
    pg_num = sect_pr.find(qn("w:pgNumType"))
    if pg_num is None:
        pg_num = OxmlElement("w:pgNumType")
        sect_pr.append(pg_num)
    pg_num.set(qn("w:start"), str(start))
    if fmt:
        pg_num.set(qn("w:fmt"), fmt)
    else:
        pg_num.attrib.pop(qn("w:fmt"), None)


def _first_document_title(elements: List[Dict[str, Any]]) -> str:
    for position, elem in enumerate(elements):
        normalized = _normalize_element_for_academic_output(elem, position)
        content = (normalized.get("content") or "").strip()
        if content and normalized.get("element_type") == "title":
            return content
    for elem in elements:
        if _is_toc_element(elem.get("element_type", "paragraph"), (elem.get("content") or "").strip()):
            continue
        content = (elem.get("content") or "").strip()
        if content:
            return content
    return ""


def _configure_section_header_footer(section, styles_map: Dict[str, Dict[str, Any]], header_text: str) -> None:
    header_cfg = _effective_style_cfg(styles_map, "header")
    footer_cfg = _effective_style_cfg(styles_map, "footer")
    header_text = header_cfg.get("text") or header_text

    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False

    header_para = section.header.paragraphs[0]
    header_para.text = ""
    _apply_style(header_para, header_cfg)
    _set_header_bottom_border(header_para)
    if header_text:
        header_run = header_para.add_run(header_text)
        _set_font(
            header_run,
            font_cn=header_cfg.get("font", "宋体"),
            font_en=header_cfg.get("font_en", "Times New Roman"),
            size=header_cfg.get("size", 9),
            bold=header_cfg.get("bold", False),
        )

    footer_para = section.footer.paragraphs[0]
    footer_para.text = ""
    _apply_style(footer_para, footer_cfg)
    footer_run = footer_para.add_run()
    _set_font(
        footer_run,
        font_cn=footer_cfg.get("font", "宋体"),
        font_en=footer_cfg.get("font_en", "Times New Roman"),
        size=footer_cfg.get("size", 9),
        bold=footer_cfg.get("bold", False),
    )
    _add_field(footer_run, "PAGE")


def _configure_front_matter_footer(section, styles_map: Dict[str, Dict[str, Any]]) -> None:
    footer_cfg = _effective_style_cfg(styles_map, "footer")
    section.header.is_linked_to_previous = False
    section.footer.is_linked_to_previous = False
    section.header.paragraphs[0].text = ""

    footer_para = section.footer.paragraphs[0]
    footer_para.text = ""
    _apply_style(footer_para, footer_cfg)
    footer_run = footer_para.add_run()
    _set_font(
        footer_run,
        font_cn=footer_cfg.get("font", "宋体"),
        font_en=footer_cfg.get("font_en", "Times New Roman"),
        size=footer_cfg.get("size", 9),
        bold=footer_cfg.get("bold", False),
    )
    _add_field(footer_run, r"PAGE \* ROMAN")


def _add_original_paragraph_xml(doc: Document, content: str) -> bool:
    payload = _parse_json_content(content)
    paragraph_xml = (payload.get("paragraph_xml") or "").strip()
    if not paragraph_xml:
        return False
    try:
        p_element = parse_xml(paragraph_xml.encode("utf-8"))
        doc._body._element.insert_element_before(p_element, "w:sectPr")
        return True
    except Exception:
        return False


def _set_toc_entry_tab_stop(para) -> None:
    p_pr = para._p.get_or_add_pPr()
    tabs = p_pr.find(qn("w:tabs"))
    if tabs is None:
        tabs = OxmlElement("w:tabs")
        p_pr.append(tabs)
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "right")
    tab.set(qn("w:leader"), "dot")
    tab.set(qn("w:pos"), "9072")
    tabs.append(tab)


def _add_generated_toc(doc: Document, entries: Optional[List[Dict[str, Any]]] = None) -> None:
    heading = doc.add_paragraph()
    _apply_style(
        heading,
        {
            "font": "黑体",
            "font_en": "Times New Roman",
            "size": 18,
            "bold": False,
            "align": "center",
            "space_before_lines": 1,
            "space_after_lines": 1,
            "first_line_indent": 0,
            "first_line_indent_chars": None,
            "indent_left": 0,
            "line_spacing": 1.5,
        },
    )
    run = heading.add_run("目录")
    _set_font(run, font_cn="黑体", font_en="Times New Roman", size=18, bold=False)

    toc_para = doc.add_paragraph()
    toc_run = toc_para.add_run()
    _set_font(toc_run, font_cn="宋体", font_en="Times New Roman", size=12, bold=False)
    _add_field(toc_run, r'TOC \o "1-3" \h \z \u')

    for entry in entries or []:
        para = doc.add_paragraph()
        _set_toc_entry_tab_stop(para)
        level = int(entry.get("level") or 1)
        cfg = {
            "font": "宋体",
            "font_en": "Times New Roman",
            "size": 12,
            "bold": False,
            "align": "left",
            "space_before": 0,
            "space_after": 0,
            "first_line_indent": 0,
            "indent_left": 0.74 * max(level - 1, 0),
            "line_spacing": 22,
        }
        _apply_style(para, cfg)
        title_run = para.add_run(str(entry.get("text") or "").strip())
        _set_font(title_run, font_cn="宋体", font_en="Times New Roman", size=12, bold=False)
        para.add_run("\t")
        page_run = para.add_run(str(entry.get("page") or "1"))
        _set_font(page_run, font_cn="宋体", font_en="Times New Roman", size=12, bold=False)


def _parse_json_content(content: str) -> Dict[str, Any]:
    try:
        return json.loads(content)
    except Exception:
        return {}


def _toc_payload_text(content: str) -> str:
    payload = _parse_json_content(content)
    if isinstance(payload, dict):
        return str(payload.get("text") or "").strip()
    return ""


def _looks_like_toc_entry(content: str) -> bool:
    text = _toc_payload_text(content) or content.strip()
    if not text or len(text) > 160:
        return False
    return bool(
        re.search(r"(\.{2,}|\u2026{1,}|\t)\s*[ivxlcdmIVXLCDM0-9]+\s*$", text)
        or re.match(
            r"^(\u6458\u8981|Abstract|\u7eea\u8bba|\u7ed3\u8bba|\u53c2\u8003\u6587\u732e|"
            r"\u81f4\u8c22|\u7b2c\s*[\u4e00-\u9fff0-9]+\s*\u7ae0|"
            r"\d+(?:\.\d+){0,3}\s+).+\s+[ivxlcdmIVXLCDM0-9]+$",
            text,
        )
    )


def _collect_toc_entries(elements: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    entries: List[Dict[str, Any]] = []
    page = 1
    for position, raw_elem in enumerate(elements):
        elem = _normalize_element_for_academic_output(raw_elem, position)
        etype = elem.get("element_type", "paragraph")
        content = _normalize_content_for_output(etype, (elem.get("content") or "").strip())
        if not content or etype == "toc":
            continue
        level = None
        if etype == "heading1":
            level = 1
        elif etype == "heading2":
            level = 2
        elif etype == "heading3":
            level = 3
        elif etype in {"references_heading", "acknowledgements_heading"}:
            level = 1
        if level is None:
            continue
        entries.append({"level": level, "text": content, "page": page})
        if level == 1:
            page += 1
    return entries


def _is_toc_heading_or_field(etype: str, content: str) -> bool:
    if etype == "toc":
        return True
    payload = _parse_json_content(content)
    if isinstance(payload, dict):
        text = str(payload.get("text") or "").strip()
        paragraph_xml = str(payload.get("paragraph_xml") or "")
        if text == "\u76ee\u5f55":
            return True
        if "TOC" in paragraph_xml or r"TOC \o" in paragraph_xml:
            return True
    return content.strip() == "\u76ee\u5f55"


def _is_toc_element(etype: str, content: str) -> bool:
    return _is_toc_heading_or_field(etype, content) or (etype == "toc" and _looks_like_toc_entry(content))


def _mark_detected_toc_block(elements: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    marked: List[Dict[str, Any]] = []
    in_toc = False
    for elem in elements:
        item = dict(elem)
        etype = item.get("element_type", "paragraph")
        content = (item.get("content") or "").strip()
        if _is_toc_heading_or_field(etype, content):
            item["element_type"] = "toc"
            in_toc = True
        elif in_toc and _looks_like_toc_entry(content):
            item["element_type"] = "toc"
        else:
            in_toc = False
        marked.append(item)
    return marked


def _parse_formula_payload(content: str) -> Dict[str, Any]:
    try:
        payload = json.loads(content)
    except Exception:
        return {"text": content}
    if isinstance(payload, dict) and payload.get("type") == "omml":
        return payload
    return {"text": content}


def _is_omml_formula_content(content: str) -> bool:
    payload = _parse_formula_payload(content)
    return bool(payload.get("paragraph_xml"))


def _add_formula_paragraph(doc: Document, content: str, cfg: Dict[str, Any]) -> Paragraph:
    payload = _parse_formula_payload(content)
    paragraph_xml = (payload.get("paragraph_xml") or "").strip()
    if paragraph_xml:
        try:
            p_element = parse_xml(paragraph_xml.encode("utf-8"))
            doc._body._element.insert_element_before(p_element, "w:sectPr")
            return Paragraph(p_element, doc)
        except Exception:
            pass

    para = doc.add_paragraph()
    _apply_style(para, cfg)
    fallback_text = str(payload.get("text") or "").strip()
    if not fallback_text:
        fallback_text = "\u516c\u5f0f"
    run = para.add_run(fallback_text)
    _set_font(
        run,
        font_cn=cfg.get("font", "宋体"),
        font_en=cfg.get("font_en", "Cambria Math"),
        size=cfg.get("size", 12),
        bold=cfg.get("bold", False),
        italic=cfg.get("italic", False),
        color_hex=cfg.get("color"),
    )
    return para


def _set_table_cell_borders(cell, top: Optional[str] = None, bottom: Optional[str] = None) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = tc_pr.first_child_found_in("w:tcBorders")
    if borders is None:
        borders = OxmlElement("w:tcBorders")
        tc_pr.append(borders)

    for edge in ("left", "right", "insideH", "insideV", "top", "bottom"):
        element = borders.find(qn(f"w:{edge}"))
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "nil")

    for edge, value in (("top", top), ("bottom", bottom)):
        if value is None:
            continue
        element = borders.find(qn(f"w:{edge}"))
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), value)
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), "auto")


def _set_table_no_outer_vertical_lines(table) -> None:
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("left", "right", "insideV", "insideH"):
        element = borders.find(qn(f"w:{edge}"))
        if element is None:
            element = OxmlElement(f"w:{edge}")
            borders.append(element)
        element.set(qn("w:val"), "nil")


def _set_table_row_no_split(row) -> None:
    tr_pr = row._tr.get_or_add_trPr()
    cant_split = tr_pr.find(qn("w:cantSplit"))
    if cant_split is None:
        tr_pr.append(OxmlElement("w:cantSplit"))


def _clear_cell_paragraphs(cell) -> None:
    for child in list(cell._tc):
        if child.tag == qn("w:p"):
            cell._tc.remove(child)


def _apply_table_paragraph_format(para: Paragraph) -> None:
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.keep_together = True
    para.paragraph_format.keep_with_next = True
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER


def _add_formula_cell_paragraphs(cell, paragraphs: List[Dict[str, Any]]) -> bool:
    if not paragraphs:
        return False
    parsed_paragraphs = []
    for item in paragraphs:
        paragraph_xml = (item.get("paragraph_xml") or "").strip()
        if not paragraph_xml:
            continue
        try:
            parsed_paragraphs.append(parse_xml(paragraph_xml.encode("utf-8")))
        except Exception:
            continue
    if not parsed_paragraphs:
        return False
    _clear_cell_paragraphs(cell)
    for p_element in parsed_paragraphs:
        cell._tc.append(p_element)
        _apply_table_paragraph_format(Paragraph(p_element, cell))
    return True


def _add_table(doc: Document, table_data: Dict[str, Any], cfg: Dict[str, Any]) -> None:
    """按论文三线表风格输出表格，并保留单元格内公式。"""
    data = table_data.get("data") or []
    cell_paragraphs = table_data.get("cell_paragraphs") or []
    if not data:
        return
    row_count = len(data)
    col_count = max((len(row) for row in data), default=0)
    if col_count <= 0:
        return

    table = doc.add_table(rows=row_count, cols=col_count)
    table.style = "Table Grid"
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    _set_table_no_outer_vertical_lines(table)

    for row_idx, row in enumerate(data):
        _set_table_row_no_split(table.rows[row_idx])
        for col_idx in range(col_count):
            cell = table.cell(row_idx, col_idx)
            cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
            text = str(row[col_idx]).strip() if col_idx < len(row) and row[col_idx] is not None else ""
            if not text:
                text = "-"
            top = "12" if row_idx == 0 else None
            bottom = "12" if row_idx == row_count - 1 else ("8" if row_idx == 0 else None)
            _set_table_cell_borders(cell, top=top, bottom=bottom)
            formula_paragraphs = None
            if row_idx < len(cell_paragraphs) and col_idx < len(cell_paragraphs[row_idx]):
                formula_paragraphs = cell_paragraphs[row_idx][col_idx]
            if _add_formula_cell_paragraphs(cell, formula_paragraphs or []):
                continue
            para = cell.paragraphs[0]
            _apply_table_paragraph_format(para)
            run = para.add_run(text)
            _set_font(
                run,
                font_cn=cfg.get("font", "宋体"),
                font_en=cfg.get("font_en", "Times New Roman"),
                size=cfg.get("size", 10.5),
                bold=bool(cfg.get("bold", False)),
                italic=cfg.get("italic", False),
                color_hex=cfg.get("color"),
            )

    spacer = doc.add_paragraph()
    spacer.paragraph_format.space_before = Pt(0)
    spacer.paragraph_format.space_after = Pt(0)
    spacer.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE


def _add_subfigure_label(doc: Document, label: str, cfg: Dict[str, Any]) -> None:
    para = doc.add_paragraph()
    para.style = STYLE_NAMES.get("figure_caption", para.style.name)
    sub_cfg = {**cfg, "align": "center", "space_before": 0, "space_after": 0, "first_line_indent": 0, "indent_left": 0}
    _apply_style(para, sub_cfg)
    run = para.add_run(label)
    _set_font(
        run,
        font_cn=cfg.get("font", "宋体"),
        font_en=cfg.get("font_en", "Times New Roman"),
        size=cfg.get("size", 10.5),
        bold=True,
    )


def _fit_image_dimensions(image_path: str, max_width_cm: float, max_height_cm: float) -> Tuple[float, float]:
    with Image.open(image_path) as image:
        width_px, height_px = image.size
    if width_px <= 0 or height_px <= 0:
        return max_width_cm, max_height_cm
    ratio = min(max_width_cm / width_px, max_height_cm / height_px)
    return width_px * ratio, height_px * ratio


def _add_figure(doc: Document, figure_data: Dict[str, Any], cfg: Dict[str, Any], subfigure_label: Optional[str] = None) -> None:
    """插入图片并按页面宽度自适应缩放。"""
    image_path = figure_data.get("path")
    if not image_path or not os.path.exists(image_path):
        fallback = doc.add_paragraph()
        fallback.style = STYLE_NAMES.get("figure", fallback.style.name)
        _apply_style(fallback, cfg)
        run = fallback.add_run("[鍥剧墖缂哄け]")
        _set_font(
            run,
            font_cn=cfg.get("font", "宋体"),
            font_en=cfg.get("font_en", "Times New Roman"),
            size=cfg.get("size", 10.5),
            bold=False,
        )
        return

    para = doc.add_paragraph()
    para.style = STYLE_NAMES.get("figure", para.style.name)
    _apply_style(para, cfg)
    para.paragraph_format.first_line_indent = Cm(0)
    para.paragraph_format.left_indent = Cm(0)
    para.paragraph_format.right_indent = Cm(0)
    para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
    para.paragraph_format.line_spacing = 1
    para.paragraph_format.keep_together = True
    para.paragraph_format.keep_with_next = True
    max_width_cm = cfg.get("max_width_cm", 14.5)
    max_height_cm = cfg.get("max_height_cm", 7.6)
    try:
        width_cm, height_cm = _fit_image_dimensions(image_path, max_width_cm, max_height_cm)
        para.add_run().add_picture(image_path, width=Cm(width_cm), height=Cm(height_cm))
    except Exception:
        para.add_run().add_picture(image_path, width=Cm(max_width_cm))
    if subfigure_label:
        _add_subfigure_label(doc, subfigure_label, cfg)


def _should_insert_page_break(etype: str, cfg: Dict[str, Any], is_first_output: bool) -> bool:
    return bool(cfg.get("page_break_before")) and not is_first_output and etype != "title"


def _copy_page_setup(section, page_cfg: Dict[str, Any]) -> None:
    if page_cfg.get("paper_size") == "A4":
        section.page_width = Cm(21.0)
        section.page_height = Cm(29.7)
    elif page_cfg.get("width") and page_cfg.get("height"):
        section.page_width = Cm(page_cfg["width"])
        section.page_height = Cm(page_cfg["height"])
    section.top_margin = Cm(page_cfg.get("top", 2.54))
    section.bottom_margin = Cm(page_cfg.get("bottom", 2.54))
    section.left_margin = Cm(page_cfg.get("left", 3.17))
    section.right_margin = Cm(page_cfg.get("right", 3.17))


def _is_english_abstract_start(etype: str, content: str) -> bool:
    normalized = content.strip()
    if re.match(r"^abstra(?:ct)?\s*($|[:锛氶敍?])", normalized, flags=re.IGNORECASE):
        return etype == "abstract"
    return etype == "abstract" and (
        normalized == "Abstract"
        or normalized.startswith("Abstract:")
        or normalized.startswith("Abstract：")
    )


def _is_english_title_candidate(etype: str, content: str) -> bool:
    text = content.strip()
    if etype not in {"title", "english_title"} or not text:
        return False
    return bool(text == "Title" or etype == "english_title" or (text.isascii() and len(text.split()) >= 3))


def _is_chinese_abstract_heading(content: str) -> bool:
    text = re.sub(r"\s+", "", content.strip())
    return text in {"\u6458\u8981", "\u6458\u8981\uff1a", "\u6458\u8981:"}


def _is_english_abstract_heading(content: str) -> bool:
    text = content.strip().rstrip(":：").strip().lower()
    return text == "abstract"


def _split_chinese_abstract_label(content: str) -> Tuple[bool, str]:
    text = content.strip()
    match = re.match(r"^\s*摘\s*要\s*[:：]\s*(.*)$", text, flags=re.DOTALL)
    if not match:
        return False, text
    return True, match.group(1).strip()


def _strip_english_abstract_heading(content: str) -> Tuple[str, str]:
    text = content.strip()
    match = re.match(r"^(abstra(?:ct)?)\s*[:：]?\s*(.*)$", text, flags=re.IGNORECASE | re.DOTALL)
    if not match:
        return "", text
    return "Abstract", match.group(2).strip()


def _is_keywords(content: str) -> bool:
    text = content.strip()
    return text.startswith(("\u5173\u952e\u8bcd", "Key words", "Keywords", "KEY WORDS", "Key Words"))


def _is_chinese_abstract_text(content: str) -> bool:
    text = content.strip()
    return (
        text.startswith("\u6458\u8981")
        or (bool(re.search(r"[\u4e00-\u9fff]", text)) and not _is_english_abstract_start("abstract", text))
        or "??" in text[:8]
        or "??" in text[:8]
    )


def _has_chinese_abstract_before(elements: List[Dict[str, Any]], position: int) -> bool:
    for elem in elements[:position]:
        content = (elem.get("content") or "").strip()
        if elem.get("element_type") == "abstract" and _is_chinese_abstract_text(content):
            return True
        if elem.get("element_type") == "keywords" and _is_chinese_keywords(content):
            return True
    return False


def _is_chinese_keywords(content: str) -> bool:
    text = content.strip().replace("**", "")
    return text.startswith("\u5173\u952e\u8bcd") or "???" in text[:12] or "???" in text[:12]


def _is_acknowledgements_heading(content: str) -> bool:
    return re.sub(r"\s+", "", content.strip()) in {"致谢", "致謝"}


def _is_conclusion_heading(content: str) -> bool:
    return re.sub(r"\s+", "", content.strip()) in {"\u7ed3\u8bba", "\u7d50\u8ad6"}


def _is_code_block_content(content: str) -> bool:
    text = content.strip()
    if "\n" not in text:
        return False
    code_markers = (
        " = ",
        "[]",
        "for ",
        "if ",
        "else",
        "return ",
        "append(",
        "parse_docx(",
        "local_model",
        "llm_",
        "doc_elements",
    )
    lines = [line for line in text.splitlines() if line.strip()]
    indented_lines = sum(1 for line in lines if line.startswith(("    ", "\t")))
    marker_hits = sum(1 for marker in code_markers if marker in text)
    return len(lines) >= 3 and (indented_lines >= 2 or marker_hits >= 2)


def _chapter_number_from_heading(etype: str, content: str, current: int) -> int:
    if etype != "heading1":
        return current
    text = content.strip()
    match = re.match(r"^([1-9]\d*)", text)
    if match:
        return int(match.group(1))
    match = re.match(r"^第\s*([一二三四五六七八九十]+)\s*章", text)
    if not match:
        return current
    chinese_digits = {
        "一": 1,
        "二": 2,
        "三": 3,
        "四": 4,
        "五": 5,
        "六": 6,
        "七": 7,
        "八": 8,
        "九": 9,
        "十": 10,
    }
    value = match.group(1)
    if value == "十":
        return 10
    if value.startswith("十"):
        return 10 + chinese_digits.get(value[-1], 0)
    if value.endswith("十"):
        return chinese_digits.get(value[0], 1) * 10
    if "十" in value:
        left, right = value.split("十", 1)
        return chinese_digits.get(left, 1) * 10 + chinese_digits.get(right, 0)
    return chinese_digits.get(value, current)


def _strip_existing_caption_number(content: str, prefix: str) -> str:
    text = content.strip()
    escaped_prefix = re.escape(prefix)
    patterns = [
        rf"^{escaped_prefix}\s*\d+\s*\D\s*\d+\s*",
        rf"^{escaped_prefix}\s*\d+\s*",
        r"^[\u56fe\u8868]\s*\d+\s*[-\u2014.]\s*\d+\s*",
        r"^[\u56fe\u8868]\s*\d+\s*",
        r"^(?:Fig\.?|Figure)\s*\d+\s*\D\s*\d+\s*",
        r"^(?:Fig\.?|Figure)\s*\d+\s*",
        r"^(?:Table|TABLE)\s*\d+\s*\D\s*\d+\s*",
        r"^(?:Table|TABLE)\s*\d+\s*",
        r"^\D{1,12}\d+\D+\d+\s*",
    ]
    for pattern in patterns:
        text = re.sub(pattern, "", text, flags=re.IGNORECASE)
    return text.lstrip(" .:：")


def _build_caption_text(prefix: str, chapter: int, index: int, content: str) -> str:
    description = _strip_existing_caption_number(content, prefix)
    return f"{prefix}{chapter}-{index} {description}".rstrip()


def _build_subfigure_label(index: int) -> str:
    return f"({chr(ord('a') + index)})"


def _build_formula_text(chapter: int, index: int, content: str) -> str:
    text = re.sub(r"\s*（式\s*\d+\s*[-—.]\s*\d+）\s*$", "", content.strip())
    return f"{text} （式{chapter}-{index}）".strip()


def _join_wrapped_lines(lines: List[str]) -> str:
    text = ""
    for line in lines:
        if not text:
            text = line
            continue
        prev = text[-1]
        curr = line[0] if line else ""
        if re.search(r"[\u4e00-\u9fff]$", prev) and re.search(r"^[\u4e00-\u9fff，。；：、？！）】》]", curr):
            text += line
        else:
            text += " " + line
    return text


def _normalize_content_for_output(etype: str, content: str) -> str:
    text = content.replace("\r\n", "\n").replace("\r", "\n").strip()
    if etype == "code_block":
        return "\n".join(line.rstrip() for line in text.splitlines()).strip()
    if etype in {"table", "figure", "formula", "toc"}:
        return text

    lines = [re.sub(r"[ \t]+", " ", line).strip() for line in text.splitlines()]
    lines = [line for line in lines if line]
    if not lines:
        return ""
    if etype in {"list_item", "reference"}:
        return "\n".join(lines)
    return _join_wrapped_lines(lines)


def _merge_front_matter_elements(elements: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """Normalize front matter without collapsing English abstract headings into body text."""
    merged: List[Dict[str, Any]] = []
    i = 0
    while i < len(elements):
        elem = dict(elements[i])
        merged.append(elem)
        i += 1

    for index, elem in enumerate(merged):
        content = (elem.get("content") or "").strip()
        translated = TITLE_TRANSLATIONS.get(content)
        if not translated and "智能文档结构化识别与自动排版系统" in content:
            translated = TITLE_TRANSLATIONS["基于大语言模型的智能文档结构化识别与自动排版系统设计与实现"]
        if translated:
            already_present = any((item.get("content") or "").strip() == translated for item in merged)
            if not already_present:
                insert_at = index + 1
                while insert_at < len(merged):
                    item_type = merged[insert_at].get("element_type")
                    item_content = (merged[insert_at].get("content") or "").strip()
                    if item_type == "keywords" and item_content.startswith("关键词"):
                        insert_at += 1
                        break
                    insert_at += 1
                merged.insert(insert_at, {"element_type": "english_title", "content": translated})
            break
    return merged


def _order_captions_for_academic(elements: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    ordered: List[Dict[str, Any]] = []
    index = 0
    while index < len(elements):
        current = elements[index]
        current_type = current.get("element_type")

        if current_type in {"table", "table_caption"}:
            block: List[Dict[str, Any]] = []
            while index < len(elements) and elements[index].get("element_type") in {"table", "table_caption"}:
                block.append(elements[index])
                index += 1
            captions = [item for item in block if item.get("element_type") == "table_caption"]
            tables = [item for item in block if item.get("element_type") == "table"]
            for table_pos, table in enumerate(tables):
                if table_pos < len(captions):
                    ordered.append(captions[table_pos])
                ordered.append(table)
            ordered.extend(captions[len(tables):])
            continue

        if current_type in {"figure", "figure_caption"}:
            block = []
            while index < len(elements) and elements[index].get("element_type") in {"figure", "figure_caption"}:
                block.append(elements[index])
                index += 1
            captions = [item for item in block if item.get("element_type") == "figure_caption"]
            figures = [item for item in block if item.get("element_type") == "figure"]
            for figure_pos, figure in enumerate(figures):
                ordered.append(figure)
                if figure_pos < len(captions):
                    ordered.append(captions[figure_pos])
            ordered.extend(captions[len(figures):])
            continue

        ordered.append(current)
        index += 1
    return ordered


def _normalize_element_for_academic_output(elem: Dict[str, Any], position: int) -> Dict[str, Any]:
    normalized = dict(elem)
    etype = normalized.get("element_type", "paragraph")
    content = (normalized.get("content") or "").strip()

    if _is_toc_element(etype, content):
        normalized["element_type"] = "toc"
        return normalized

    if _is_code_block_content(content):
        normalized["element_type"] = "code_block"
        return normalized

    if _is_conclusion_heading(content):
        normalized["element_type"] = "heading1"
        normalized["content"] = "\u7ed3\u8bba"
        return normalized

    if etype in {"paragraph", "unknown", "title"} and position == 0 and content and not content.startswith(("第", "1.", "1 ")):
        normalized["element_type"] = "title"
        return normalized

    has_chinese_abstract_label, chinese_abstract_body = _split_chinese_abstract_label(content)
    if has_chinese_abstract_label and chinese_abstract_body:
        normalized["element_type"] = "abstract"
        normalized["content"] = _ensure_chinese_abstract_label(chinese_abstract_body)
        return normalized

    english_heading, english_abstract_body = _strip_english_abstract_heading(content)
    if english_heading and english_abstract_body:
        normalized["element_type"] = "abstract"
        normalized["content"] = _ensure_english_abstract_label(english_abstract_body)
        return normalized

    if _is_chinese_abstract_heading(content):
        normalized["element_type"] = "abstract_heading"
        normalized["content"] = "摘要"
        return normalized

    if _is_english_abstract_heading(content):
        normalized["element_type"] = "english_abstract_heading"
        normalized["content"] = "Abstract"
        return normalized

    if _is_acknowledgements_heading(content):
        normalized["element_type"] = "acknowledgements_heading"
        normalized["content"] = "致谢"
        return normalized

    if content == "参考文献":
        normalized["element_type"] = "references_heading"
        return normalized

    if re.match(r"^\d+\.\d+\.\d+\s+", content):
        normalized["element_type"] = "heading3"
        return normalized

    if re.match(r"^\d+\.\d+\s+", content):
        normalized["element_type"] = "heading2"
        return normalized

    if re.match(r"^[1-8]\s{1,}.+", content):
        normalized["element_type"] = "heading1"
        normalized["content"] = re.sub(r"^([1-8])\s+", r"\1 ", content)
        return normalized

    if etype == "heading1":
        compact_heading = re.match(r"^([1-8])([^\d\.\s].+)$", content)
        if compact_heading:
            normalized["content"] = f"{compact_heading.group(1)} {compact_heading.group(2).strip()}"
            return normalized

    chapter_match = re.match(r"^第\s*([0-9一二三四五六七八九十]+)\s*章\s*(.+)$", content)
    if etype == "heading1" and chapter_match:
        normalized["content"] = f"{chapter_match.group(1)} {chapter_match.group(2).strip()}"
        return normalized

    return normalized


def _needs_academic_blank_after(etype: str, content: str, next_elem: Optional[Dict[str, Any]]) -> bool:
    if etype in {"title", "abstract", "keywords", "english_title", "references_heading", "acknowledgements_heading", "table", "figure"}:
        return False
    if etype == "reference":
        return False
    if not next_elem:
        return False
    next_content = (next_elem.get("content") or "").strip()
    if not next_content:
        return False
    if next_elem.get("element_type") in {"table", "figure"}:
        return False
    if etype not in {"paragraph", "list_item"}:
        return False
    next_type = next_elem.get("element_type")
    return False


def _insert_academic_front_matter_spacer(doc: Document, cfg: Dict[str, Any]) -> None:
    for _ in range(16):
        para = doc.add_paragraph()
        para.style = STYLE_NAMES.get("heading2", para.style.name)
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)
        para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        para.paragraph_format.line_spacing = Pt(22)
    _add_blank_paragraph(doc, cfg)


def _add_blank_paragraph(doc: Document, cfg: Dict[str, Any]) -> None:
    para = doc.add_paragraph()
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    para.paragraph_format.line_spacing = Pt(cfg.get("line_spacing", 22) if cfg.get("line_spacing", 22) > 10 else 22)


def _clean_keyword_text(text: str, english: bool = False) -> str:
    value = text.strip().replace("**", "")
    for prefix in ("关键词：", "关键词:", "Key words:", "Keywords:", "KEY WORDS:", "Key Words:"):
        if value.startswith(prefix):
            value = value[len(prefix):].strip()
            break
    value = value.strip(" ；;。")
    if english:
        parts = [part.strip(" ；;。") for part in re.split(r"[;；]", value) if part.strip(" ；;。")]
        return "; ".join(parts)
    parts = [part.strip(" ；;。") for part in re.split(r"[;；]", value) if part.strip(" ；;。")]
    return "；".join(parts)


def _ensure_chinese_abstract_label(content: str) -> str:
    text = content.strip()
    if text.startswith(("\u6458\u8981\uff1a", "\u6458\u8981:")):
        return text.replace("\u6458\u8981:", "\u6458\u8981\uff1a", 1)
    if text.startswith("\u6458\u8981"):
        value = text[len("\u6458\u8981"):].lstrip(" :\uff1a")
        return f"\u6458\u8981\uff1a{value}".rstrip()
    return f"\u6458\u8981\uff1a{text}".rstrip()


def _ensure_english_abstract_label(content: str) -> str:
    text = content.strip()
    match = re.match(r"^abstra(?:ct)?\s*[:\uff1a]?\s*(.*)$", text, flags=re.IGNORECASE | re.DOTALL)
    if match:
        value = match.group(1).strip()
        value = re.sub(r"\bpaper\b", "thesis", value, flags=re.IGNORECASE)
        return f"Abstract: {value}".rstrip()
    text = re.sub(r"\bpaper\b", "thesis", text, flags=re.IGNORECASE)
    return f"Abstract: {text}".rstrip()


def _add_labeled_run_paragraph(para, etype: str, content: str, cfg: Dict[str, Any]) -> None:
    if etype == "code_block":
        lines = content.splitlines()
        for index, line in enumerate(lines):
            if index:
                para.add_run().add_break(WD_BREAK.LINE)
            run = para.add_run(line.replace(" ", "\u00a0"))
            _set_font(
                run,
                font_cn=cfg.get("font", "宋体"),
                font_en=cfg.get("font_en", "Consolas"),
                size=cfg.get("size", 10.5),
                bold=cfg.get("bold", False),
                italic=cfg.get("italic", False),
                color_hex=cfg.get("color"),
            )
        return

    is_english = content.strip().startswith(("Key words:", "Keywords:", "KEY WORDS:", "Key Words:"))
    if etype == "keywords":
        label = "Key words: " if is_english else "关键词："
        value = _clean_keyword_text(content, english=is_english)
        label_run = para.add_run(label)
        _set_font(
            label_run,
            font_cn="黑体",
            font_en="Times New Roman",
            size=12,
            bold=is_english,
        )
        value_run = para.add_run(value)
        _set_font(
            value_run,
            font_cn="宋体",
            font_en="Times New Roman",
            size=12,
            bold=False,
        )
        return

    if etype == "abstract" and content.startswith(("摘要：", "摘要:")):
        label = "摘要：" if content.startswith("摘要：") else "摘要:"
        value = content[len(label):].strip()
        label_run = para.add_run(label)
        _set_font(label_run, font_cn="黑体", font_en="Times New Roman", size=12, bold=False)
        value_run = para.add_run(value)
        _set_font(value_run, font_cn="宋体", font_en="Times New Roman", size=12, bold=False)
        return

    if etype == "abstract" and content.startswith(("Abstract:", "Abstract：", "Abstra:", "Abstra：")):
        if content.startswith("Abstract:"):
            raw_label = "Abstract:"
        elif content.startswith("Abstract："):
            raw_label = "Abstract："
        elif content.startswith("Abstra:"):
            raw_label = "Abstra:"
        else:
            raw_label = "Abstra："
        label = "Abstract: "
        value = re.sub(r"\bpaper\b", "thesis", content[len(raw_label):].strip(), flags=re.IGNORECASE)
        label_run = para.add_run(label)
        _set_font(label_run, font_cn="宋体", font_en="Times New Roman", size=12, bold=True)
        value_run = para.add_run(value)
        _set_font(value_run, font_cn="宋体", font_en="Times New Roman", size=12, bold=False)
        return

    if etype == "english_title":
        run = para.add_run(content)
        _set_font(
            run,
            font_cn=cfg.get("font", "黑体"),
            font_en=cfg.get("font_en", "Times New Roman"),
            size=cfg.get("size", 24),
            bold=cfg.get("bold", False),
            italic=cfg.get("italic", False),
            color_hex=cfg.get("color"),
        )
        return

    for index, line in enumerate(content.splitlines()):
        if index:
            para.add_run().add_break(WD_BREAK.LINE)
        run = para.add_run(line)
        _set_font(
            run,
            font_cn=cfg.get("font", "宋体"),
            font_en=cfg.get("font_en", "Times New Roman"),
            size=cfg.get("size", 12),
            bold=cfg.get("bold", False),
            italic=cfg.get("italic", False),
            color_hex=cfg.get("color"),
        )


def _normalize_custom_rules(template: Dict[str, Any], custom_rules: Optional[Dict[str, Any]]) -> Dict[str, Any]:
    if not custom_rules:
        return template
    if "page" in custom_rules or "styles" in custom_rules:
        return apply_custom_template_rules(template, custom_rules)

    result = copy.deepcopy(template)
    for etype, rules in custom_rules.items():
        if isinstance(rules, dict) and etype in result.get("styles", {}):
            result["styles"][etype].update(rules)
    return result


def _effective_style_cfg(styles_map: Dict[str, Dict[str, Any]], etype: str) -> Dict[str, Any]:
    cfg = {**styles_map.get("paragraph", {}), **styles_map.get(etype, {})}
    if etype in {"heading2", "heading3", "heading4"}:
        cfg.pop("space_before", None)
        cfg.pop("space_after", None)
        cfg["space_before_lines"] = 0.5
        cfg["space_after_lines"] = 0.5
    if etype not in {"paragraph", "abstract"} and "first_line_indent_chars" not in styles_map.get(etype, {}):
        cfg["first_line_indent_chars"] = None
    if etype == "keywords":
        cfg["space_before"] = None
        cfg["space_after"] = None
        cfg["space_before_lines"] = 0.5
        cfg["space_after_lines"] = 0.5
        cfg["insert_blank_before"] = True
    if etype == "reference":
        cfg.pop("hang_indent", None)
        cfg["font"] = "宋体"
        cfg["font_en"] = "Times New Roman"
        cfg["size"] = 10.5
        cfg["space_before"] = 0
        cfg["space_after"] = 0
        cfg["first_line_indent"] = 0
        cfg["indent_left"] = 0
        cfg["line_spacing"] = 22
    if etype == "footer":
        cfg["size"] = 9
        cfg["space_before"] = 0
        cfg["space_after"] = 0
    return cfg


def generate_formatted_docx(
    elements: List[Dict[str, Any]],
    template_name: str = "academic",
    output_path: str = "output.docx",
    custom_rules: Optional[Dict[str, Any]] = None,
) -> str:
    """排版主入口：接收结构元素和模板名称，生成最终 Word 文件。"""
    # 预处理阶段：把分析阶段得到的“原始结构元素”整理成更适合排版的顺序和形态。
    # 例如合并中英文摘要前置信息、调整图表题位置、标记目录块。
    elements = _mark_detected_toc_block(elements)
    elements = _merge_front_matter_elements(elements)
    elements = _order_captions_for_academic(elements)

    # 模板阶段：内置模板直接读取；自定义模板以 academic 为底，再叠加用户规则。
    base_template = TEMPLATES["academic"] if template_name == "_custom" else get_template(template_name)
    template = _normalize_custom_rules(copy.deepcopy(base_template), custom_rules)

    # Word 文档初始化阶段：设置页面尺寸、页边距、样式库和前置部分页码。
    doc = Document()
    page_cfg = template.get("page", {})
    for section in doc.sections:
        _copy_page_setup(section, page_cfg)

    styles_map = template.get("styles", {})
    default_cfg = styles_map.get("paragraph", {})
    _configure_doc_styles(doc, styles_map)
    _restart_page_numbering(doc.sections[-1], 1, fmt="upperRoman")
    _configure_front_matter_footer(doc.sections[-1], styles_map)

    has_output = False
    body_section_started = False
    header_text = _first_document_title(elements)
    seen_chinese_abstract = False
    seen_english_abstract = False
    inserted_english_abstract_break = False
    pending_chinese_abstract_label = False
    pending_english_abstract_label = False
    seen_chinese_keywords = False
    seen_english_keywords = False
    in_acknowledgements = False
    in_references = False
    inserted_toc = False
    reference_num_id: Optional[int] = None
    current_chapter = 1
    table_counts: Dict[int, int] = {}
    figure_counts: Dict[int, int] = {}
    formula_counts: Dict[int, int] = {}

    # 主排版循环：每个结构元素根据 element_type 分流到标题、正文、图表、公式、参考文献等处理逻辑。
    # 这里是最终文档质量的核心位置，章节编号、图表编号、摘要分页和参考文献编号都在循环中维护。
    for position, raw_elem in enumerate(elements):
        elem = _normalize_element_for_academic_output(raw_elem, position)
        etype = elem.get("element_type", "paragraph")
        content = (elem.get("content") or "").strip()
        content = _normalize_content_for_output(etype, content)
        if not content:
            continue
        if etype == "abstract_heading":
            pending_chinese_abstract_label = True
            continue
        if etype == "english_abstract_heading":
            if not inserted_english_abstract_break and (seen_chinese_abstract or _has_chinese_abstract_before(elements, position)):
                doc.add_page_break()
                inserted_english_abstract_break = True
            pending_english_abstract_label = True
            continue
        if not body_section_started and etype in {"paragraph", "unknown"} and has_output:
            if not seen_chinese_keywords and _is_chinese_abstract_text(content):
                etype = "abstract"
                if not seen_chinese_abstract:
                    pending_chinese_abstract_label = True
            elif inserted_english_abstract_break and not seen_english_keywords:
                etype = "abstract"
                if not seen_english_abstract and not pending_english_abstract_label:
                    pending_english_abstract_label = True
        if in_acknowledgements and etype in {"paragraph", "unknown"}:
            etype = "acknowledgements"
        if in_references and etype in {"paragraph", "unknown", "list_item"}:
            etype = "reference"
        if etype == "references_heading":
            in_references = True
            in_acknowledgements = False
        if etype == "acknowledgements_heading":
            in_acknowledgements = True
            in_references = False
        current_chapter = _chapter_number_from_heading(etype, content, current_chapter)
        if etype == "table_caption":
            table_counts[current_chapter] = table_counts.get(current_chapter, 0) + 1
            content = _build_caption_text("\u8868", current_chapter, table_counts[current_chapter], content)
        elif etype == "figure_caption":
            figure_counts[current_chapter] = figure_counts.get(current_chapter, 0) + 1
            content = _build_caption_text("\u56fe", current_chapter, figure_counts[current_chapter], content)
        elif etype == "formula":
            formula_counts[current_chapter] = formula_counts.get(current_chapter, 0) + 1
            if not _is_omml_formula_content(content):
                formula_payload = _parse_formula_payload(content)
                formula_text = str(formula_payload.get("text") or content).strip()
                if formula_text.startswith("{") and formula_text.endswith("}"):
                    formula_text = "\u516c\u5f0f"
                content = _build_formula_text(current_chapter, formula_counts[current_chapter], formula_text)
        elif etype == "reference":
            content = re.sub(r"^\[\d+\]\s*", "", content).strip()
        next_elem = None
        for offset, candidate in enumerate(elements[position + 1:], start=position + 1):
            candidate = _normalize_element_for_academic_output(candidate, offset)
            if (candidate.get("content") or "").strip():
                next_elem = candidate
                break

        if etype == "abstract" and (pending_english_abstract_label or _is_english_abstract_start(etype, content)):
            if not inserted_english_abstract_break and (seen_chinese_abstract or _has_chinese_abstract_before(elements, position)):
                doc.add_page_break()
                inserted_english_abstract_break = True
            content = _ensure_english_abstract_label(content)
            pending_english_abstract_label = False
        elif etype == "abstract" and (pending_chinese_abstract_label or not seen_chinese_abstract):
            content = _ensure_chinese_abstract_label(content)
            pending_chinese_abstract_label = False

        if (
            etype == "title"
            and (seen_chinese_abstract or _has_chinese_abstract_before(elements, position))
            and _is_english_title_candidate(etype, content)
        ):
            etype = "english_title"

        cfg = _effective_style_cfg(styles_map, etype)
        if etype == "abstract" and content.startswith(("Abstract:", "Abstract：", "Abstra:", "Abstra：")):
            cfg = {
                **cfg,
                "space_before": 0,
                "space_after": 0,
                "space_before_lines": None,
                "space_after_lines": None,
                "insert_blank_before": False,
            }
        if etype == "keywords" and content.startswith(("Key words:", "Keywords:", "KEY WORDS:", "Key Words:")):
            cfg = {
                **cfg,
                "space_before": 0,
                "space_after": 0,
                "space_before_lines": None,
                "space_after_lines": None,
                "insert_blank_before": True,
                "first_line_indent": 0,
                "first_line_indent_chars": None,
                "indent_left": 0,
            }
        if (
            not inserted_english_abstract_break
            and (seen_chinese_abstract or _has_chinese_abstract_before(elements, position))
            and (
                _is_english_title_candidate(etype, content)
                or etype == "english_abstract_heading"
                or _is_english_abstract_start(etype, content)
            )
        ):
            doc.add_page_break()
            inserted_english_abstract_break = True

        if etype == "heading1" and cfg.get("page_break_before") and not body_section_started:
            if has_output:
                section = doc.add_section(WD_SECTION.NEW_PAGE)
                _copy_page_setup(section, page_cfg)
            else:
                section = doc.sections[-1]
            _restart_page_numbering(section, 1)
            _configure_section_header_footer(section, styles_map, header_text)
            body_section_started = True
        elif _should_insert_page_break(etype, cfg, not has_output):
            doc.add_page_break()
        if cfg.get("insert_blank_before") and has_output:
            _add_blank_paragraph(doc, cfg)

        if etype == "table":
            _add_table(doc, _parse_json_content(content), cfg)
            has_output = True
            continue
        if etype == "figure":
            figure_data = _parse_json_content(content)
            subfigure_label = figure_data.get("subfigure_label") or figure_data.get("label")
            if not subfigure_label and isinstance(figure_data.get("subfigure_index"), int):
                subfigure_label = _build_subfigure_label(figure_data["subfigure_index"])
            _add_figure(doc, figure_data, cfg, subfigure_label=subfigure_label)
            has_output = True
            continue
        if etype == "formula":
            _add_formula_paragraph(doc, content, cfg)
            has_output = True
            continue
        if etype == "toc":
            has_output = True
            continue

        para = doc.add_paragraph()
        style_name = STYLE_NAMES.get(etype) or STYLE_NAMES.get("paragraph")
        if etype == "keywords" and content.startswith(("Key words:", "Keywords:", "KEY WORDS:", "Key Words:")):
            style_name = None
        if style_name:
            para.style = style_name
        _apply_style(para, cfg)
        if (
            etype == "abstract"
            and content.startswith(("Abstract:", "Abstract：", "Abstra:", "Abstra："))
        ) or (
            etype == "keywords"
            and content.startswith(("Key words:", "Keywords:", "KEY WORDS:", "Key Words:"))
        ):
            _force_zero_paragraph_spacing(para)
            _force_no_paragraph_indent(para)
        if etype in {"figure_caption", "table_caption"}:
            para.paragraph_format.keep_together = True
            para.paragraph_format.keep_with_next = etype == "table_caption"
        if etype == "reference":
            if reference_num_id is None:
                reference_num_id = _ensure_reference_numbering(doc)
            _apply_reference_numbering(para, reference_num_id)

        _add_labeled_run_paragraph(para, etype, content, cfg)
        if etype == "abstract" and _is_chinese_abstract_text(content):
            seen_chinese_abstract = True
        if etype == "abstract" and inserted_english_abstract_break and not _is_chinese_abstract_text(content):
            seen_english_abstract = True
        if etype == "keywords" and _is_chinese_keywords(content):
            seen_chinese_abstract = True
            seen_chinese_keywords = True
        elif etype == "keywords" and content.startswith(("Key words:", "Keywords:", "KEY WORDS:", "Key Words:")):
            seen_english_keywords = True
        elif etype == "keywords" and inserted_english_abstract_break:
            pass
        elif _needs_academic_blank_after(etype, content, next_elem):
            _add_blank_paragraph(doc, cfg)
        has_output = True

    doc.save(output_path)
    return output_path
