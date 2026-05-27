"""大模型结构识别服务。

当本地分类器置信度不足时，本模块把少量低置信段落交给大模型做语义兜底，
并把输出统一成后端可入库的结构标签、置信度和候选分数。
"""

import json
from typing import Any, Dict, List

from openai import AsyncOpenAI

from app.core.config import settings


ELEMENT_TYPES = [
    "title",
    "author",
    "affiliation",
    "date",
    "abstract",
    "keywords",
    "heading1",
    "heading2",
    "heading3",
    "heading4",
    "paragraph",
    "list_item",
    "formula",
    "table",
    "figure",
    "table_caption",
    "figure_caption",
    "reference",
    "header",
    "footer",
    "toc",
    "unknown",
]

SYSTEM_PROMPT = """你是专业的中文学术文档结构分析专家。你的任务是对给定的 Word 段落进行语义结构分类，为每个段落输出一个结构标签。
可用标签：
- title: 文档主标题
- author: 作者姓名
- affiliation: 作者单位或机构
- date: 日期
- abstract: 摘要正文
- keywords: 关键词
- heading1: 一级标题
- heading2: 二级标题
- heading3: 三级标题
- heading4: 四级标题
- paragraph: 正文段落
- list_item: 列表项
- formula: 公式
- table: 表格本体
- figure: 图片本体
- table_caption: 表格标题或表注
- figure_caption: 图片标题或图注
- reference: 参考文献条目
- header: 页眉
- footer: 页脚
- unknown: 无法判断

只返回 JSON 数组，不要返回解释文字。数组元素格式如下：
{"index": 段落序号, "type": "标签", "confidence": 0.0到1.0之间的置信度}
"""

SYSTEM_PROMPT += """
同时为每个结果返回 confidence_scores。confidence_scores 是候选标签到概率的对象，
尽量包含排名前 3 的候选标签，并保证最终 type 对应的分数与 confidence 一致。
"""


async def analyze_structure_with_llm(
    paragraphs: List[Dict[str, Any]],
    batch_size: int = 30,
) -> List[Dict[str, Any]]:
    """批量调用大模型识别段落结构；接口异常时退回规则分类，保证流程可继续。"""
    if not settings.OPENAI_API_KEY:
        return _fallback_classify(paragraphs)

    client = AsyncOpenAI(
        api_key=settings.OPENAI_API_KEY,
        base_url=settings.OPENAI_BASE_URL,
    )

    all_results: List[Dict[str, Any]] = []
    for i in range(0, len(paragraphs), batch_size):
        batch = paragraphs[i : i + batch_size]
        try:
            response = await client.chat.completions.create(
                model=settings.OPENAI_MODEL,
                messages=[
                    {"role": "system", "content": SYSTEM_PROMPT},
                    {"role": "user", "content": _format_batch_for_llm(batch)},
                ],
                temperature=0.1,
            )
            raw = (response.choices[0].message.content or "").strip()
            parsed = _parse_json_response(raw)
            all_results.extend(_normalize_results(parsed, batch))
        except Exception:
            # 答辩现场网络或 Key 不稳定时，不能让分析流程中断。
            all_results.extend(_fallback_classify(batch))

    return all_results


def _format_batch_for_llm(batch: List[Dict[str, Any]]) -> str:
    """把段落文本和 Word 样式特征组织成模型更容易理解的 JSON 输入。"""
    lines = []
    for p in batch:
        hint = p.get("heuristic_label", "")
        style = p.get("style_name", "")
        text = p.get("text", "")[:300]
        lines.append(f"[{p['index']}] 预标注:{hint} 样式:{style} 文本:{text}")
    return "\n".join(lines)


def _parse_json_response(raw: str):
    """兼容模型返回 Markdown 代码块包裹 JSON 的情况。"""
    if raw.startswith("```"):
        lines = raw.splitlines()
        raw = "\n".join(lines[1:-1] if lines and lines[-1].strip() == "```" else lines[1:])
    return json.loads(raw)


def _normalize_results(parsed, batch: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """清洗模型返回值，限制标签范围并补齐置信度。"""
    if isinstance(parsed, dict):
        values = list(parsed.values())
        items = parsed.get("results", parsed.get("data", values[0] if values and isinstance(values[0], list) else []))
    else:
        items = parsed

    batch_indexes = {p["index"] for p in batch}
    normalized = []
    for item in items if isinstance(items, list) else []:
        if not isinstance(item, dict):
            continue
        index = item.get("index")
        etype = item.get("type")
        if index not in batch_indexes or etype not in ELEMENT_TYPES:
            continue
        try:
            confidence = float(item.get("confidence", 0.7))
        except (TypeError, ValueError):
            confidence = 0.7
        confidence = max(0.0, min(1.0, confidence))
        normalized.append(
            {
                "index": index,
                "type": etype,
                "confidence": confidence,
                "confidence_scores": _normalize_confidence_scores(
                    item.get("confidence_scores"),
                    etype,
                    confidence,
                ),
            }
        )

    returned = {item["index"] for item in normalized}
    for fallback in _fallback_classify([p for p in batch if p["index"] not in returned]):
        normalized.append(fallback)

    return normalized


def _fallback_classify(paragraphs: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """使用启发式标签构造兜底结果。"""
    return [
        {
            "index": p["index"],
            "type": p.get("heuristic_label", "paragraph"),
            "confidence": 0.6,
            "confidence_scores": {p.get("heuristic_label", "paragraph"): 0.6},
        }
        for p in paragraphs
    ]


def _normalize_confidence_scores(raw, etype: str, confidence: float) -> Dict[str, float]:
    """标准化候选标签概率，过滤不合法标签并确保最终标签存在。"""
    scores: Dict[str, float] = {}
    if isinstance(raw, dict):
        for label, value in raw.items():
            if label not in ELEMENT_TYPES:
                continue
            try:
                scores[label] = max(0.0, min(1.0, round(float(value), 4)))
            except (TypeError, ValueError):
                continue

    if not scores:
        scores[etype] = confidence
    else:
        scores[etype] = max(scores.get(etype, 0.0), confidence)

    return dict(sorted(scores.items(), key=lambda item: item[1], reverse=True))
