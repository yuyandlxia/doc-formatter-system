"""本地文档结构分类器。

该分类器读取训练脚本生成的轻量 JSON 模型，优先在本地完成段落结构预测。
它不依赖深度学习框架，适合答辩现场离线演示，也能降低大模型调用成本。
"""

import json
import math
from pathlib import Path
from typing import Any, Dict, List, Optional

from app.core.config import settings


_MODEL: Optional[Dict[str, Any]] = None


async def analyze_structure_with_local_model(
    paragraphs: List[Dict[str, Any]],
) -> List[Dict[str, Any]]:
    """使用本地模型预测段落标签；模型缺失时使用启发式标签兜底。"""
    if not settings.USE_LOCAL_MODEL:
        return _fallback_classify(paragraphs)

    model = _load_model()
    if not model:
        return _fallback_classify(paragraphs)

    # 本地模型逐段预测，输出结构标签、置信度和候选标签分布。
    # documents.py 会根据置信度决定是否继续调用大模型兜底。
    return [_predict_one(model, p) for p in paragraphs]


def _load_model() -> Optional[Dict[str, Any]]:
    """从配置目录加载训练好的 JSON 模型，并做简单缓存。"""
    global _MODEL
    if _MODEL is not None:
        return _MODEL

    model_dir = Path(settings.LOCAL_MODEL_DIR)
    if not model_dir.is_absolute():
        model_dir = settings.BASE_DIR / model_dir
    model_path = model_dir / "model.json"
    if not model_path.exists():
        _MODEL = {}
        return None

    try:
        with open(model_path, "r", encoding="utf-8") as f:
            _MODEL = json.load(f)
    except Exception:
        _MODEL = {}
        return None
    return _MODEL


def _predict_one(model: Dict[str, Any], paragraph: Dict[str, Any]) -> Dict[str, Any]:
    """对单个段落执行朴素贝叶斯预测，并输出候选标签概率。"""
    labels = model.get("labels", [])
    vocab = model.get("vocab", {})
    class_log_prior = model.get("class_log_prior", {})
    feature_log_prob = model.get("feature_log_prob", {})
    unknown_log_prob = model.get("unknown_log_prob", {})

    if not labels:
        return _fallback_classify([paragraph])[0]

    # 训练和预测必须使用一致的特征格式，否则模型权重无法正确匹配。
    features = _extract_features(_format_input(paragraph))
    scores = {}
    for label in labels:
        score = float(class_log_prior.get(label, -20.0))
        probs = feature_log_prob.get(label, {})
        unknown = float(unknown_log_prob.get(label, -20.0))
        for feature, count in features.items():
            if feature in vocab:
                score += count * float(probs.get(feature, unknown))
        scores[label] = score

    best_label = max(scores, key=scores.get)
    probabilities = _softmax_probabilities(scores)
    confidence = _calibrate_confidence(
        raw_confidence=probabilities.get(best_label, 0.0),
        labels=labels,
        paragraph=paragraph,
        best_label=best_label,
    )
    confidence_scores = _calibrate_probabilities(probabilities, best_label, confidence)
    return {
        "index": paragraph["index"],
        "type": best_label,
        "confidence": confidence,
        "confidence_scores": confidence_scores,
        "source": "local_model",
    }


def _format_input(paragraph: Dict[str, Any]) -> str:
    """把段落样式和文本拼成训练阶段一致的特征输入。"""
    bold = "是" if paragraph.get("is_bold") else "否"
    italic = "是" if paragraph.get("is_italic") else "否"
    return (
        f"样式:{paragraph.get('style_name') or ''} "
        f"字号:{paragraph.get('font_size') or ''} "
        f"加粗:{bold} 斜体:{italic} "
        f"对齐:{paragraph.get('alignment') or ''} "
        f"内容:{paragraph.get('text') or ''}"
    )


def _extract_features(text: str) -> Dict[str, int]:
    """提取字符 1-3 gram 特征，适合中文短段落分类。"""
    normalized = "".join(text.lower().split())
    features: Dict[str, int] = {}
    for n in (1, 2, 3):
        if len(normalized) < n:
            continue
        for i in range(len(normalized) - n + 1):
            token = normalized[i : i + n]
            features[token] = features.get(token, 0) + 1
    return features


def _softmax_confidence(scores: Dict[str, float], best_label: str) -> float:
    """从各类别分数中取预测标签的 softmax 概率。"""
    return _softmax_probabilities(scores).get(best_label, 0.0)


def _softmax_probabilities(scores: Dict[str, float]) -> Dict[str, float]:
    """把对数分数转换为概率，先平移最大值避免指数溢出。"""
    if not scores:
        return {}
    best_score = max(scores.values())
    shifted = {
        label: math.exp(max(-60.0, score - best_score))
        for label, score in scores.items()
    }
    total = sum(shifted.values()) or 1.0
    return {
        label: max(0.0, min(1.0, round(value / total, 4)))
        for label, value in shifted.items()
    }


def _calibrate_probabilities(
    probabilities: Dict[str, float],
    best_label: str,
    best_confidence: float,
) -> Dict[str, float]:
    """校准候选标签概率，使最终标签分数与 confidence 保持一致。"""
    if not probabilities:
        return {best_label: best_confidence}

    raw_best = probabilities.get(best_label, 0.0)
    if best_confidence >= raw_best:
        probabilities[best_label] = best_confidence
        return dict(sorted(probabilities.items(), key=lambda item: item[1], reverse=True))

    remainder = max(0.0, 1.0 - best_confidence)
    other_total = sum(value for label, value in probabilities.items() if label != best_label)
    calibrated = {best_label: best_confidence}
    for label, value in probabilities.items():
        if label == best_label:
            continue
        calibrated[label] = round(remainder * (value / other_total), 4) if other_total else 0.0
    return dict(sorted(calibrated.items(), key=lambda item: item[1], reverse=True))


def _calibrate_confidence(
    raw_confidence: float,
    labels: List[str],
    paragraph: Dict[str, Any],
    best_label: str,
) -> float:
    """避免弱启动模型过度自信，从而阻断大模型兜底。"""
    confidence = raw_confidence
    if len(labels) < 3:
        confidence = min(confidence, 0.60)
    elif paragraph.get("heuristic_label") and paragraph.get("heuristic_label") != best_label:
        confidence = min(confidence, 0.80)
    return max(0.0, min(1.0, round(confidence, 4)))


def _fallback_classify(paragraphs: List[Dict[str, Any]]) -> List[Dict[str, Any]]:
    """没有本地模型时，直接复用解析阶段的启发式标签。"""
    return [
        {
            "index": p["index"],
            "type": p.get("heuristic_label", "paragraph"),
            "confidence": 0.6,
            "confidence_scores": {p.get("heuristic_label", "paragraph"): 0.6},
            "source": "heuristic",
        }
        for p in paragraphs
    ]
