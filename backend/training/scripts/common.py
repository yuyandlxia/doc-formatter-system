"""本地结构分类训练脚本的公共工具。

这里集中放 JSONL 读写、文本特征提取、朴素贝叶斯训练、预测和评估函数。
训练脚本保持轻量，是为了答辩现场不用安装额外机器学习框架也能复现实验。
"""

import json
import math
import random
from collections import Counter, defaultdict
from pathlib import Path
from typing import Dict, Iterable, List


LABELS = [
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
    "table_caption",
    "figure_caption",
    "reference",
    "header",
    "footer",
    "unknown",
]


def read_jsonl(path: Path) -> List[dict]:
    """读取 JSONL 数据；文件不存在时返回空列表，方便脚本串联运行。"""
    if not path.exists():
        return []
    rows = []
    with open(path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line:
                rows.append(json.loads(line))
    return rows


def write_jsonl(path: Path, rows: Iterable[dict]) -> None:
    """写入 JSONL 数据，并自动创建父目录。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        for row in rows:
            f.write(json.dumps(row, ensure_ascii=False) + "\n")


def dump_json(path: Path, data: dict) -> None:
    """写入缩进后的 JSON 文件，便于直接检查训练产物。"""
    path.parent.mkdir(parents=True, exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def load_json(path: Path) -> dict:
    """读取 JSON 文件。"""
    with open(path, "r", encoding="utf-8") as f:
        return json.load(f)


def format_input(row: dict) -> str:
    """把段落文本和样式特征拼成统一训练输入。"""
    bold = "是" if row.get("is_bold") else "否"
    italic = "是" if row.get("is_italic") else "否"
    return (
        f"样式:{row.get('style_name') or ''} "
        f"字号:{row.get('font_size') or ''} "
        f"加粗:{bold} 斜体:{italic} "
        f"对齐:{row.get('alignment') or ''} "
        f"内容:{row.get('text') or ''}"
    )


def extract_features(text: str) -> Counter:
    """提取字符 1-3 gram 特征，适合中文段落短文本分类。"""
    normalized = "".join(text.lower().split())
    features = Counter()
    for n in (1, 2, 3):
        if len(normalized) < n:
            continue
        for i in range(len(normalized) - n + 1):
            features[normalized[i : i + n]] += 1
    return features


def train_multinomial_nb(rows: List[dict], alpha: float = 1.0) -> dict:
    """训练一个字符 n-gram 多项式朴素贝叶斯分类器。"""
    label_counts = Counter(row["label"] for row in rows)
    labels = sorted(label_counts)
    total_docs = len(rows)
    feature_counts: Dict[str, Counter] = defaultdict(Counter)
    total_features = Counter()
    vocab = set()

    for row in rows:
        label = row["label"]
        features = extract_features(format_input(row))
        feature_counts[label].update(features)
        total_features[label] += sum(features.values())
        vocab.update(features)

    vocab = sorted(vocab)
    vocab_size = max(1, len(vocab))
    class_log_prior = {
        label: math.log(label_counts[label] / total_docs) for label in labels
    }
    feature_log_prob = {}
    unknown_log_prob = {}

    for label in labels:
        denominator = total_features[label] + alpha * vocab_size
        unknown_log_prob[label] = math.log(alpha / denominator)
        feature_log_prob[label] = {
            feature: math.log((feature_counts[label][feature] + alpha) / denominator)
            for feature in vocab
        }

    return {
        "model_type": "char_ngram_multinomial_nb",
        "labels": labels,
        "vocab": {feature: idx for idx, feature in enumerate(vocab)},
        "class_log_prior": class_log_prior,
        "feature_log_prob": feature_log_prob,
        "unknown_log_prob": unknown_log_prob,
        "alpha": alpha,
    }


def predict(model: dict, row: dict) -> dict:
    """使用训练好的 JSON 模型预测单条段落样本。"""
    labels = model["labels"]
    features = extract_features(format_input(row))
    scores = {}
    for label in labels:
        score = float(model["class_log_prior"].get(label, -20.0))
        probs = model["feature_log_prob"].get(label, {})
        unknown = float(model["unknown_log_prob"].get(label, -20.0))
        for feature, count in features.items():
            if feature in model["vocab"]:
                score += count * float(probs.get(feature, unknown))
        scores[label] = score

    best_label = max(scores, key=scores.get)
    best_score = scores[best_label]
    confidence = 1.0 / sum(math.exp(max(-60.0, score - best_score)) for score in scores.values())
    return {"label": best_label, "confidence": round(confidence, 4), "scores": scores}


def classification_metrics(rows: List[dict], predictions: List[str]) -> dict:
    """计算准确率、宏平均 F1 和各标签 precision/recall/f1。"""
    labels = sorted(set([row["label"] for row in rows] + predictions))
    total = len(rows)
    correct = sum(1 for row, pred in zip(rows, predictions) if row["label"] == pred)
    per_label = {}

    for label in labels:
        tp = sum(1 for row, pred in zip(rows, predictions) if row["label"] == label and pred == label)
        fp = sum(1 for row, pred in zip(rows, predictions) if row["label"] != label and pred == label)
        fn = sum(1 for row, pred in zip(rows, predictions) if row["label"] == label and pred != label)
        precision = tp / (tp + fp) if tp + fp else 0.0
        recall = tp / (tp + fn) if tp + fn else 0.0
        f1 = 2 * precision * recall / (precision + recall) if precision + recall else 0.0
        per_label[label] = {
            "precision": round(precision, 4),
            "recall": round(recall, 4),
            "f1": round(f1, 4),
            "support": sum(1 for row in rows if row["label"] == label),
        }

    macro_f1 = sum(item["f1"] for item in per_label.values()) / len(per_label) if per_label else 0.0
    return {
        "accuracy": round(correct / total, 4) if total else 0.0,
        "macro_f1": round(macro_f1, 4),
        "samples": total,
        "labels": labels,
        "per_label": per_label,
    }


def split_rows(rows: List[dict], seed: int = 42) -> Dict[str, List[dict]]:
    """按标签分层切分 train/dev/test，减少小样本标签被完全切走的概率。"""
    by_label = defaultdict(list)
    for row in rows:
        by_label[row["label"]].append(row)

    rng = random.Random(seed)
    result = {"train": [], "dev": [], "test": []}
    for label_rows in by_label.values():
        rng.shuffle(label_rows)
        n = len(label_rows)
        if n < 3:
            result["train"].extend(label_rows)
            continue
        test_n = max(1, round(n * 0.15))
        dev_n = max(1, round(n * 0.15))
        result["test"].extend(label_rows[:test_n])
        result["dev"].extend(label_rows[test_n : test_n + dev_n])
        result["train"].extend(label_rows[test_n + dev_n :])

    for key in result:
        rng.shuffle(result[key])
    return result
