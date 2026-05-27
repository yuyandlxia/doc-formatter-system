"""训练轻量 CDLA 版面区域基线。

模型只使用 bbox 几何特征和高斯质心分类器，速度快、无额外依赖；
用于论文中展示“可复现的版面分析扩展实验”。
"""
import argparse
import math
import sys
from collections import Counter, defaultdict
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parents[2]))

from training.scripts.common import classification_metrics, dump_json, read_jsonl  # noqa: E402


FEATURES = [
    "x",
    "y",
    "w",
    "h",
    "center_x",
    "center_y",
    "area",
    "aspect",
]


def main() -> None:
    """命令行入口：训练几何基线并在验证集上评估。"""
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-dir", type=Path, default=Path("backend/training/data/cdla_regions"))
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("backend/training/checkpoints/cdla-layout-baseline"),
    )
    args = parser.parse_args()

    train_rows = read_jsonl(args.data_dir / "train.jsonl")
    val_rows = read_jsonl(args.data_dir / "val.jsonl")
    if not train_rows:
        raise SystemExit("no CDLA region samples found; run prepare_cdla_regions.py first")

    model = train_centroid_model(train_rows)
    predictions = [predict(model, row) for row in val_rows]
    metrics = classification_metrics(val_rows, predictions)
    metrics["test_samples"] = metrics.pop("samples")

    args.output_dir.mkdir(parents=True, exist_ok=True)
    dump_json(args.output_dir / "model.json", model)
    dump_json(args.output_dir / "metrics.json", metrics)
    dump_json(
        args.output_dir / "training_config.json",
        {
            "model_type": "cdla_bbox_gaussian_centroid",
            "features": FEATURES,
            "train_samples": len(train_rows),
            "val_samples": len(val_rows),
            "label_counts": dict(Counter(row["label"] for row in train_rows)),
        },
    )
    print(
        f"trained CDLA bbox baseline: accuracy={metrics['accuracy']} "
        f"macro_f1={metrics['macro_f1']} val_samples={metrics['test_samples']}"
    )


def row_features(row: dict) -> list:
    """从区域样本中提取归一化位置、面积和宽高比特征。"""
    x, y, w, h = [float(v) for v in row["bbox_norm"]]
    area = float(row["area_ratio"])
    aspect = w / h if h else 0.0
    return [x, y, w, h, x + w / 2, y + h / 2, area, min(aspect, 20.0)]


def train_centroid_model(rows: list) -> dict:
    """按标签统计均值/方差，构造高斯质心分类器。"""
    grouped = defaultdict(list)
    for row in rows:
        grouped[row["label"]].append(row_features(row))

    labels = sorted(grouped)
    priors = {}
    means = {}
    variances = {}
    total = len(rows)
    for label, vectors in grouped.items():
        priors[label] = len(vectors) / total
        means[label] = [sum(vector[i] for vector in vectors) / len(vectors) for i in range(len(FEATURES))]
        variances[label] = []
        for i in range(len(FEATURES)):
            mean = means[label][i]
            variance = sum((vector[i] - mean) ** 2 for vector in vectors) / len(vectors)
            variances[label].append(max(variance, 1e-6))
    return {
        "model_type": "cdla_bbox_gaussian_centroid",
        "features": FEATURES,
        "labels": labels,
        "priors": priors,
        "means": means,
        "variances": variances,
    }


def predict(model: dict, row: dict) -> str:
    """根据高斯似然和类别先验预测区域标签。"""
    vector = row_features(row)
    best_label = None
    best_score = -float("inf")
    for label in model["labels"]:
        score = math.log(model["priors"][label])
        for value, mean, variance in zip(vector, model["means"][label], model["variances"][label]):
            score += -0.5 * math.log(2 * math.pi * variance)
            score += -((value - mean) ** 2) / (2 * variance)
        if score > best_score:
            best_score = score
            best_label = label
    return best_label or "paragraph"


if __name__ == "__main__":
    main()
