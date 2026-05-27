"""从 CDLA 区域样本中构建参考版面画像。

该画像用于和项目导出的 Word 渲染页面做分布与几何位置对比。
"""
import argparse
import math
import sys
from collections import Counter, defaultdict
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parents[2]))

from training.scripts.common import dump_json, read_jsonl  # noqa: E402


FEATURES = ("x", "y", "w", "h", "center_x", "center_y", "area", "aspect")


def main() -> None:
    """命令行入口：读取 CDLA 区域样本并保存统计画像。"""
    parser = argparse.ArgumentParser()
    parser.add_argument(
        "--data",
        type=Path,
        default=Path("backend/training/data/cdla_regions/train.jsonl"),
        help="CDLA region JSONL produced by prepare_cdla_regions.py",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("backend/training/checkpoints/cdla-layout-baseline/profile.json"),
    )
    args = parser.parse_args()

    rows = read_jsonl(args.data)
    if not rows:
        raise SystemExit("no CDLA samples found; run prepare_cdla_regions.py first")

    profile = build_profile(rows)
    dump_json(args.output, profile)
    print(f"built CDLA layout profile from {len(rows)} regions -> {args.output}")


def build_profile(rows: list[dict]) -> dict:
    """统计每类区域的频率、均值和标准差。"""
    label_counts = Counter(row["label"] for row in rows)
    total = sum(label_counts.values()) or 1
    grouped: dict[str, list[list[float]]] = defaultdict(list)

    for row in rows:
        grouped[row["label"]].append(row_features(row))

    label_stats = {}
    for label, vectors in grouped.items():
        means = [
            sum(vector[i] for vector in vectors) / len(vectors)
            for i in range(len(FEATURES))
        ]
        stds = []
        for i, mean in enumerate(means):
            variance = sum((vector[i] - mean) ** 2 for vector in vectors) / len(vectors)
            stds.append(math.sqrt(max(variance, 1e-9)))
        label_stats[label] = {
            "count": label_counts[label],
            "frequency": round(label_counts[label] / total, 6),
            "mean": dict(zip(FEATURES, means)),
            "std": dict(zip(FEATURES, stds)),
        }

    return {
        "profile_type": "cdla_region_layout_profile",
        "sample_count": total,
        "labels": sorted(label_counts),
        "label_frequency": {
            label: round(count / total, 6)
            for label, count in sorted(label_counts.items())
        },
        "label_stats": label_stats,
    }


def row_features(row: dict) -> list[float]:
    x, y, w, h = [float(value) for value in row["bbox_norm"]]
    area = float(row["area_ratio"])
    aspect = min(w / h, 20.0) if h else 0.0
    return [x, y, w, h, x + w / 2, y + h / 2, area, aspect]


if __name__ == "__main__":
    main()
