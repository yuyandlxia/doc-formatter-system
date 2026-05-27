"""清洗标注数据并切分训练集/验证集/测试集。"""
import argparse
import sys
from collections import Counter
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parents[2]))

from training.scripts.common import LABELS, dump_json, read_jsonl, split_rows, write_jsonl  # noqa: E402


def main() -> None:
    """命令行入口：读取导出的标注样本，过滤异常标签并生成数据集。"""
    parser = argparse.ArgumentParser()
    parser.add_argument("--input", type=Path, default=Path("backend/training/data/processed/labeled.jsonl"))
    parser.add_argument("--data-dir", type=Path, default=Path("backend/training/data"))
    parser.add_argument("--min-label-count", type=int, default=1)
    parser.add_argument("--seed", type=int, default=42)
    args = parser.parse_args()

    # 只保留有文本且标签在系统枚举范围内的样本。
    rows = []
    for row in read_jsonl(args.input):
        text = (row.get("text") or "").strip()
        label = (row.get("label") or "").strip()
        if not text or label not in LABELS:
            continue
        row["text"] = text
        row["label"] = label
        rows.append(row)

    counts = Counter(row["label"] for row in rows)
    for row in rows:
        if counts[row["label"]] < args.min_label_count:
            row["label"] = "unknown"

    splits = split_rows(rows, seed=args.seed)
    for name, split in splits.items():
        write_jsonl(args.data_dir / f"{name}.jsonl", split)

    labels = sorted(set(row["label"] for row in rows))
    label_map = {
        "id2label": {str(i): label for i, label in enumerate(labels)},
        "label2id": {label: i for i, label in enumerate(labels)},
        "label_counts": dict(Counter(row["label"] for row in rows)),
    }
    dump_json(args.data_dir / "label_map.json", label_map)
    print(
        f"prepared {len(rows)} samples "
        f"(train={len(splits['train'])}, dev={len(splits['dev'])}, test={len(splits['test'])})"
    )


if __name__ == "__main__":
    main()
