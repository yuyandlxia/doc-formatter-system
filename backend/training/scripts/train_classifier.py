"""训练本地段落结构分类器。

读取 prepare_dataset.py 生成的 train.jsonl，训练一个无外部依赖的字符 n-gram
朴素贝叶斯模型，并保存为后端可直接加载的 JSON 文件。
"""
import argparse
import shutil
import sys
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parents[2]))

from training.scripts.common import dump_json, read_jsonl, train_multinomial_nb  # noqa: E402


def main() -> None:
    """命令行入口：加载训练集、训练模型、保存模型配置。"""
    parser = argparse.ArgumentParser()
    parser.add_argument("--data-dir", type=Path, default=Path("backend/training/data"))
    parser.add_argument(
        "--output-dir",
        type=Path,
        default=Path("backend/training/checkpoints/doc-structure-classifier"),
    )
    parser.add_argument("--alpha", type=float, default=1.0)
    args = parser.parse_args()

    train_rows = read_jsonl(args.data_dir / "train.jsonl")
    if not train_rows:
        raise SystemExit("no training samples found; run export_labeled_data.py and prepare_dataset.py first")

    model = train_multinomial_nb(train_rows, alpha=args.alpha)
    args.output_dir.mkdir(parents=True, exist_ok=True)
    dump_json(args.output_dir / "model.json", model)
    if (args.data_dir / "label_map.json").exists():
        shutil.copyfile(args.data_dir / "label_map.json", args.output_dir / "label_map.json")

    dump_json(
        args.output_dir / "training_config.json",
        {
            "model_type": model["model_type"],
            "alpha": args.alpha,
            "train_samples": len(train_rows),
            "feature_count": len(model["vocab"]),
            "labels": model["labels"],
        },
    )
    print(f"trained {model['model_type']} with {len(train_rows)} samples -> {args.output_dir}")


if __name__ == "__main__":
    main()
