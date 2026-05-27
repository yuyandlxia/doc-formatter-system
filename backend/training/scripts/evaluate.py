"""评估本地段落结构分类器。"""
import argparse
import sys
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parents[2]))

from training.scripts.common import classification_metrics, dump_json, load_json, predict, read_jsonl  # noqa: E402


def main() -> None:
    """命令行入口：加载测试集和模型，计算准确率与 F1 指标。"""
    parser = argparse.ArgumentParser()
    parser.add_argument("--data", type=Path, default=Path("backend/training/data/test.jsonl"))
    parser.add_argument(
        "--model-dir",
        type=Path,
        default=Path("backend/training/checkpoints/doc-structure-classifier"),
    )
    args = parser.parse_args()

    rows = read_jsonl(args.data)
    model = load_json(args.model_dir / "model.json")
    predictions = [predict(model, row)["label"] for row in rows]
    metrics = classification_metrics(rows, predictions)
    metrics["test_samples"] = metrics.pop("samples")
    dump_json(args.model_dir / "metrics.json", metrics)
    print(
        f"accuracy={metrics['accuracy']} macro_f1={metrics['macro_f1']} "
        f"test_samples={metrics['test_samples']}"
    )


if __name__ == "__main__":
    main()
