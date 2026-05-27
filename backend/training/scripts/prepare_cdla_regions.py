"""将 CDLA 的 LabelMe 标注转换为区域级 JSONL 样本。

每条样本对应一个版面区域，只包含 bbox 几何特征，不包含 OCR 文本；
它用于论文中的扩展实验，不参与 Word 主流程。
"""
import argparse
import json
import sys
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parents[2]))

from training.scripts.common import dump_json, write_jsonl  # noqa: E402


LABEL_MAP = {
    "Text": "paragraph",
    "Title": "title",
    "Figure": "figure",
    "Figure caption": "figure_caption",
    "Table": "table",
    "Table caption": "table_caption",
    "Header": "header",
    "Footer": "footer",
    "Reference": "reference",
    "Equation": "formula",
}


def main() -> None:
    """命令行入口：遍历 CDLA train/val 标注并输出区域样本。"""
    parser = argparse.ArgumentParser()
    parser.add_argument("--cdla-dir", type=Path, default=Path("CDLA_DATASET"))
    parser.add_argument("--output-dir", type=Path, default=Path("backend/training/data/cdla_regions"))
    args = parser.parse_args()

    all_labels = set()
    total = 0
    for split in ("train", "val"):
        rows = []
        for ann_path in sorted((args.cdla_dir / split).glob("*.json")):
            with open(ann_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            width = int(data.get("imageWidth") or 0)
            height = int(data.get("imageHeight") or 0)
            image_path = str((args.cdla_dir / split / data.get("imagePath", ann_path.with_suffix(".jpg").name)).as_posix())
            if not width or not height:
                continue
            for shape in data.get("shapes", []):
                source_label = shape.get("label")
                label = LABEL_MAP.get(source_label)
                if not label:
                    continue
                points = shape.get("points") or []
                if len(points) < 2:
                    continue
                xs = [float(p[0]) for p in points]
                ys = [float(p[1]) for p in points]
                x1, x2 = max(0.0, min(xs)), min(float(width), max(xs))
                y1, y2 = max(0.0, min(ys)), min(float(height), max(ys))
                if x2 <= x1 or y2 <= y1:
                    continue
                region_width = x2 - x1
                region_height = y2 - y1
                row = {
                    "image": image_path,
                    "annotation": str(ann_path.as_posix()),
                    "page_width": width,
                    "page_height": height,
                    "bbox": [x1, y1, region_width, region_height],
                    "bbox_norm": [
                        x1 / width,
                        y1 / height,
                        region_width / width,
                        region_height / height,
                    ],
                    "area_ratio": (region_width * region_height) / (width * height),
                    "label": label,
                    "source_label": source_label,
                }
                rows.append(row)
                all_labels.add(label)
        write_jsonl(args.output_dir / f"{split}.jsonl", rows)
        total += len(rows)
        print(f"{split}: {len(rows)} regions")

    labels = sorted(all_labels)
    dump_json(
        args.output_dir / "label_map.json",
        {
            "id2label": {str(i): label for i, label in enumerate(labels)},
            "label2id": {label: i for i, label in enumerate(labels)},
            "source_label_map": LABEL_MAP,
        },
    )
    print(f"total: {total} regions -> {args.output_dir}")


if __name__ == "__main__":
    main()
