"""将项目渲染页面与 CDLA 版面基线进行对比。

输入是由格式化 DOCX 渲染出的页面图片目录。脚本会分割可见墨迹区域，
用 CDLA bbox 基线分类，再与 CDLA 参考画像比较分布和几何偏移。
"""
import argparse
import json
import math
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path
from typing import Iterable

from PIL import Image, ImageDraw

sys.path.append(str(Path(__file__).resolve().parents[2]))

from training.scripts.common import dump_json, load_json  # noqa: E402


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

LABEL_COLOR = {
    "paragraph": "#2f80ed",
    "title": "#eb5757",
    "header": "#27ae60",
    "footer": "#9b51e0",
    "figure": "#f2994a",
    "figure_caption": "#f2c94c",
    "table": "#00a3a3",
    "table_caption": "#56ccf2",
    "reference": "#828282",
    "formula": "#bb6bd9",
}


def main() -> None:
    """命令行入口：分割页面、预测区域、生成对比报告。"""
    parser = argparse.ArgumentParser()
    parser.add_argument("--pages-dir", type=Path, required=True, help="Directory containing rendered page PNG/JPG files")
    parser.add_argument(
        "--model-dir",
        type=Path,
        default=Path("backend/training/checkpoints/cdla-layout-baseline"),
    )
    parser.add_argument(
        "--profile",
        type=Path,
        default=Path("backend/training/checkpoints/cdla-layout-baseline/profile.json"),
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=Path("backend/outputs/cdla_layout_compare/report.json"),
    )
    parser.add_argument("--annotate", action="store_true", help="Save page images with predicted CDLA labels")
    parser.add_argument("--max-pages", type=int, default=0, help="Limit pages for quick experiments; 0 means all pages")
    args = parser.parse_args()

    model = load_json(args.model_dir / "model.json")
    if not args.profile.exists():
        raise SystemExit(
            f"missing CDLA profile: {args.profile}; run build_cdla_layout_profile.py first"
        )
    profile = load_json(args.profile)

    page_paths = list_page_images(args.pages_dir)
    if args.max_pages:
        page_paths = page_paths[: args.max_pages]
    if not page_paths:
        raise SystemExit(f"no page images found in {args.pages_dir}")

    regions = []
    annotated_dir = args.output.parent / "annotated_pages"
    if args.annotate:
        annotated_dir.mkdir(parents=True, exist_ok=True)

    for page_number, page_path in enumerate(page_paths, start=1):
        page_regions = segment_page(page_path)
        for region in page_regions:
            label, confidence = predict(model, region)
            region.update(
                {
                    "page": page_number,
                    "image": str(page_path.as_posix()),
                    "predicted_label": label,
                    "confidence": confidence,
                }
            )
        regions.extend(page_regions)
        if args.annotate:
            save_annotation(page_path, page_regions, annotated_dir / page_path.name)

    report = build_report(regions, profile, page_count=len(page_paths), pages_dir=args.pages_dir)
    if args.annotate:
        report["annotated_pages_dir"] = str(annotated_dir.as_posix())
    dump_json(args.output, report)
    print_report(report, args.output)


def list_page_images(path: Path) -> list[Path]:
    images = [
        p
        for p in path.iterdir()
        if p.is_file() and p.suffix.lower() in {".png", ".jpg", ".jpeg"}
    ]
    return sorted(images, key=natural_key)


def natural_key(path: Path) -> list[object]:
    return [int(part) if part.isdigit() else part.lower() for part in re.split(r"(\d+)", path.name)]


def segment_page(path: Path) -> list[dict]:
    """基于灰度阈值把页面墨迹聚合成若干版面区域。"""
    image = Image.open(path).convert("L")
    width, height = image.size
    threshold = 245
    row_counts = []
    pixels = image.load()
    for y in range(height):
        count = 0
        for x in range(width):
            if pixels[x, y] < threshold:
                count += 1
        row_counts.append(count)

    min_row_ink = max(2, int(width * 0.002))
    line_ranges = group_indices(
        [i for i, count in enumerate(row_counts) if count >= min_row_ink],
        max_gap=max(2, int(height * 0.002)),
    )
    if not line_ranges:
        return []

    block_gap = max(12, int(height * 0.011))
    blocks = merge_ranges(line_ranges, max_gap=block_gap)
    regions = []
    for y1, y2 in blocks:
        x1, x2 = horizontal_bounds(pixels, width, y1, y2, threshold)
        if x2 <= x1:
            continue
        x1 = max(0, x1 - 3)
        y1 = max(0, y1 - 3)
        x2 = min(width - 1, x2 + 3)
        y2 = min(height - 1, y2 + 3)
        box_w = x2 - x1 + 1
        box_h = y2 - y1 + 1
        if box_w < width * 0.01 or box_h < height * 0.003:
            continue
        regions.append(region_row(width, height, x1, y1, box_w, box_h))
    return regions


def group_indices(indices: Iterable[int], max_gap: int) -> list[tuple[int, int]]:
    indices = list(indices)
    if not indices:
        return []
    groups = []
    start = prev = indices[0]
    for value in indices[1:]:
        if value - prev <= max_gap + 1:
            prev = value
            continue
        groups.append((start, prev))
        start = prev = value
    groups.append((start, prev))
    return groups


def merge_ranges(ranges: list[tuple[int, int]], max_gap: int) -> list[tuple[int, int]]:
    merged = []
    start, end = ranges[0]
    for next_start, next_end in ranges[1:]:
        if next_start - end <= max_gap:
            end = next_end
            continue
        merged.append((start, end))
        start, end = next_start, next_end
    merged.append((start, end))
    return merged


def horizontal_bounds(pixels, width: int, y1: int, y2: int, threshold: int) -> tuple[int, int]:
    xs = []
    for x in range(width):
        found = False
        for y in range(y1, y2 + 1):
            if pixels[x, y] < threshold:
                found = True
                break
        if found:
            xs.append(x)
    return (min(xs), max(xs)) if xs else (0, 0)


def region_row(page_width: int, page_height: int, x: int, y: int, w: int, h: int) -> dict:
    return {
        "page_width": page_width,
        "page_height": page_height,
        "bbox": [x, y, w, h],
        "bbox_norm": [x / page_width, y / page_height, w / page_width, h / page_height],
        "area_ratio": (w * h) / (page_width * page_height),
    }


def row_features(row: dict) -> list[float]:
    x, y, w, h = [float(value) for value in row["bbox_norm"]]
    area = float(row["area_ratio"])
    aspect = min(w / h, 20.0) if h else 0.0
    return [x, y, w, h, x + w / 2, y + h / 2, area, aspect]


def predict(model: dict, row: dict) -> tuple[str, float]:
    vector = row_features(row)
    scores = {}
    for label in model["labels"]:
        score = math.log(float(model["priors"][label]))
        for value, mean, variance in zip(vector, model["means"][label], model["variances"][label]):
            variance = max(float(variance), 1e-6)
            score += -0.5 * math.log(2 * math.pi * variance)
            score += -((value - float(mean)) ** 2) / (2 * variance)
        scores[label] = score
    best_label = max(scores, key=scores.get)
    return best_label, softmax_confidence(scores, best_label)


def softmax_confidence(scores: dict[str, float], best_label: str) -> float:
    best = scores[best_label]
    shifted = [math.exp(max(-60.0, score - best)) for score in scores.values()]
    total = sum(shifted) or 1.0
    return round(1.0 / total, 4)


def build_report(regions: list[dict], profile: dict, page_count: int, pages_dir: Path) -> dict:
    """汇总区域分布、几何偏移和可读性发现。"""
    counts = Counter(region["predicted_label"] for region in regions)
    total = sum(counts.values()) or 1
    project_freq = {label: round(count / total, 6) for label, count in sorted(counts.items())}
    cdla_freq = profile.get("label_frequency", {})
    labels = sorted(set(cdla_freq) | set(project_freq))
    l1 = sum(abs(float(project_freq.get(label, 0.0)) - float(cdla_freq.get(label, 0.0))) for label in labels)

    project_stats = compute_project_stats(regions)
    geometry_shift = mean_geometry_shift(project_stats, profile.get("label_stats", {}))
    score = max(0.0, min(100.0, 100.0 * (1.0 - 0.55 * min(l1 / 2.0, 1.0) - 0.45 * geometry_shift)))

    return {
        "comparison_type": "project_rendered_pages_vs_cdla_layout_baseline",
        "pages_dir": str(pages_dir.as_posix()),
        "page_count": page_count,
        "region_count": len(regions),
        "score": round(score, 2),
        "distribution_l1_distance": round(l1, 4),
        "geometry_shift": round(geometry_shift, 4),
        "project_label_frequency": project_freq,
        "cdla_label_frequency": cdla_freq,
        "project_label_stats": project_stats,
        "findings": build_findings(project_freq, cdla_freq, project_stats),
        "regions": regions,
    }


def compute_project_stats(regions: list[dict]) -> dict:
    grouped = defaultdict(list)
    for region in regions:
        grouped[region["predicted_label"]].append(row_features(region))

    stats = {}
    for label, vectors in grouped.items():
        means = [
            sum(vector[i] for vector in vectors) / len(vectors)
            for i in range(len(FEATURES))
        ]
        stats[label] = {
            "count": len(vectors),
            "mean": {name: round(value, 6) for name, value in zip(FEATURES, means)},
        }
    return stats


def mean_geometry_shift(project_stats: dict, cdla_stats: dict) -> float:
    shifts = []
    for label, project in project_stats.items():
        reference = cdla_stats.get(label)
        if not reference:
            continue
        for feature in ("center_y", "w", "area"):
            ref_mean = float(reference["mean"][feature])
            ref_std = max(float(reference["std"][feature]), 0.05)
            value = float(project["mean"][feature])
            shifts.append(min(abs(value - ref_mean) / (3.0 * ref_std), 1.0))
    return sum(shifts) / len(shifts) if shifts else 1.0


def build_findings(project_freq: dict, cdla_freq: dict, project_stats: dict) -> list[dict]:
    findings = []
    for label, reference_value in sorted(cdla_freq.items(), key=lambda item: item[1], reverse=True):
        current = float(project_freq.get(label, 0.0))
        reference = float(reference_value)
        delta = current - reference
        if abs(delta) < 0.08:
            continue
        direction = "偏多" if delta > 0 else "偏少"
        findings.append(
            {
                "label": label,
                "type": "label_distribution",
                "message": f"{label} 区域占比{direction}: project={current:.3f}, cdla={reference:.3f}",
            }
        )

    if "header" not in project_stats:
        findings.append({"label": "header", "type": "missing_region", "message": "未识别到页眉区域"})
    if "footer" not in project_stats:
        findings.append({"label": "footer", "type": "missing_region", "message": "未识别到页脚区域"})
    return findings[:12]


def save_annotation(page_path: Path, regions: list[dict], output_path: Path) -> None:
    image = Image.open(page_path).convert("RGB")
    draw = ImageDraw.Draw(image)
    for region in regions:
        x, y, w, h = region["bbox"]
        label = region["predicted_label"]
        color = LABEL_COLOR.get(label, "#ff0000")
        draw.rectangle([x, y, x + w, y + h], outline=color, width=3)
        draw.text((x + 2, max(0, y - 14)), label, fill=color)
    image.save(output_path)


def print_report(report: dict, output: Path) -> None:
    print(f"CDLA comparison score: {report['score']}")
    print(f"pages={report['page_count']} regions={report['region_count']}")
    print(f"distribution_l1={report['distribution_l1_distance']} geometry_shift={report['geometry_shift']}")
    if report["findings"]:
        print("findings:")
        for item in report["findings"]:
            print(f"- {item['message']}")
    print(f"report -> {output}")


if __name__ == "__main__":
    main()
