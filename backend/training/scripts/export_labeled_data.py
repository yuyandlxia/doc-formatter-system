"""从项目 SQLite 数据库导出段落结构训练样本。

人工修正样本视为高质量标注。使用 ``--include-weak`` 时也会导出当前分析结果
作为弱标注，让模型训练链路在人工标注量不足时仍可演示。
"""
import argparse
import sqlite3
import sys
from pathlib import Path

sys.path.append(str(Path(__file__).resolve().parents[2]))

from app.services.document_parser import heuristic_classify, parse_docx  # noqa: E402
from training.scripts.common import LABELS, write_jsonl  # noqa: E402


def main() -> None:
    """命令行入口：读取数据库中的结构识别结果并写出 JSONL。"""
    parser = argparse.ArgumentParser()
    parser.add_argument("--db", type=Path, default=Path("backend/app.db"))
    parser.add_argument("--output", type=Path, default=Path("backend/training/data/processed/labeled.jsonl"))
    parser.add_argument("--include-weak", action="store_true")
    parser.add_argument("--include-heuristic-bootstrap", action="store_true")
    args = parser.parse_args()

    con = sqlite3.connect(args.db)
    con.row_factory = sqlite3.Row
    rows = []

    # 手工修正优先作为训练金标；include_weak 可把未修正结果作为弱标注。
    query = """
        SELECT e.doc_id, e.element_index, e.element_type, e.content, e.is_manual,
               d.file_path, d.original_name
        FROM doc_elements e
        JOIN documents d ON d.id = e.doc_id
        WHERE e.is_manual = 1 OR ? = 1
        ORDER BY e.doc_id, e.element_index
    """
    for row in con.execute(query, (1 if args.include_weak else 0,)):
        label = normalize_label(row["element_type"])
        if not label:
            continue
        rows.append(
            {
                "doc_id": row["doc_id"],
                "document_name": row["original_name"],
                "index": row["element_index"],
                "text": row["content"],
                "style_name": "",
                "font_size": None,
                "is_bold": False,
                "is_italic": False,
                "alignment": "",
                "label": label,
                "source": "manual" if row["is_manual"] else "weak_db",
            }
        )

    if args.include_heuristic_bootstrap:
        seen = {(row["doc_id"], row["index"], row["text"]) for row in rows}
        for doc in con.execute("SELECT id, file_path, original_name FROM documents ORDER BY created_at"):
            file_path = Path(doc["file_path"])
            if not file_path.exists() or file_path.suffix.lower() != ".docx":
                continue
            try:
                parsed = parse_docx(str(file_path))
            except Exception:
                continue
            for item in heuristic_classify(parsed["paragraphs"]):
                key = (doc["id"], item["index"], item["text"])
                if key in seen:
                    continue
                rows.append(
                    {
                        "doc_id": doc["id"],
                        "document_name": doc["original_name"],
                        "index": item["index"],
                        "text": item["text"],
                        "style_name": item.get("style_name") or "",
                        "font_size": item.get("font_size"),
                        "is_bold": bool(item.get("is_bold")),
                        "is_italic": bool(item.get("is_italic")),
                        "alignment": item.get("alignment") or "",
                        "label": item.get("heuristic_label", "paragraph"),
                        "source": "heuristic_bootstrap",
                    }
                )

    write_jsonl(args.output, rows)
    print(f"exported {len(rows)} samples -> {args.output}")


def normalize_label(label: str) -> str:
    label = (label or "").strip()
    return label if label in LABELS else ""


if __name__ == "__main__":
    main()
