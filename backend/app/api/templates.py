"""自定义模板管理 API。"""

import json
import os
import uuid
from datetime import datetime
from pathlib import Path
from typing import List

from fastapi import APIRouter, File, HTTPException, UploadFile
from pydantic import BaseModel

from app.core.config import settings
from app.core.database import custom_templates, database
from app.services.template_parser import extract_style_from_docx, extract_style_from_text


router = APIRouter(prefix="/api/templates", tags=["templates"])
TEMPLATE_DIR = settings.BASE_DIR / "template_files"


# =========================
# 模板管理模块
# =========================
# 自定义模板有两种来源：
# 1. 上传已经排好版的 Word 样例模板，由 template_parser.py 抽取样式；
# 2. 粘贴文字版格式要求，由规则解析器转换成页面和段落样式配置。
# 两种来源最终都会存成 rules_json，导出时交给 formatter.py 使用。

class TemplateInfo(BaseModel):
    id: str
    name: str
    original_name: str
    created_at: datetime
    page: dict
    style_count: int


class TemplateDetail(TemplateInfo):
    styles: dict


class TextTemplateCreate(BaseModel):
    name: str = ""
    content: str


@router.post("/upload", response_model=TemplateInfo)
async def upload_template(name: str = "", file: UploadFile = File(...)):
    """上传 Word 模板并抽取页面、段落和字体规则。"""
    if not file.filename.lower().endswith(".docx"):
        raise HTTPException(400, detail="模板文件仅支持 .docx 格式")

    TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)
    tpl_id = str(uuid.uuid4())
    file_path = TEMPLATE_DIR / f"{tpl_id}.docx"

    content = await file.read()
    if len(content) > 20 * 1024 * 1024:
        raise HTTPException(400, detail="模板文件不能超过 20MB")
    with open(file_path, "wb") as f:
        f.write(content)

    try:
        # Word 模板解析结果只保留“排版规则”，不直接作为导出文件模板复制。
        extracted = extract_style_from_docx(str(file_path))
    except Exception as exc:
        os.remove(file_path)
        raise HTTPException(400, detail=f"模板解析失败: {exc}")

    display_name = _normalize_filename(name.strip() or Path(file.filename).stem)
    original_name = _normalize_filename(file.filename)
    rules = {
        "name": display_name,
        "page": extracted["page"],
        "styles": extracted["styles"],
    }

    now = datetime.utcnow()
    await database.execute(
        custom_templates.insert(),
        values={
            "id": tpl_id,
            "name": display_name,
            "original_name": original_name,
            "file_path": str(file_path),
            "rules_json": json.dumps(rules, ensure_ascii=False),
            "created_at": now,
        },
    )

    return TemplateInfo(
        id=tpl_id,
        name=display_name,
        original_name=original_name,
        created_at=now,
        page=extracted["page"],
        style_count=len(extracted["styles"]),
    )


@router.post("/text", response_model=TemplateInfo)
async def create_text_template(req: TextTemplateCreate):
    """从文字版排版要求中抽取模板规则，便于答辩现场快速演示。"""
    content = req.content.strip()
    if len(content) < 10:
        raise HTTPException(400, detail="文字排版要求过短")
    if len(content) > 20000:
        raise HTTPException(400, detail="文字排版要求不能超过 20000 字")

    try:
        # 文字规则适合演示“学校格式要求 -> 机器可执行模板”的转换过程。
        extracted = extract_style_from_text(content)
    except Exception as exc:
        raise HTTPException(400, detail=f"文字规则解析失败: {exc}")

    tpl_id = str(uuid.uuid4())
    display_name = req.name.strip() or "文字规则模板"
    rules = {
        "name": display_name,
        "page": extracted["page"],
        "styles": extracted["styles"],
        "metadata": extracted.get("metadata", {}),
    }

    now = datetime.utcnow()
    await database.execute(
        custom_templates.insert(),
        values={
            "id": tpl_id,
            "name": display_name,
            "original_name": "文字排版要求",
            "file_path": f"text-rules://{tpl_id}",
            "rules_json": json.dumps(rules, ensure_ascii=False),
            "created_at": now,
        },
    )

    return TemplateInfo(
        id=tpl_id,
        name=display_name,
        original_name="文字排版要求",
        created_at=now,
        page=extracted["page"],
        style_count=len(extracted["styles"]),
    )


@router.get("/", response_model=List[TemplateInfo])
async def list_templates():
    """返回用户创建的自定义模板列表。"""
    rows = await database.fetch_all(
        custom_templates.select().order_by(custom_templates.c.created_at.desc())
    )
    result = []
    for row in rows:
        rules = json.loads(row["rules_json"])
        result.append(
            TemplateInfo(
                id=row["id"],
                name=row["name"],
                original_name=row["original_name"],
                created_at=row["created_at"],
                page=rules.get("page", {}),
                style_count=len(rules.get("styles", {})),
            )
        )
    return result


@router.get("/{tpl_id}", response_model=TemplateDetail)
async def get_template(tpl_id: str):
    """返回模板完整规则，供前端展示或排版接口复用。"""
    row = await database.fetch_one(
        custom_templates.select().where(custom_templates.c.id == tpl_id)
    )
    if not row:
        raise HTTPException(404, detail="模板不存在")

    rules = json.loads(row["rules_json"])
    return TemplateDetail(
        id=row["id"],
        name=row["name"],
        original_name=row["original_name"],
        created_at=row["created_at"],
        page=rules.get("page", {}),
        style_count=len(rules.get("styles", {})),
        styles=rules.get("styles", {}),
    )


@router.delete("/{tpl_id}")
async def delete_template(tpl_id: str):
    """删除自定义模板记录和对应模板文件。"""
    row = await database.fetch_one(
        custom_templates.select().where(custom_templates.c.id == tpl_id)
    )
    if not row:
        raise HTTPException(404, detail="模板不存在")

    try:
        os.remove(row["file_path"])
    except Exception:
        pass

    await database.execute(
        custom_templates.delete().where(custom_templates.c.id == tpl_id)
    )
    return {"message": "删除成功"}


async def get_template_rules(tpl_id: str) -> dict:
    """内部调用：根据模板 ID 返回排版规则字典。"""
    row = await database.fetch_one(
        custom_templates.select().where(custom_templates.c.id == tpl_id)
    )
    if not row:
        return None
    return json.loads(row["rules_json"])


def _normalize_filename(filename: str) -> str:
    """兼容浏览器上传中文文件名时可能出现的 latin-1 编码问题。"""
    try:
        return filename.encode("latin-1").decode("utf-8")
    except (UnicodeDecodeError, UnicodeEncodeError):
        return filename
