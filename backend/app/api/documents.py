"""文档管理与自动排版 API。"""

import json
import os
import shutil
import uuid
from datetime import datetime
from pathlib import Path
from typing import List

from fastapi import APIRouter, BackgroundTasks, File, HTTPException, Query, UploadFile
from fastapi.responses import FileResponse

from app.api.templates import get_template_rules
from app.core.config import settings
from app.core.database import database, doc_elements, documents
from app.models.document import (
    DocumentDetail,
    DocumentElement,
    DocumentElementUpdate,
    DocumentInfo,
    DocumentStatus,
    FormatRequest,
)
from app.services.document_parser import heuristic_classify, parse_docx
from app.services.formatter import generate_formatted_docx, get_all_templates
from app.services.llm_analyzer import analyze_structure_with_llm
from app.services.local_model_analyzer import analyze_structure_with_local_model


router = APIRouter(prefix="/api/documents", tags=["documents"])

ALLOWED_EXTENSIONS = {".docx"}
MAX_FILE_SIZE = 50 * 1024 * 1024


# =========================
# 模板读取模块
# =========================
# 提供内置模板清单，供前端导出页选择排版规则。
# 注意该静态路由必须放在 /{doc_id} 动态路由之前，否则会被当作文档 ID 捕获。

@router.get("/templates/list")
async def list_builtin_templates():
    """返回内置排版模板，必须放在 /{doc_id} 路由之前避免被动态路由捕获。"""
    return get_all_templates()


# =========================
# 文档上传模块
# =========================
# 负责接收用户上传的 Word 原稿，完成文件类型、大小校验，并写入文档基础信息。
# 上传完成后只做轻量预解析，结构识别由后续分析任务异步完成。

@router.post("/upload", response_model=DocumentInfo)
async def upload_document(file: UploadFile = File(...)):
    """上传 Word 原稿，保存文件并预解析字数。"""
    original_name = _normalize_upload_filename(file.filename or "untitled.docx")
    suffix = Path(original_name).suffix.lower()
    if suffix not in ALLOWED_EXTENSIONS:
        raise HTTPException(400, detail="仅支持 .docx 文件，请先将 .doc 文件另存为 .docx")

    content = await file.read()
    if len(content) > MAX_FILE_SIZE:
        raise HTTPException(400, detail="文件大小不能超过 50MB")

    doc_id = str(uuid.uuid4())
    filename = f"{doc_id}{suffix}"
    file_path = settings.UPLOAD_DIR / filename
    settings.UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
    with open(file_path, "wb") as f:
        f.write(content)

    try:
        parsed = parse_docx(str(file_path), media_dir=str(settings.BASE_DIR / "media" / doc_id))
        word_count = parsed["word_count"]
    except Exception:
        word_count = 0

    now = datetime.utcnow()
    await database.execute(
        documents.insert(),
        values={
            "id": doc_id,
            "filename": filename,
            "original_name": original_name,
            "file_path": str(file_path),
            "status": DocumentStatus.UPLOADED,
            "created_at": now,
            "updated_at": now,
            "page_count": 0,
            "word_count": word_count,
        },
    )

    return DocumentInfo(
        id=doc_id,
        filename=filename,
        original_name=original_name,
        status=DocumentStatus.UPLOADED,
        created_at=now,
        updated_at=now,
        word_count=word_count,
    )


# =========================
# 文档查询模块
# =========================
# 负责文档列表和详情读取。
# 详情接口会同时返回 doc_elements，供分析页、编辑页和导出页复用同一份识别结果。

@router.get("/", response_model=List[DocumentInfo])
async def list_documents(
    skip: int = Query(0, ge=0),
    limit: int = Query(20, ge=1, le=100),
):
    """分页返回文档列表，默认按创建时间倒序展示。"""
    rows = await database.fetch_all(
        documents.select().order_by(documents.c.created_at.desc()).offset(skip).limit(limit)
    )
    return [DocumentInfo(**dict(r)) for r in rows]


@router.get("/{doc_id}", response_model=DocumentDetail)
async def get_document(doc_id: str):
    """返回文档详情及结构识别结果。"""
    row = await database.fetch_one(documents.select().where(documents.c.id == doc_id))
    if not row:
        raise HTTPException(404, detail="文档不存在")

    elem_rows = await database.fetch_all(
        doc_elements.select()
        .where(doc_elements.c.doc_id == doc_id)
        .order_by(doc_elements.c.element_index)
    )
    elems = [_element_from_row(e) for e in elem_rows]
    return DocumentDetail(**dict(row), elements=elems)


# =========================
# 文档删除模块
# =========================
# 负责清理单个文档的数据库记录、原始上传文件，以及解析阶段生成的媒体资源。
# 删除操作按“文件容错、数据库强一致”的思路处理，避免遗留无效文档记录。

@router.delete("/{doc_id}")
async def delete_document(doc_id: str):
    """删除文档记录、原始文件和解析出的媒体文件。"""
    row = await database.fetch_one(documents.select().where(documents.c.id == doc_id))
    if not row:
        raise HTTPException(404, detail="文档不存在")

    try:
        os.remove(row["file_path"])
    except Exception:
        pass

    shutil.rmtree(settings.BASE_DIR / "media" / doc_id, ignore_errors=True)
    await database.execute(doc_elements.delete().where(doc_elements.c.doc_id == doc_id))
    await database.execute(documents.delete().where(documents.c.id == doc_id))
    return {"message": "删除成功"}


# =========================
# 结构分析任务模块
# =========================
# 负责触发后台分析任务，将耗时的 DOCX 解析、规则识别、本地模型和大模型识别放到异步流程中执行。
# 前端提交任务后通过文档详情接口轮询 status 字段获取分析进度。

@router.post("/{doc_id}/analyze")
async def analyze_document(doc_id: str, background_tasks: BackgroundTasks):
    """提交后台结构分析任务，前端通过详情接口轮询状态。"""
    row = await database.fetch_one(documents.select().where(documents.c.id == doc_id))
    if not row:
        raise HTTPException(404, detail="文档不存在")

    background_tasks.add_task(_do_analyze, doc_id, row["file_path"])
    return {"message": "分析任务已提交", "doc_id": doc_id}


# =========================
# 人工复核模块
# =========================
# 分析完成后的结构标签并不是直接锁死的，前端编辑器会通过下面两个接口修正识别结果。
# 修正后的 doc_elements 也是最终排版导出的唯一数据来源。

@router.patch("/{doc_id}/elements/{elem_id}")
async def update_element(doc_id: str, elem_id: str, body: DocumentElementUpdate):
    """人工修正单个文档元素类型或内容。"""
    row = await database.fetch_one(
        doc_elements.select().where(
            (doc_elements.c.id == elem_id) & (doc_elements.c.doc_id == doc_id)
        )
    )
    if not row:
        raise HTTPException(404, detail="元素不存在")

    update_values = {"element_type": body.element_type, "is_manual": True}
    if body.content is not None:
        update_values["content"] = body.content

    await database.execute(
        doc_elements.update().where(doc_elements.c.id == elem_id),
        values=update_values,
    )
    await database.execute(
        documents.update().where(documents.c.id == doc_id),
        values={"updated_at": datetime.utcnow()},
    )
    return {"message": "更新成功"}


@router.put("/{doc_id}/elements")
async def batch_update_elements(doc_id: str, updates: List[DocumentElementUpdate]):
    """批量修正文档元素类型，保留给前端批量操作使用。"""
    row = await database.fetch_one(documents.select().where(documents.c.id == doc_id))
    if not row:
        raise HTTPException(404, detail="文档不存在")

    for item in updates:
        if hasattr(item, "id"):
            await database.execute(
                doc_elements.update().where(doc_elements.c.id == item.id),
                values={"element_type": item.element_type, "is_manual": True},
            )
    return {"message": "批量更新成功"}


# =========================
# 自动排版导出模块
# =========================
# 该接口把“结构识别结果 + 模板规则”交给 formatter.py，生成规范化 Word 文件并作为文件流返回。
# 支持系统内置模板、自定义模板和临时 custom_rules，最终导出的数据以 doc_elements 为准。

@router.post("/{doc_id}/format")
async def format_document(doc_id: str, req: FormatRequest):
    """根据结构标签和模板规则生成排版后的 Word 文件。"""
    row = await database.fetch_one(documents.select().where(documents.c.id == doc_id))
    if not row:
        raise HTTPException(404, detail="文档不存在")

    elem_rows = await database.fetch_all(
        doc_elements.select()
        .where(doc_elements.c.doc_id == doc_id)
        .order_by(doc_elements.c.element_index)
    )
    if not elem_rows:
        raise HTTPException(400, detail="请先进行结构分析")

    elements = _hydrate_table_formula_payloads([dict(e) for e in elem_rows], row["file_path"])

    settings.OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    output_filename = f"{doc_id}_{req.template}.docx"
    output_path = str(settings.OUTPUT_DIR / output_filename)
    custom_rules = req.custom_rules
    template_name = req.template

    if req.custom_template_id:
        template_rules = await get_template_rules(req.custom_template_id)
        if not template_rules:
            raise HTTPException(404, detail="自定义模板不存在")
        custom_rules = template_rules
        template_name = "_custom"
        output_filename = f"{doc_id}_custom.docx"
        output_path = str(settings.OUTPUT_DIR / output_filename)

    try:
        generate_formatted_docx(
            elements=elements,
            template_name=template_name,
            output_path=output_path,
            custom_rules=custom_rules,
        )
    except Exception as exc:
        raise HTTPException(500, detail=f"排版生成失败: {exc}")

    await database.execute(
        documents.update().where(documents.c.id == doc_id),
        values={"status": DocumentStatus.DONE, "updated_at": datetime.utcnow()},
    )

    return FileResponse(
        path=output_path,
        media_type="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        filename=f"formatted_{row['original_name']}",
    )


# =========================
# 后台分析执行模块
# =========================
# 这是 analyze_document 提交的真实执行流程。
# 处理顺序为：更新状态、解析 DOCX、启发式预分类、本地模型修正、LLM 兜底、写入结构元素。

async def _do_analyze(doc_id: str, file_path: str):
    """后台分析流程：解析 DOCX、规则预判、本地模型识别、大模型兜底。"""
    try:
        await database.execute(
            documents.update().where(documents.c.id == doc_id),
            values={"status": DocumentStatus.ANALYZING, "updated_at": datetime.utcnow()},
        )

        # 1. 解析 Word 原稿：提取段落、表格、图片、公式等原始结构元素。
        parsed = parse_docx(file_path, media_dir=str(settings.BASE_DIR / "media" / doc_id))

        # 2. 规则预判：先用可解释的启发式规则给段落打一个初始标签。
        classified = heuristic_classify(parsed["paragraphs"])

        # 3. 本地模型识别：用训练得到的轻量分类器修正启发式结果，并给出置信度。
        local_results = await analyze_structure_with_local_model(classified)
        local_map = {r["index"]: r for r in local_results}

        # 4. 大模型兜底：只把低置信度段落交给 LLM，兼顾准确率、速度和成本。
        low_conf_paragraphs = [
            p
            for p in classified
            if local_map.get(p["index"], {}).get("confidence", 0.0)
            < settings.LOCAL_MODEL_CONFIDENCE_THRESHOLD
        ]
        llm_results = await analyze_structure_with_llm(low_conf_paragraphs) if low_conf_paragraphs else []
        llm_map = {r["index"]: r for r in llm_results}
        classified_map = {p["index"]: p for p in classified}

        # 5. 入库前先清空旧结果，保证重复分析时不会留下过期标签。
        await database.execute(doc_elements.delete().where(doc_elements.c.doc_id == doc_id))

        for item in parsed.get("elements", classified):
            values = _build_element_values(item, classified_map, local_map, llm_map)
            await database.execute(
                doc_elements.insert(),
                values={
                    "id": str(uuid.uuid4()),
                    "doc_id": doc_id,
                    **values,
                },
            )

        await database.execute(
            documents.update().where(documents.c.id == doc_id),
            values={
                "status": DocumentStatus.ANALYZED,
                "word_count": parsed["word_count"],
                "updated_at": datetime.utcnow(),
            },
        )
    except Exception:
        await database.execute(
            documents.update().where(documents.c.id == doc_id),
            values={"status": DocumentStatus.ERROR, "updated_at": datetime.utcnow()},
        )


# =========================
# 结构元素转换模块
# =========================
# 将 parser、启发式规则、本地模型和 LLM 的输出合并为统一的 doc_elements 入库字段。
# 表格、图片、公式、目录等非段落元素直接采用解析器结果，普通段落按置信度选择最可靠标签。

def _build_element_values(item: dict, classified_map: dict, local_map: dict, llm_map: dict) -> dict:
    """将解析结果统一转换为可入库的结构元素字段。"""
    idx = item["index"]
    if item.get("element_type") in ("table", "figure", "formula", "toc"):
        element_type = item["element_type"]
        confidence = item.get("confidence", 1.0)
        confidence_scores = item.get("confidence_scores") or {element_type: confidence}
        return {
            "element_index": idx,
            "element_type": element_type,
            "content": item["text"],
            "confidence": confidence,
            "confidence_scores": json.dumps(confidence_scores, ensure_ascii=False),
            "is_manual": False,
            "source": item.get("source", "parser"),
        }

    paragraph = classified_map.get(idx, item)
    local_item = local_map.get(idx, {})
    llm_item = llm_map.get(idx, {})

    if local_item.get("confidence", 0.0) >= settings.LOCAL_MODEL_CONFIDENCE_THRESHOLD:
        element_type = local_item.get("type", paragraph.get("heuristic_label", "paragraph"))
        confidence = local_item.get("confidence", 0.7)
        confidence_scores = local_item.get("confidence_scores") or {element_type: confidence}
        source = local_item.get("source", "local_model")
    elif llm_item:
        element_type = llm_item.get("type") or paragraph.get("heuristic_label", "paragraph")
        confidence = llm_item.get("confidence", 0.6)
        confidence_scores = llm_item.get("confidence_scores") or {element_type: confidence}
        source = "llm"
    else:
        element_type = paragraph.get("heuristic_label", "paragraph")
        confidence = 0.6
        confidence_scores = {element_type: confidence}
        source = "heuristic"

    return {
        "element_index": idx,
        "element_type": element_type,
        "content": paragraph["text"],
        "confidence": confidence,
        "confidence_scores": json.dumps(confidence_scores, ensure_ascii=False),
        "is_manual": False,
        "source": source,
    }


# =========================
# 响应数据组装模块
# =========================
# 数据库中 confidence_scores 以 JSON 字符串保存。
# 返回给前端前需要恢复为字典，并在缺失时补齐默认置信度结构。

def _element_from_row(row) -> DocumentElement:
    """将数据库中的 JSON 字符串置信度恢复为前端可用的字典。"""
    data = dict(row)
    raw_scores = data.get("confidence_scores")
    if isinstance(raw_scores, str):
        try:
            data["confidence_scores"] = json.loads(raw_scores or "{}")
        except json.JSONDecodeError:
            data["confidence_scores"] = {}
    elif not isinstance(raw_scores, dict):
        data["confidence_scores"] = {}

    if not data["confidence_scores"]:
        data["confidence_scores"] = {data["element_type"]: data.get("confidence", 1.0)}
    return DocumentElement(**data)


# =========================
# 表格公式兼容模块
# =========================
# 旧版本分析结果可能没有保存表格单元格中的公式 XML。
# 导出前重新解析原稿并补齐缺失字段，保证重新排版时表格公式不丢失。

def _hydrate_table_formula_payloads(elements: list, file_path: str) -> list:
    """为旧分析记录补齐表格单元格中的公式 XML，保证重新导出不丢公式。"""
    table_positions = [
        index
        for index, elem in enumerate(elements)
        if elem.get("element_type") == "table"
    ]
    if not table_positions:
        return elements

    try:
        parsed = parse_docx(file_path)
    except Exception:
        return elements

    parsed_tables = [
        item
        for item in parsed.get("elements", [])
        if item.get("element_type") == "table"
    ]
    if not parsed_tables:
        return elements

    hydrated = [dict(elem) for elem in elements]
    for position, parsed_table in zip(table_positions, parsed_tables):
        try:
            parsed_payload = json.loads(parsed_table.get("text") or "{}")
            current_payload = json.loads(hydrated[position].get("content") or "{}")
        except Exception:
            continue

        if parsed_payload.get("cell_paragraphs") and not current_payload.get("cell_paragraphs"):
            current_payload["cell_paragraphs"] = parsed_payload["cell_paragraphs"]
            hydrated[position]["content"] = json.dumps(current_payload, ensure_ascii=False)
    return hydrated


# =========================
# 上传文件名兼容模块
# =========================
# 某些浏览器或代理上传中文文件名时会出现 latin-1 与 UTF-8 混用。
# 这里统一尝试修正编码，失败时保留原文件名，避免影响上传主流程。

def _normalize_upload_filename(filename: str) -> str:
    """兼容浏览器上传中文文件名时可能出现的 latin-1 编码问题。"""
    try:
        return filename.encode("latin-1").decode("utf-8")
    except (UnicodeDecodeError, UnicodeEncodeError):
        return filename
