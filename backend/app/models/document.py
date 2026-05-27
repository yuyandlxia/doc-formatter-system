from datetime import datetime
from enum import Enum
from typing import Dict, List, Optional

from pydantic import BaseModel, Field


class DocumentStatus(str, Enum):
    """文档从上传到导出的处理状态。"""

    UPLOADED = "uploaded"
    ANALYZING = "analyzing"
    ANALYZED = "analyzed"
    FORMATTING = "formatting"
    DONE = "done"
    ERROR = "error"


class ElementType(str, Enum):
    """系统支持识别和排版的文档结构类型。"""

    HEADING1 = "heading1"
    HEADING2 = "heading2"
    HEADING3 = "heading3"
    HEADING4 = "heading4"
    PARAGRAPH = "paragraph"
    ABSTRACT = "abstract"
    KEYWORDS = "keywords"
    REFERENCE = "reference"
    ACKNOWLEDGEMENTS_HEADING = "acknowledgements_heading"
    ACKNOWLEDGEMENTS = "acknowledgements"
    TABLE = "table"
    FIGURE = "figure"
    TABLE_CAPTION = "table_caption"
    FIGURE_CAPTION = "figure_caption"
    LIST_ITEM = "list_item"
    FORMULA = "formula"
    FOOTER = "footer"
    TOC = "toc"
    HEADER = "header"
    TITLE = "title"
    ENGLISH_TITLE = "english_title"
    AUTHOR = "author"
    AFFILIATION = "affiliation"
    DATE = "date"
    UNKNOWN = "unknown"


class DocumentElement(BaseModel):
    """单个文档元素，前端复核和后端导出都围绕该模型工作。"""

    id: str
    doc_id: str
    element_index: int
    element_type: ElementType
    content: str
    confidence: float = 1.0
    confidence_scores: Dict[str, float] = Field(default_factory=dict)
    is_manual: bool = False
    source: str = "heuristic"


class DocumentElementUpdate(BaseModel):
    element_type: ElementType
    content: Optional[str] = None


class DocumentInfo(BaseModel):
    id: str
    filename: str
    original_name: str
    status: DocumentStatus
    created_at: datetime
    updated_at: datetime
    page_count: int = 0
    word_count: int = 0


class DocumentDetail(DocumentInfo):
    elements: List[DocumentElement] = Field(default_factory=list)


class FormatRequest(BaseModel):
    doc_id: str
    template: str = "academic"
    custom_template_id: Optional[str] = None
    custom_rules: Optional[dict] = None


class AnalyzeResponse(BaseModel):
    doc_id: str
    status: str
    elements: List[DocumentElement]
    message: str = ""
