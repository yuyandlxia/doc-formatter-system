from pathlib import Path

import databases
import sqlalchemy


DATABASE_URL = f"sqlite+aiosqlite:///{Path(__file__).resolve().parent.parent.parent / 'app.db'}"

database = databases.Database(DATABASE_URL)
metadata = sqlalchemy.MetaData()

# 文档主表：保存上传文件和处理状态。
documents = sqlalchemy.Table(
    "documents",
    metadata,
    sqlalchemy.Column("id", sqlalchemy.String, primary_key=True),
    sqlalchemy.Column("filename", sqlalchemy.String, nullable=False),
    sqlalchemy.Column("original_name", sqlalchemy.String, nullable=False),
    sqlalchemy.Column("file_path", sqlalchemy.String, nullable=False),
    sqlalchemy.Column("status", sqlalchemy.String, default="uploaded"),
    sqlalchemy.Column("created_at", sqlalchemy.DateTime, nullable=False),
    sqlalchemy.Column("updated_at", sqlalchemy.DateTime, nullable=False),
    sqlalchemy.Column("page_count", sqlalchemy.Integer, default=0),
    sqlalchemy.Column("word_count", sqlalchemy.Integer, default=0),
)

# 文档元素表：保存结构识别结果，也是人工复核和排版导出的核心数据。
doc_elements = sqlalchemy.Table(
    "doc_elements",
    metadata,
    sqlalchemy.Column("id", sqlalchemy.String, primary_key=True),
    sqlalchemy.Column("doc_id", sqlalchemy.String, sqlalchemy.ForeignKey("documents.id"), nullable=False),
    sqlalchemy.Column("element_index", sqlalchemy.Integer, nullable=False),
    sqlalchemy.Column("element_type", sqlalchemy.String, nullable=False),
    sqlalchemy.Column("content", sqlalchemy.Text, nullable=False),
    sqlalchemy.Column("confidence", sqlalchemy.Float, default=1.0),
    sqlalchemy.Column("confidence_scores", sqlalchemy.Text, default="{}"),
    sqlalchemy.Column("is_manual", sqlalchemy.Boolean, default=False),
    sqlalchemy.Column("source", sqlalchemy.String, default="heuristic"),
)

# 自定义模板表：保存从 Word 模板或文字规则中抽取出的排版规范。
custom_templates = sqlalchemy.Table(
    "custom_templates",
    metadata,
    sqlalchemy.Column("id", sqlalchemy.String, primary_key=True),
    sqlalchemy.Column("name", sqlalchemy.String, nullable=False),
    sqlalchemy.Column("original_name", sqlalchemy.String, nullable=False),
    sqlalchemy.Column("file_path", sqlalchemy.String, nullable=False),
    sqlalchemy.Column("rules_json", sqlalchemy.Text, nullable=False),
    sqlalchemy.Column("created_at", sqlalchemy.DateTime, nullable=False),
)

engine = sqlalchemy.create_engine(
    DATABASE_URL.replace("+aiosqlite", ""),
    connect_args={"check_same_thread": False},
)


def init_db():
    """初始化数据库，并兼容旧版本数据库缺失字段的情况。"""
    metadata.create_all(engine)
    _ensure_column("doc_elements", "source", "VARCHAR DEFAULT 'heuristic'")
    _ensure_column("doc_elements", "confidence_scores", "TEXT DEFAULT '{}'")


def _ensure_column(table_name: str, column_name: str, column_spec: str):
    """轻量级迁移：演示项目无需完整迁移框架，只补齐新增字段。"""
    with engine.connect() as conn:
        existing = {
            row[1]
            for row in conn.exec_driver_sql(f"PRAGMA table_info({table_name})").fetchall()
        }
        if column_name not in existing:
            conn.exec_driver_sql(
                f"ALTER TABLE {table_name} ADD COLUMN {column_name} {column_spec}"
            )
            conn.commit()
