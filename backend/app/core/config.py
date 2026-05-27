from pathlib import Path
from typing import List

from pydantic import field_validator
from pydantic_settings import BaseSettings


class Settings(BaseSettings):
    APP_NAME: str = "智能文档结构化处理与自动排版系统"
    APP_VERSION: str = "1.0.0"
    DEBUG: bool = True

    # 大模型接口配置。未配置 API Key 时，系统会退回到本地规则/模型识别。
    OPENAI_API_KEY: str = ""
    OPENAI_BASE_URL: str = "https://api.openai.com/v1"
    OPENAI_MODEL: str = "gpt-4o"

    # 本地文档结构分类器配置，用于先完成低成本结构识别。
    USE_LOCAL_MODEL: bool = True
    LOCAL_MODEL_DIR: str = "training/checkpoints/doc-structure-classifier"
    LOCAL_MODEL_CONFIDENCE_THRESHOLD: float = 0.90

    # 后端运行目录。上传、媒体和导出文件均放在 backend/ 下，便于答辩演示清理。
    BASE_DIR: Path = Path(__file__).resolve().parent.parent.parent
    UPLOAD_DIR: Path = BASE_DIR / "uploads"
    OUTPUT_DIR: Path = BASE_DIR / "outputs"

    # 前端开发服务器白名单。
    ALLOWED_ORIGINS: List[str] = [
        "http://localhost:5173",
        "http://localhost:3000",
        "http://127.0.0.1:5173",
    ]

    @field_validator("DEBUG", mode="before")
    @classmethod
    def parse_debug(cls, value):
        if isinstance(value, bool):
            return value
        if isinstance(value, str):
            normalized = value.strip().lower()
            if normalized in {"1", "true", "yes", "on", "debug", "development", "dev"}:
                return True
            if normalized in {"0", "false", "no", "off", "release", "production", "prod"}:
                return False
        return value

    class Config:
        env_file = ".env"
        env_file_encoding = "utf-8"


settings = Settings()
