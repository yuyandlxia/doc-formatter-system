from contextlib import asynccontextmanager

from fastapi import FastAPI
from fastapi.middleware.cors import CORSMiddleware

from app.api.documents import router as documents_router
from app.api.templates import router as templates_router
from app.core.config import settings
from app.core.database import database, init_db


@asynccontextmanager
async def lifespan(app: FastAPI):
    # 应用启动时初始化数据库连接，保证接口可直接读写 SQLite。
    init_db()
    await database.connect()
    yield
    # 应用关闭时释放连接，避免热重载后连接残留。
    await database.disconnect()


app = FastAPI(
    title=settings.APP_NAME,
    version=settings.APP_VERSION,
    lifespan=lifespan,
)

# 允许本地前端开发服务器访问后端接口。
app.add_middleware(
    CORSMiddleware,
    allow_origins=settings.ALLOWED_ORIGINS,
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)

# 注册业务路由：文档处理与模板管理。
app.include_router(documents_router)
app.include_router(templates_router)


@app.get("/")
async def root():
    return {"name": settings.APP_NAME, "version": settings.APP_VERSION, "status": "running"}


@app.get("/health")
async def health():
    return {"status": "ok"}
