# 智能文档结构化处理与自动排版系统

本项目用于处理 Word 原稿：上传 `.docx` 后，系统解析文档结构，结合规则、本地模型与大模型识别段落类型，支持人工复核结构标签，并按内置或自定义模板导出规范化 Word 文件。

## 核心功能

- 文档管理：上传、列表展示、删除 `.docx` 原稿。
- 结构识别：识别标题、摘要、关键词、正文、表格、图片、公式、参考文献等元素。
- 人工复核：在前端校正识别结果，保证最终排版可控。
- 模板管理：内置论文、公文、报告模板，并支持上传 Word 模板或输入文字规则生成自定义模板。
- 自动排版：根据结构标签和模板规则重新生成 Word 文档。

## 技术栈

- 前端：Vue 3、Vite、Vue Router、Pinia、Axios。
- 后端：FastAPI、SQLite、SQLAlchemy、python-docx。
- 智能识别：启发式规则、本地结构分类器、大模型兜底识别。

## 项目结构

```text
.
├─ backend/
│  ├─ app/
│  │  ├─ api/              # REST API：文档与模板接口
│  │  ├─ core/             # 配置和数据库初始化
│  │  ├─ models/           # 数据模型
│  │  ├─ services/         # 文档解析、结构识别、模板解析、排版生成
│  │  └─ main.py           # FastAPI 应用入口
│  ├─ template_files/      # 内置/示例模板文件
│  ├─ training/            # 本地模型训练脚本与轻量模型产物
│  ├─ requirements.txt
│  └─ .env.example         # 环境变量示例，实际 .env 不提交
├─ frontend/
│  ├─ src/
│  │  ├─ api/              # 前端请求封装
│  │  ├─ assets/           # 样式与图标资源
│  │  ├─ components/       # 公共组件
│  │  ├─ router/           # 页面路由
│  │  ├─ stores/           # Pinia 状态管理
│  │  └─ views/            # 页面视图
│  ├─ package.json
│  └─ vite.config.js
└─ readme.md
```

## 启动方式

### 后端

```powershell
cd backend
python -m venv venv
.\venv\Scripts\Activate.ps1
pip install -r requirements.txt
copy .env.example .env
uvicorn app.main:app --reload --port 8000
```

如需调用大模型，请在本地 `.env` 中填写 `OPENAI_API_KEY`、`OPENAI_BASE_URL` 和 `OPENAI_MODEL`。

### 前端

```powershell
cd frontend
npm install
npm run dev
```

浏览器打开 `http://localhost:5173`。

## 使用流程

1. 在“文档管理”页上传原始 `.docx`。
2. 点击结构分析，等待系统完成识别。
3. 在“人工复核”页检查并修正关键段落标签。
4. 在“模板管理”页选择或创建排版模板。
5. 在“导出”页生成最终规范化 Word 文档。

## GitHub 上传说明

本仓库不提交本地依赖、运行数据库、上传文件、导出文件、缓存目录和真实环境变量。首次运行时请根据 `backend/.env.example` 创建本地 `.env`。
