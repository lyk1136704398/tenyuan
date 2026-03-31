# Excel Mapper AI - 项目结构说明

## 📁 项目结构

```
excel_mapper_ai/
├── backend/                    # 后端代码
│   ├── __init__.py
│   ├── api/                    # API路由和中间件
│   │   ├── __init__.py
│   │   ├── app.py              # FastAPI主应用
│   │   └── token_manager.py    # Token鉴权管理
│   ├── core/                   # 核心业务逻辑
│   │   ├── __init__.py
│   │   ├── excel_processor.py  # Excel处理（模板填充）
│   │   ├── excel_to_json.py    # Excel转JSON
│   │   └── checklist_engine.py # 检点引擎
│   ├── utils/                  # 工具模块
│   │   ├── __init__.py
│   │   ├── field_matcher.py    # 字段匹配
│   │   ├── ai_field_matcher.py # AI字段匹配
│   │   └── llm_provider.py     # LLM提供者
│   └── config/                 # 配置管理
│       ├── __init__.py
│       ├── config.py           # 配置常量
│       └── format_config.py    # 格式配置管理
├── static/                     # 前端静态资源
│   ├── css/                    # 样式文件
│   ├── js/                     # JavaScript文件
│   │   ├── auth.js             # 鉴权模块
│   │   ├── excel-mapper-*.js   # Excel Mapper相关
│   │   └── checklist-*.js      # 检点系统相关
│   └── ...
├── templates/                  # HTML模板
│   ├── index.html              # Excel Mapper首页
│   └── checklist-vue2.html     # 检点系统页面
├── docs/                       # 文档
│   ├── AI检点方案设计.md
│   ├── VUE2_MIGRATION_GUIDE.md
│   ├── RELEASE.md
│   └── ...
├── format_configs/            # 用户保存的格式配置
├── standard_templates/        # 标准模板文件
├── logs/                      # 日志文件
├── temp/                      # 临时文件
├── requirements.txt           # Python依赖
├── run.py                     # 应用入口
├── build.bat                  # 打包脚本
├── build.spec                 # PyInstaller配置
├── Dockerfile                 # Docker配置
└── synonyms_config.json       # 同义词配置
```

## 🚀 快速开始

### 开发模式

```bash
# 1. 激活虚拟环境
.\.venv\Scripts\Activate.ps1  # Windows PowerShell

# 2. 运行应用
python run.py

# 3. 访问
# http://127.0.0.1:8000/easydata
```

### 生产模式

```bash
# Docker部署
docker build -t excel-mapper-ai .
docker run -p 8000:8000 excel-mapper-ai
```

### 打包为可执行文件

```bash
# 使用PyInstaller打包
.\build.bat
```

## 📦 模块说明

### backend.api

- **app.py**: FastAPI主应用，定义所有API路由和中间件
  - `/easydata/` - Excel Mapper首页
  - `/easydata/checklist` - 检点系统页面
  - `/easydata/api/*` - REST API端点
- **token_manager.py**: OAuth2 Token鉴权管理
  - 自动获取、缓存、刷新token
  - 提供全局鉴权中间件

### backend.core

- **excel_processor.py**: Excel处理核心逻辑
  - 智能识别Excel结构（分类、柜号、BOM）
  - 根据用户配置填充标准模板
- **excel_to_json.py**: Excel到JSON转换
  - 将Excel转换为导入系统所需的JSON格式
  - 支持配置化和自动识别两种模式
- **checklist_engine.py**: 自动检点引擎
  - 语义解析检点规则
  - 自动匹配BOM并验证规则

### backend.utils

- **field_matcher.py**: 字段匹配工具
  - 基于同义词的字段匹配
  - 支持自定义synonyms_config.json
- **ai_field_matcher.py**: AI增强字段匹配
  - 使用SentenceTransformer进行语义匹配  - 可选的AI增强功能
- **llm_provider.py**: LLM服务提供者
  - 支持多种LLM后端（OpenAI, Kimi等）
  - 用于检点规则的语义理解

### backend.config

- **config.py**: 全局配置常量
  - DEFAULT_SKIP_KEYWORDS - BOM过滤关键词
  - STANDARD_FIELDS - 标准字段列表
- **format_config.py**: 用户格式配置管理
  - 保存/加载/删除用户配置

## 🔧 开发指南

### 添加新的API端点

在 `backend/api/app.py` 中添加路由：

```python
@easydata_router.post("/api/your-endpoint")
async def your_endpoint():
    # 自动带鉴权（中间件）
    return {"status": "ok"}
```

### 添加新的业务逻辑

在 `backend/core/` 下创建新模块，然后在 `app.py` 中导入使用：

```python
from backend.core.your_module import your_function
```

### 修改鉴权配置

编辑 `backend/api/token_manager.py` 中的：
- `TOKEN_URL` - OAuth2服务地址
- `CLIENT_KEY` / `CLIENT_SECRET` - 认证凭据
- `AUTH_WHITELIST` - 不需要鉴权的路径

## 📝 注意事项

1. **虚拟环境**: 开发时务必激活`.venv`虚拟环境
2. **Token鉴权**: 所有API请求（除白名单外）需要携带Bearer Token
3. **前端鉴权**: 前端通过`auth.js`自动管理token，无需手动处理
4. **BASE_PATH**: `app.py`中的`BASE_PATH`指向项目根目录，用于访问templates/static等资源

## 🔒 安全

- Token自动缓存和刷新（提前5分钟）
- 全局中间件验证所有非白名单请求
- 前端401自动重试机制

## 📚 更多文档

详见 `docs/` 目录下的各类文档。
