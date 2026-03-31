# LLM大模型配置指南

## 概述

本系统的**L3层经验规则**（AI推理和AI审查规则）需要调用大语言模型API才能正常工作。目前支持以下LLM提供商：

- **通义千问（Qwen）** - 阿里云提供，推荐使用
- **OpenAI** - 支持OpenAI及兼容API
- **本地回退** - 无AI功能，仅用于开发测试

## 当前使用的模型

系统默认使用：**通义千问 (Qwen)**

- 模型版本由环境变量 `QWEN_MODEL` 控制
- 默认使用 `qwen-turbo`（性价比最高）
- 可选：`qwen-plus`（更强）、`qwen-max`（最强但最贵）

## 快速配置步骤

### 方式1: 使用通义千问（推荐）

1. **获取API Key**
   - 访问：https://dashscope.console.aliyun.com/apiKey
   - 登录阿里云账号（需实名认证）
   - 点击"创建API-KEY"获取密钥

2. **配置环境变量**

   **Windows PowerShell:**
   ```powershell
   # 临时设置（仅当前终端有效）
   $env:DASHSCOPE_API_KEY = "sk-your-api-key-here"
   
   # 永久设置（推荐）
   [System.Environment]::SetEnvironmentVariable('DASHSCOPE_API_KEY', 'sk-your-api-key-here', 'User')
   ```

   **Linux/Mac:**
   ```bash
   # 临时设置
   export DASHSCOPE_API_KEY="sk-your-api-key-here"
   
   # 永久设置（添加到 ~/.bashrc 或 ~/.zshrc）
   echo 'export DASHSCOPE_API_KEY="sk-your-api-key-here"' >> ~/.bashrc
   source ~/.bashrc
   ```

3. **（可选）选择模型**
   ```powershell
   # 使用更强的模型
   $env:QWEN_MODEL = "qwen-plus"
   ```

4. **重启服务**
   - 配置环境变量后需重启Python服务才能生效

### 方式2: 使用OpenAI或兼容API

```powershell
$env:LLM_PROVIDER = "openai"
$env:OPENAI_API_KEY = "sk-your-openai-key"
$env:OPENAI_MODEL = "gpt-4o-mini"  # 或其他模型

# 如使用自定义API地址（如Azure、本地部署）
$env:OPENAI_BASE_URL = "https://your-api-endpoint.com/v1"
```

### 方式3: 使用.env文件（跨平台）

1. 复制 `.env.example` 为 `.env`
2. 编辑 `.env` 文件，填入实际配置
3. 安装python-dotenv（如未安装）：
   ```bash
   pip install python-dotenv
   ```
4. 在 `run.py` 中添加：
   ```python
   from dotenv import load_dotenv
   load_dotenv()
   ```

## 费用说明

### 通义千问定价（2026年）

| 模型 | 输入价格 | 输出价格 | 适用场景 |
|------|---------|---------|---------|
| qwen-turbo | ¥0.3/百万tokens | ¥0.6/百万tokens | 日常使用，性价比高 ✅ |
| qwen-plus | ¥0.8/百万tokens | ¥2/百万tokens | 复杂推理 |
| qwen-max | ¥4/百万tokens | ¥12/百万tokens | 最高质量 |

**L3规则单次调用成本估算：**
- 平均每柜BOM约200-500 tokens
- 使用qwen-turbo：约 ¥0.0003 ~ ¥0.001 / 柜
- 一份报价100个柜：约 ¥0.03 ~ ¥0.10

## 验证配置

配置完成后，可通过以下方式验证：

```python
# 在Python中测试
from backend.config.config import get_llm_config
config = get_llm_config()
print(config)

# 测试LLM调用
from backend.utils.llm_provider import get_llm_provider
provider = get_llm_provider()
response = provider.chat("你好，请回复OK")
print(response)
```

或直接运行校验系统，查看日志：
```
[ValidationEngine] LLM Provider已初始化: QwenProvider, 模型: qwen-turbo
```

## L3规则说明

配置LLM后，以下规则类型才能正常工作：

- **ai_inference** - AI推理规则（如保护配置推荐、CT精度分析）
- **ai_review** - AI整体审查规则（全面检查BOM合理性）

如果未配置LLM：
- L1、L2规则正常工作
- L3规则会跳过执行，结果显示"未配置大模型"

## 故障排查

### 问题1: L3规则执行失败

**症状：** 规则状态显示"执行出错"或"跳过"

**排查步骤：**
1. 检查环境变量是否正确配置：
   ```powershell
   $env:DASHSCOPE_API_KEY  # 应显示API Key
   ```
2. 检查API Key是否有效（访问控制台验证）
3. 查看服务日志是否有错误信息
4. 重启Python服务

### 问题2: API调用超时

**解决方案：**
- 检查网络连接
- 增加超时时间（在 `llm_provider.py` 中修改 `timeout=30` 参数）
- 考虑使用缓存减少API调用

### 问题3: 费用控制

**建议：**
- 使用 `qwen-turbo` 模型（最便宜）
- 测试时使用小批量数据
- 设置API调用频率限制
- 阿里云控制台可设置费用上限

## 更新配置无需重启的方法

如需动态更新配置，可在代码中调用：

```python
import os
os.environ['QWEN_MODEL'] = 'qwen-plus'

# 强制重新初始化LLM Provider
from backend.core import quotation_validator
if hasattr(quotation_validator, '_llm_provider'):
    quotation_validator._llm_provider = None
```

## 参考链接

- 通义千问官网：https://tongyi.aliyun.com/qianwen
- 通义千问API文档：https://help.aliyun.com/document_detail/2712195.html
- API Key管理：https://dashscope.console.aliyun.com/apiKey
- 价格说明：https://help.aliyun.com/document_detail/2712581.html
