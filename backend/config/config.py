# 默认过滤关键词（模糊匹配，包含即过滤）
# 修改此列表即可调整默认值，无需改动其他代码
DEFAULT_SKIP_KEYWORDS = [
    "小计", "合计", "总计", "费", "税金", "利润",
]

# 标准模板表头字段（含分类、柜号、项目名、BOM 列，用于 AI 列映射）
STANDARD_FIELDS = [
    "项目名称",
    "分类名称",
    "柜型",
    "设备分类",
    "箱柜柜号",
    "柜号",
    "物料编码",
    "物料名称",
    "元件名称",  # 与"物料名称"同义
    "型号规格",  # 修正：与模板表头一致
    "规格型号",  # 保留兼容
    "品牌",
    "生产厂家",  # 与"品牌"同义
    "厂商",      # 与"品牌"同义
    "单位",
    "数量",
    "单价",
    "总价",
    "金额",      # 与"总价"同义
    "BOM层级",
    "备注",
]
# ============================================
# LLM 大模型配置
# ============================================
import os
from backend.config.runtime_config import get_runtime_subconfig

# LLM提供者类型: "qwen"=通义千问, "openai"=OpenAI兼容, "local"=本地回退
LLM_PROVIDER_TYPE = os.environ.get("LLM_PROVIDER", "qwen")

# 通义千问配置
QWEN_API_KEY = os.environ.get("DASHSCOPE_API_KEY", "")
QWEN_MODEL = os.environ.get("QWEN_MODEL", "qwen-turbo")  # qwen-turbo(便宜) / qwen-plus(更强) / qwen-max(最强)

# OpenAI兼容配置（如使用兼容API）
OPENAI_API_KEY = os.environ.get("OPENAI_API_KEY", "")
OPENAI_MODEL = os.environ.get("OPENAI_MODEL", "gpt-4o-mini")
OPENAI_BASE_URL = os.environ.get("OPENAI_BASE_URL", None)  # 自定义API地址

def _load_llm_env_config() -> dict:
    """读取当前运行时配置中的 llm 配置块（可选）"""
    try:
        return get_runtime_subconfig("llm")
    except Exception:
        return {}


def get_llm_config() -> dict:
    """获取LLM配置字典（优先级：运行时配置文件 > 环境变量 > 默认值）"""
    env_llm = _load_llm_env_config()

    config = {
        "provider_type": env_llm.get("provider_type", LLM_PROVIDER_TYPE),
    }

    provider = config["provider_type"]
    if provider == "qwen":
        cfg = {
            "api_key": env_llm.get("api_key") or QWEN_API_KEY,
            "model": env_llm.get("model") or QWEN_MODEL,
        }
        if env_llm.get("api_url"):
            cfg["api_url"] = env_llm["api_url"]
        config.update(cfg)
    elif provider == "openai":
        config.update({
            "api_key": env_llm.get("api_key") or OPENAI_API_KEY,
            "model": env_llm.get("model") or OPENAI_MODEL,
            "base_url": env_llm.get("api_url") or OPENAI_BASE_URL,
        })

    return config