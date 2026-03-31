"""
阿里云OSS格式配置存储模块
- 将用户保存的格式配置存储到OSS，按企业(tenantID)/用户(memberID)隔离
- OSS Key格式：{path_prefix}/{tenantID}/{memberID}/AICabinetBomConfig/{name}.json
- OSS配置从运行时配置文件加载（优先 APP_CONFIG_PATH，其次按 APP_ENV 的分环境文件）
- 不可用时自动降级，由 format_config.py 的调用方处理
"""
import os
import json
import logging
from typing import Optional
from backend.config.runtime_config import get_app_env, get_runtime_subconfig

logger = logging.getLogger("uvicorn.error")

# 环境标识（与 token_manager.py 保持一致）
APP_ENV = get_app_env()

# 模块级状态（懒初始化）
_oss_cfg: Optional[dict] = None
_bucket = None   # oss2.Bucket 实例
_initialized = False


def _load_oss_config() -> Optional[dict]:
    """加载当前运行时的 OSS 配置块"""
    try:
        return get_runtime_subconfig("oss")
    except Exception as e:
        logger.warning("加载OSS配置失败: %s", e)
        return None


def _init():
    """懒初始化：首次调用时读取配置并建立 Bucket 连接"""
    global _oss_cfg, _bucket, _initialized
    if _initialized:
        return
    _initialized = True

    cfg = _load_oss_config()
    if not cfg or not cfg.get("enabled", False):
        logger.info("OSS存储未启用（环境: %s）", APP_ENV)
        return

    try:
        import oss2  # noqa: PLC0415
        import urllib3  # noqa: PLC0415
        urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

        auth = oss2.Auth(cfg["access_key_id"], cfg["access_key_secret"])
        endpoint = cfg["endpoint"]
        if not endpoint.startswith("http"):
            endpoint = f"https://{endpoint}"

        _bucket = oss2.Bucket(auth, endpoint, cfg["bucket_name"], connect_timeout=30)
        _oss_cfg = cfg
        logger.info(
            "OSS存储初始化成功: endpoint=%s, bucket=%s, prefix=%s",
            endpoint,
            cfg["bucket_name"],
            cfg.get("path_prefix", ""),
        )
    except ImportError:
        logger.error("oss2 未安装，OSS存储不可用。请运行: pip install oss2")
    except Exception as e:
        logger.error("OSS存储初始化失败: %s", e)


def is_oss_available() -> bool:
    """检查OSS是否可用"""
    _init()
    return _bucket is not None


def _build_key(tenant_id: str, member_id: str, config_name: str) -> str:
    """构建OSS对象Key"""
    prefix = _oss_cfg.get("path_prefix", "exwinnerFiles")
    # 文件名安全化：仅保留字母数字和 . _ -（空格）
    safe_name = "".join(c for c in config_name if c.isalnum() or c in "._- ")
    return f"{prefix}/{tenant_id.lower()}/{member_id.lower()}/AICabinetBomConfig/{safe_name}.json"


def oss_save_config(tenant_id: str, member_id: str, config: dict) -> str:
    """保存配置到OSS，返回OSS Key"""
    _init()
    if not is_oss_available():
        raise RuntimeError("OSS存储不可用")
    key = _build_key(tenant_id, member_id, config["name"])
    data = json.dumps(config, ensure_ascii=False, indent=2).encode("utf-8")
    _bucket.put_object(key, data)
    logger.info("配置已保存到OSS: %s", key)
    return key


def oss_load_config(tenant_id: str, member_id: str, config_name: str) -> Optional[dict]:
    """从OSS加载配置，Key不存在时返回None"""
    _init()
    if not is_oss_available():
        return None
    import oss2  # noqa: PLC0415
    key = _build_key(tenant_id, member_id, config_name)
    try:
        result = _bucket.get_object(key)
        return json.loads(result.read().decode("utf-8"))
    except oss2.exceptions.NoSuchKey:
        return None
    except Exception as e:
        logger.error("OSS加载配置失败: key=%s, error=%s", key, e)
        return None


def oss_list_configs(tenant_id: str, member_id: str) -> list:
    """列举指定用户在OSS上的所有配置"""
    _init()
    if not is_oss_available():
        return []
    import oss2  # noqa: PLC0415
    prefix_path = _oss_cfg.get("path_prefix", "exwinnerFiles")
    obj_prefix = f"{prefix_path}/{tenant_id.lower()}/{member_id.lower()}/AICabinetBomConfig/"
    configs = []
    try:
        for obj in oss2.ObjectIterator(_bucket, prefix=obj_prefix):
            if not obj.key.endswith(".json"):
                continue
            # 跳过内部文件（如 __preferences__.json）
            file_basename = obj.key.split("/")[-1]
            if file_basename.startswith("__"):
                continue
            try:
                result = _bucket.get_object(obj.key)
                config = json.loads(result.read().decode("utf-8"))
                configs.append({
                    "name": config.get("name", file_basename[:-5]),
                    "description": config.get("description", ""),
                    "created_at": config.get("created_at", ""),
                    "updated_at": config.get("updated_at", ""),
                    "file_patterns": config.get("file_patterns", []),
                })
            except Exception as e:
                logger.warning("读取OSS配置失败: key=%s, error=%s", obj.key, e)
    except Exception as e:
        logger.error("列举OSS配置失败: prefix=%s, error=%s", obj_prefix, e)
    return configs


def oss_upload_bom_file(filename: str, content_bytes: bytes) -> str:
    """将源文件上传到OSS CabinetBomFile目录，返回OSS Key。失败时抛出异常。"""
    _init()
    if not is_oss_available():
        raise RuntimeError("OSS存储不可用")
    bom_prefix = _oss_cfg.get("bom_path_prefix", _oss_cfg.get("path_prefix", "exwinnerFiles").replace("exwinnerFiles", "exwinnerFile"))
    key = f"{bom_prefix}/CabinetBomFile/{filename}"
    _bucket.put_object(key, content_bytes)
    logger.info("源文件已上传到OSS: %s", key)
    return key


def oss_delete_config(tenant_id: str, member_id: str, config_name: str) -> bool:
    """删除OSS上的配置，成功返回True，Key不存在返回False"""
    _init()
    if not is_oss_available():
        return False
    import oss2  # noqa: PLC0415
    key = _build_key(tenant_id, member_id, config_name)
    try:
        _bucket.delete_object(key)
        logger.info("OSS配置已删除: %s", key)
        return True
    except oss2.exceptions.NoSuchKey:
        return False
    except Exception as e:
        logger.error("OSS删除配置失败: key=%s, error=%s", key, e)
        return False


def _build_preferences_key(tenant_id: str, member_id: str) -> str:
    """构建用户首选项的OSS Key"""
    prefix = _oss_cfg.get("path_prefix", "exwinnerFiles")
    return f"{prefix}/{tenant_id.lower()}/{member_id.lower()}/AICabinetBomConfig/__preferences__.json"


def _build_llm_cache_key(tenant_id: str, member_id: str) -> str:
    """构建用户LLM缓存的OSS Key"""
    prefix = _oss_cfg.get("path_prefix", "exwinnerFiles")
    return f"{prefix}/{tenant_id.lower()}/{member_id.lower()}/AICabinetBomConfig/__llm_cache__.json"


def oss_save_preferences(tenant_id: str, member_id: str, preferences: dict) -> str:
    """保存用户首选项到OSS，返回OSS Key"""
    _init()
    if not is_oss_available():
        raise RuntimeError("OSS存储不可用")
    key = _build_preferences_key(tenant_id, member_id)
    data = json.dumps(preferences, ensure_ascii=False, indent=2).encode("utf-8")
    _bucket.put_object(key, data)
    logger.info("用户首选项已保存到OSS: %s", key)
    return key


def oss_load_preferences(tenant_id: str, member_id: str) -> Optional[dict]:
    """从OSS加载用户首选项，Key不存在时返回None"""
    _init()
    if not is_oss_available():
        return None
    import oss2  # noqa: PLC0415
    key = _build_preferences_key(tenant_id, member_id)
    try:
        result = _bucket.get_object(key)
        return json.loads(result.read().decode("utf-8"))
    except oss2.exceptions.NoSuchKey:
        return None
    except Exception as e:
        logger.error("OSS加载用户首选项失败: key=%s, error=%s", key, e)
        return None


def oss_save_llm_cache(tenant_id: str, member_id: str, cache: dict) -> str:
    """保存用户LLM缓存到OSS，返回OSS Key"""
    _init()
    if not is_oss_available():
        raise RuntimeError("OSS存储不可用")
    key = _build_llm_cache_key(tenant_id, member_id)
    data = json.dumps(cache, ensure_ascii=False, indent=2).encode("utf-8")
    _bucket.put_object(key, data)
    logger.info("用户LLM缓存已保存到OSS: %s", key)
    return key


def oss_load_llm_cache(tenant_id: str, member_id: str) -> Optional[dict]:
    """从OSS加载用户LLM缓存，Key不存在时返回None"""
    _init()
    if not is_oss_available():
        return None
    import oss2  # noqa: PLC0415
    key = _build_llm_cache_key(tenant_id, member_id)
    try:
        result = _bucket.get_object(key)
        return json.loads(result.read().decode("utf-8"))
    except oss2.exceptions.NoSuchKey:
        return None
    except Exception as e:
        logger.error("OSS加载用户LLM缓存失败: key=%s, error=%s", key, e)
        return None
