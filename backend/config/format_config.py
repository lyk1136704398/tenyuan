"""
格式配置管理模块
- 保存和加载格式配置（仅OSS存储，按 tenantID/memberID 隔离）
- 计算格式指纹用于自动匹配
"""
import os
import json
import hashlib
import pandas as pd
from datetime import datetime
from typing import Optional, Tuple


def _get_identities() -> Tuple[Optional[str], Optional[str]]:
    """从 TokenManager 中取出当前用户的 tenantID 和 memberID。"""
    try:
        from backend.api.token_manager import token_manager as _tm  # noqa: PLC0415
        return _tm.tenant_id, _tm.member_id
    except Exception:
        return None, None


def compute_format_fingerprint(file_path):
    """
    计算Excel格式指纹（基于结构特征，不是内容）
    相同格式的不同文件会得到相似的指纹
    """
    df = pd.read_excel(file_path, header=None, nrows=20)
    
    features = []
    for idx, row in df.iterrows():
        row_feature = []
        for col_idx, cell in enumerate(row[:12]):
            if pd.isna(cell):
                row_feature.append("_")
            elif isinstance(cell, (int, float)):
                row_feature.append("N")
            else:
                cell_str = str(cell).strip()
                # 提取关键词作为特征
                keywords = ["项目", "名称", "分类", "柜号", "柜名", "序号", 
                           "单位", "数量", "型号", "规格", "厂家", "元件"]
                found = False
                for kw in keywords:
                    if kw in cell_str:
                        row_feature.append(kw)
                        found = True
                        break
                if not found:
                    row_feature.append("T" if len(cell_str) > 15 else "S")
        features.append("|".join(row_feature))
    
    feature_str = "\n".join(features)
    fingerprint = hashlib.md5(feature_str.encode()).hexdigest()[:16]
    
    return fingerprint, feature_str


def save_format_config(config):
    """保存格式配置到OSS"""
    from backend.utils.oss_config_storage import oss_save_config  # noqa: PLC0415

    config["created_at"] = config.get("created_at") or datetime.now().isoformat()
    config["updated_at"] = datetime.now().isoformat()

    tenant_id, member_id = _get_identities()
    if not tenant_id or not member_id:
        raise ValueError("无法获取租户或用户身份，无法保存配置")
    return oss_save_config(tenant_id, member_id, config)


def load_format_config(config_name):
    """从OSS加载指定的格式配置，未找到返回None"""
    from backend.utils.oss_config_storage import oss_load_config  # noqa: PLC0415

    tenant_id, member_id = _get_identities()
    if not tenant_id or not member_id:
        return None
    return oss_load_config(tenant_id, member_id, config_name)


def list_format_configs():
    """从OSS列出所有格式配置，身份未知时返回空列表"""
    from backend.utils.oss_config_storage import oss_list_configs  # noqa: PLC0415

    tenant_id, member_id = _get_identities()
    if not tenant_id or not member_id:
        return []
    return oss_list_configs(tenant_id, member_id)


def delete_format_config(config_name):
    """从OSS删除格式配置，身份未知时返回False"""
    from backend.utils.oss_config_storage import oss_delete_config  # noqa: PLC0415

    tenant_id, member_id = _get_identities()
    if not tenant_id or not member_id:
        return False
    return oss_delete_config(tenant_id, member_id, config_name)


def save_user_preferences(preferences: dict):
    """保存用户首选项到OSS"""
    from backend.utils.oss_config_storage import oss_save_preferences  # noqa: PLC0415

    tenant_id, member_id = _get_identities()
    if not tenant_id or not member_id:
        raise ValueError("无法获取租户或用户身份，无法保存首选项")
    return oss_save_preferences(tenant_id, member_id, preferences)


def load_user_preferences() -> Optional[dict]:
    """从OSS加载用户首选项，未找到返回None"""
    from backend.utils.oss_config_storage import oss_load_preferences  # noqa: PLC0415

    tenant_id, member_id = _get_identities()
    if not tenant_id or not member_id:
        return None
    return oss_load_preferences(tenant_id, member_id)


def save_user_llm_cache(cache: dict):
    """保存当前用户的LLM缓存到OSS"""
    from backend.utils.oss_config_storage import oss_save_llm_cache  # noqa: PLC0415

    tenant_id, member_id = _get_identities()
    if not tenant_id or not member_id:
        raise ValueError("无法获取租户或用户身份，无法保存LLM缓存")
    return oss_save_llm_cache(tenant_id, member_id, cache)


def load_user_llm_cache() -> Optional[dict]:
    """从OSS加载当前用户的LLM缓存，未找到返回None"""
    from backend.utils.oss_config_storage import oss_load_llm_cache  # noqa: PLC0415

    tenant_id, member_id = _get_identities()
    if not tenant_id or not member_id:
        return None
    return oss_load_llm_cache(tenant_id, member_id)


def auto_match_config(file_path):
    """自动匹配最合适的配置（从OSS配置列表中匹配）"""
    # 读取文件内容用于匹配
    df = pd.read_excel(file_path, header=None, nrows=20)
    file_text = df.to_string()
    filename = os.path.basename(file_path)

    configs = list_format_configs()
    if not configs:
        return None

    best_match = None
    best_score = 0

    for summary in configs:
        config_name = summary.get("name")
        if not config_name:
            continue

        try:
            config = load_format_config(config_name)
            if config is None:
                continue

            score = 0

            # 检查文件名模式
            for pattern in config.get("file_patterns", []):
                if pattern.lower() in filename.lower():
                    score += 20

            # 检查关键词
            category_kw = config.get("category", {}).get("keyword", "")
            if category_kw and category_kw in file_text:
                score += 10

            cabinet_kw = config.get("cabinet", {}).get("keyword", "")
            if cabinet_kw and cabinet_kw in file_text:
                score += 10

            # 检查BOM表头关键词
            bom_keywords = config.get("bom_header", {}).get("keywords", [])
            for kw in bom_keywords:
                if kw in file_text:
                    score += 5

            if score > best_score:
                best_score = score
                best_match = config

        except Exception:
            continue

    # 只有分数足够高才返回匹配
    if best_score >= 15:
        return best_match

    return None
