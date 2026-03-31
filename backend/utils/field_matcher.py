"""
字段匹配工具模块
- 支持同义词配置文件
- 支持模糊匹配兜底
"""
import os
import json
from difflib import SequenceMatcher

# 配置文件路径
CONFIG_FILE = os.path.join(os.path.dirname(__file__), "synonyms_config.json")

# 缓存配置
_config_cache = None


def load_synonyms_config():
    """加载同义词配置"""
    global _config_cache
    
    if _config_cache is not None:
        return _config_cache
    
    if os.path.exists(CONFIG_FILE):
        with open(CONFIG_FILE, "r", encoding="utf-8") as f:
            _config_cache = json.load(f)
    else:
        # 默认配置
        _config_cache = {
            "cabinet_fields": {},
            "bom_columns": {},
            "cabinet_info_keywords": [],
            "category_keywords": [],
            "bom_header_keywords": [],
            "summary_keywords": []
        }
    
    return _config_cache


def reload_config():
    """重新加载配置（配置文件更新后调用）"""
    global _config_cache
    _config_cache = None
    return load_synonyms_config()


def fuzzy_match(source, targets, threshold=0.5):
    """
    模糊字符串匹配
    
    Args:
        source: 源字符串
        targets: 目标字符串列表
        threshold: 相似度阈值 (0-1)
    
    Returns:
        (匹配的目标, 相似度分数) 或 (None, 0)
    """
    if not source or not targets:
        return None, 0
    
    # 去除空格后比较
    source_clean = source.replace(" ", "").replace("　", "")
    
    best_match = None
    best_score = 0
    
    for target in targets:
        target_clean = target.replace(" ", "").replace("　", "")
        
        # 计算相似度
        score = SequenceMatcher(None, source_clean, target_clean).ratio()
        
        # 额外检查：如果一个包含另一个，提高分数
        if source_clean in target_clean or target_clean in source_clean:
            score = max(score, 0.8)
        
        if score > best_score:
            best_score = score
            best_match = target
    
    if best_score >= threshold:
        return best_match, best_score
    
    return None, 0


def match_cabinet_field(field_name):
    """
    匹配柜信息字段到标准字段名
    
    Args:
        field_name: 上传文件中的字段名（如"箱柜型号"）
    
    Returns:
        标准字段名（如"型号"）或 None
    """
    config = load_synonyms_config()
    cabinet_fields = config.get("cabinet_fields", {})
    
    field_name_clean = field_name.replace(" ", "").replace("　", "")
    
    # 第1步：精确匹配同义词
    for std_field, synonyms in cabinet_fields.items():
        for syn in synonyms:
            syn_clean = syn.replace(" ", "").replace("　", "")
            if field_name_clean == syn_clean:
                return std_field
            # 包含匹配
            if syn_clean in field_name_clean or field_name_clean in syn_clean:
                return std_field
    
    # 第2步：模糊匹配
    all_std_fields = list(cabinet_fields.keys())
    matched, score = fuzzy_match(field_name, all_std_fields, threshold=0.6)
    if matched:
        return matched
    
    return None


def match_bom_column(column_name, target_columns=None):
    """
    匹配BOM列名到标准列名
    
    Args:
        column_name: 上传文件中的列名（如"物料名称"）
        target_columns: 目标列名列表（如果为None，使用配置中的所有标准列）
    
    Returns:
        标准列名（如"元件名称"）或 None
    """
    config = load_synonyms_config()
    bom_columns = config.get("bom_columns", {})
    
    column_name_clean = column_name.replace(" ", "").replace("　", "")
    
    # 确定要匹配的目标列
    if target_columns:
        # 只在指定的目标列中匹配
        search_columns = {k: v for k, v in bom_columns.items() if k in target_columns}
    else:
        search_columns = bom_columns
    
    # 第1步：精确匹配同义词
    for std_col, synonyms in search_columns.items():
        for syn in synonyms:
            syn_clean = syn.replace(" ", "").replace("　", "")
            if column_name_clean == syn_clean:
                return std_col
            # 包含匹配
            if syn_clean in column_name_clean or column_name_clean in syn_clean:
                return std_col
    
    # 第2步：模糊匹配
    all_std_cols = list(search_columns.keys())
    matched, score = fuzzy_match(column_name, all_std_cols, threshold=0.5)
    if matched:
        return matched
    
    return None


def get_cabinet_field_synonyms():
    """获取柜信息字段同义词配置"""
    config = load_synonyms_config()
    return config.get("cabinet_fields", {})


def get_bom_column_synonyms():
    """获取BOM列同义词配置"""
    config = load_synonyms_config()
    return config.get("bom_columns", {})


def get_keywords(keyword_type):
    """
    获取关键词列表
    
    Args:
        keyword_type: 关键词类型
            - "cabinet_info": 柜信息关键词
            - "category": 分类关键词
            - "bom_header": BOM表头关键词
            - "summary": 汇总关键词
    
    Returns:
        关键词列表
    """
    config = load_synonyms_config()
    
    type_map = {
        "cabinet_info": "cabinet_info_keywords",
        "category": "category_keywords",
        "bom_header": "bom_header_keywords",
        "summary": "summary_keywords"
    }
    
    key = type_map.get(keyword_type, keyword_type + "_keywords")
    return config.get(key, [])


def is_match_any_keyword(text, keyword_type):
    """
    检查文本是否包含指定类型的任意关键词
    
    Args:
        text: 要检查的文本
        keyword_type: 关键词类型
    
    Returns:
        bool
    """
    keywords = get_keywords(keyword_type)
    return any(kw in text for kw in keywords)


# 便捷函数
def get_cabinet_keywords():
    """获取柜信息关键词"""
    return get_keywords("cabinet_info")


def get_category_keywords():
    """获取分类关键词"""
    return get_keywords("category")


def get_bom_header_keywords():
    """获取BOM表头关键词"""
    return get_keywords("bom_header")


def get_summary_keywords():
    """获取汇总关键词"""
    return get_keywords("summary")
