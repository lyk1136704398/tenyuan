"""
按柜子一一对应解析为JSON：
- 解析上传文件每个柜：分类行 → 柜信息行 → 柜BOM表头 → BOM数据
- 输出为分类 -> 柜子 -> BOM数据的JSON格式
"""
import warnings
import io
import re
import json
import logging
import pandas as pd
from openpyxl import load_workbook

logger = logging.getLogger(__name__)

# 导入字段匹配模块
from backend.utils.field_matcher import (
    get_cabinet_field_synonyms, get_bom_column_synonyms,
    match_cabinet_field, match_bom_column, fuzzy_match,
    get_cabinet_keywords, get_category_keywords,
    get_bom_header_keywords, get_summary_keywords
)


class _SuppressPrintAreaWarning:
    def __enter__(self):
        self._cm = warnings.catch_warnings()
        self._cm.__enter__()
        warnings.filterwarnings("ignore", message=r"Print area cannot be set to Defined name")
        return self

    def __exit__(self, *args):
        return self._cm.__exit__(*args)


# 关键词（从配置文件加载，带默认值兜底）
def _get_keywords_with_fallback(getter, fallback):
    """获取关键词，如果配置为空则使用默认值"""
    keywords = getter()
    return keywords if keywords else fallback

CATEGORY_KEYWORDS = ["分类名称：", "分类名称:", "分类：", "分类:", "设备分类"]
CABINET_INFO_KEYWORDS = ["柜名：", "柜名:", "柜号：", "柜号:", "箱柜", "柜型", "设备编号：", "设备编号:", "设备编号"]  
BOM_HEADER_KEYWORDS = ["元器件名", "元件名称", "产品名称", "物料名称", "序号"]
SUMMARY_KEYWORDS = ["合计", "汇总", "小计", "总计"]

STD_CABINET_ROW_PATTERNS = ["柜号：", "1-1", "1-2", "1-3", "2-1"]  # 标准模板柜号行开头


def _cell_str(v):
    """单元格转字符串"""
    if pd.isna(v):
        return ""
    if hasattr(v, "iloc"):
        return str(v.iloc[0]) if len(v) else ""
    return str(v)


def _row_first_str(row):
    """取行首单元格字符串"""
    return _cell_str(row.iloc[0]) if len(row) else ""


def _row_all_str(row):
    """整行转字符串"""
    return "".join(_cell_str(row.iloc[i]) for i in range(len(row)))


def _parse_uploaded_cabinets(raw):
    """
    解析上传文件（原始行，header=None）。
    返回: [(category_name, [(cabinet_info_row, bom_header, [bom_data_row, ...]), ...]), ...]
    - cabinet_info_row: 柜信息行（整行数据，包含柜名、柜号等）
    - bom_header: 该柜的BOM表头列名列表
    - bom_data_row: BOM数据行（与bom_header对应）
    """
    # 自动检测全局表头：扫描前几行，找到包含BOM表头关键词的行
    global_header = None
    for scan_idx in range(min(5, len(raw))):
        scan_row = raw.iloc[scan_idx]
        scan_str = _row_all_str(scan_row)
        scan_first = _row_first_str(scan_row)
        if any(k in scan_str for k in BOM_HEADER_KEYWORDS) and (scan_first == "" or scan_first == "序号" or scan_first == "序"):
            global_header = [_cell_str(scan_row.iloc[i]) for i in range(len(scan_row))]
            break
    # 回退：如果没找到BOM表头，使用第二行
    if global_header is None and len(raw) > 1:
        global_header = [_cell_str(raw.iloc[1].iloc[i]) for i in range(len(raw.iloc[1]))]
    
    sections = []  # [(category, [cabinets])]
    current_category = None
    current_cabinets = []
    current_cabinet_info = None
    current_bom_header = None
    current_bom_rows = []
    last_bom_header = None  # 保存上一个BOM表头，用于后续柜无子表头时复用
    
    idx = 0
    while idx < len(raw):
        row = raw.iloc[idx]
        first = _row_first_str(row)
        row_str = _row_all_str(row)
        
        # 分类名称行
        if any(k in first for k in CATEGORY_KEYWORDS):
            # 保存上一个柜
            if current_cabinet_info is not None or current_bom_rows:
                h = current_bom_header if current_bom_header else (last_bom_header or global_header)
                current_cabinets.append((current_cabinet_info, h, current_bom_rows))
            # 保存上一个分类
            if current_category is not None or current_cabinets:
                sections.append((current_category or "", current_cabinets))
            # 保存当前BOM表头供跨分类复用
            if current_bom_header:
                last_bom_header = current_bom_header
            # 提取分类名
            current_category = ""
            # 方法1：检查第一列冒号后的内容
            if "：" in first or ":" in first:
                normalized = first.replace("：", ":")
                parts = normalized.split(":", 1)
                if len(parts) > 1 and parts[1].strip():
                    current_category = parts[1].strip()
            
            # 方法2：如果第一列没有分类名，从后续列获取
            if not current_category:
                for c in range(1, min(8, len(row))):
                    v = _cell_str(row.iloc[c])
                    # 跳过空值和可能的标签
                    if v and not any(k in v for k in ["分类", "名称", ":"]):
                        current_category = v
                        break
            current_cabinets = []
            current_cabinet_info = None
            current_bom_header = None
            current_bom_rows = []
            idx += 1
            continue
        
        # 汇总行
        if any(k in row_str for k in SUMMARY_KEYWORDS):
            if current_cabinet_info is not None or current_bom_rows:
                h = current_bom_header if current_bom_header else (last_bom_header or global_header)
                current_cabinets.append((current_cabinet_info, h, current_bom_rows))
            # 保存BOM表头供后续柜复用
            if current_bom_header:
                last_bom_header = current_bom_header
            current_cabinet_info = None
            current_bom_header = None
            current_bom_rows = []
            idx += 1
            continue
        
        # 柜信息行（含"柜名："或"柜号："）
        if any(k in row_str for k in CABINET_INFO_KEYWORDS):
            if current_cabinet_info is not None or current_bom_rows:
                h = current_bom_header if current_bom_header else (last_bom_header or global_header)
                current_cabinets.append((current_cabinet_info, h, current_bom_rows))
            # 保存BOM表头供后续柜复用
            if current_bom_header:
                last_bom_header = current_bom_header
            current_cabinet_info = row  # 整行保存
            current_bom_header = None
            current_bom_rows = []
            idx += 1
            continue
        
        # BOM表头行（元器件名、元件名称等）
        # 条件：包含BOM关键词 + 第一格为空或为"序号"/"序"
        # 支持全局表头在文件头部（柜信息之前）的情况
        is_bom_header = any(k in row_str for k in BOM_HEADER_KEYWORDS)
        first_is_seq = first == "" or first == "序号" or first == "序"
        if is_bom_header and first_is_seq:
            bom_header_data = [_cell_str(row.iloc[i]) for i in range(len(row))]
            last_bom_header = bom_header_data
            if current_cabinet_info is not None:
                current_bom_header = bom_header_data
            idx += 1
            continue
        
        # 空行
        if row.isnull().all():
            idx += 1
            continue
        
        # BOM数据行 - 如果没有当前表头，尝试使用上一个表头（共用表头场景）
        if current_cabinet_info is not None and current_bom_header is None and last_bom_header:
            current_bom_header = last_bom_header
        
        if current_cabinet_info is not None:
            row_data = [row.iloc[i] if i < len(row) else None for i in range(len(row))]
            current_bom_rows.append(row_data)
        
        idx += 1
    
    # 保存最后一个柜
    if current_cabinet_info is not None or current_bom_rows:
        h = current_bom_header if current_bom_header else (last_bom_header or global_header)
        current_cabinets.append((current_cabinet_info, h, current_bom_rows))
    # 保存最后一个分类
    if current_category is not None or current_cabinets:
        sections.append((current_category or "", current_cabinets))
    
    return sections


def _extract_cabinet_number(cab_info):
    """从柜信息行提取柜号"""
    if cab_info is None:
        return None
    
    cabinet_number = None
    for c in range(len(cab_info)):
        s = _cell_str(cab_info.iloc[c])
        # 情况1：柜号在同一单元格，格式如"柜号:Z-ZAP1"或"柜号：01"
        if "柜号：" in s or "柜号:" in s:
            parts = s.replace("：", ":").split(":", 1)
            if len(parts) >= 2 and parts[1].strip():
                cabinet_number = parts[1].strip()
                break
            if c + 1 < len(cab_info):
                cabinet_number = _cell_str(cab_info.iloc[c + 1])
                break
    
    # 情况2：如果没找到，尝试第二列
    if not cabinet_number and len(cab_info) > 1:
        second_val = _cell_str(cab_info.iloc[1])
        if second_val and "柜" not in second_val and "数量" not in second_val:
            cabinet_number = second_val
    
    return cabinet_number


def parse_excel_to_json(client_data):
    """
    解析Excel文件为JSON格式：分类 -> 柜子 -> BOM数据
    
    参数:
        client_data: 上传文件的 BytesIO 对象
    
    返回:
        JSON字符串，包含解析后的数据结构
    """
    # 1. 解析上传文件
    with _SuppressPrintAreaWarning():
        raw = pd.read_excel(client_data, header=None)
    uploaded_sections = _parse_uploaded_cabinets(raw)
    
    # 2. 构建JSON结构
    result = []
    
    for cat_idx, (cat_name, cabinets) in enumerate(uploaded_sections):
        category_data = {
            "category_name": cat_name if cat_name else f"分类{cat_idx + 1}",
            "cabinets": []
        }
        
        for cab_idx, (cab_info, bom_header, bom_rows) in enumerate(cabinets):
            # 从柜信息行提取各字段（柜号、型号、名称、备注等）
            cabinet_field_synonyms = get_cabinet_field_synonyms()
            
            cabinet_fields = {}
            if cab_info is not None:
                for c in range(len(cab_info)):
                    val = _cell_str(cab_info.iloc[c])
                    if val:
                        # 解析"字段：值"格式
                        if '：' in val or ':' in val:
                            parts = val.replace('：', ':').split(':', 1)
                            field_name = parts[0].strip()
                            field_value = parts[1].strip() if len(parts) > 1 else ''
                            
                            # 如果冒号后面没有值，尝试从下一个单元格获取
                            if not field_value and c + 1 < len(cab_info):
                                next_val = _cell_str(cab_info.iloc[c + 1])
                                if next_val and '：' not in next_val and ':' not in next_val:
                                    field_value = next_val
                            
                            # 映射到标准字段名
                            for std_field, synonyms in cabinet_field_synonyms.items():
                                if field_name in synonyms or any(syn in field_name for syn in synonyms):
                                    cabinet_fields[std_field] = field_value
                                    break
                            else:
                                if field_value:  # 只有有值时才存储
                                    cabinet_fields[field_name] = field_value
                        elif c + 1 < len(cab_info):
                            # 可能是标签在当前列，值在下一列
                            next_val = _cell_str(cab_info.iloc[c + 1])
                            if next_val:
                                for std_field, synonyms in cabinet_field_synonyms.items():
                                    if val in synonyms or any(syn in val for syn in synonyms):
                                        cabinet_fields[std_field] = next_val
                                        break
            
            # 构建BOM数据列表
            bom_data_list = []
            bom_header_stripped = [str(h).strip() if h else "" for h in bom_header] if bom_header else []
            
            for row_data in bom_rows:
                bom_item = {}
                for idx, header in enumerate(bom_header_stripped):
                    if idx < len(row_data) and row_data[idx] is not None:
                        bom_item[header] = row_data[idx]
                if bom_item:  # 只添加非空项
                    bom_data_list.append(bom_item)
            
            cabinet_data = {
                "cabinet_info": cabinet_fields,
                "cabinet_id": f"{cat_idx + 1}-{cab_idx + 1}",
                "bom_header": bom_header_stripped,
                "bom_data": bom_data_list
            }
            
            category_data["cabinets"].append(cabinet_data)
        
        result.append(category_data)
    
    return json.dumps(result, ensure_ascii=False, indent=2)


def _generate_uuid():
    """生成UUID"""
    import uuid
    return str(uuid.uuid4())


def _decode_mapped_column(value):
    if not value:
        return "", None

    if isinstance(value, dict):
        name = str(value.get("name") or "").strip()
        index = value.get("index")
        if isinstance(index, float) and index.is_integer():
            index = int(index)
        return name, index if isinstance(index, int) else None

    if isinstance(value, str):
        stripped = value.strip()
        if not stripped:
            return "", None
        if stripped.startswith("{"):
            try:
                parsed = json.loads(stripped)
            except Exception:
                parsed = None
            if isinstance(parsed, dict):
                name = str(parsed.get("name") or "").strip()
                index = parsed.get("index")
                if isinstance(index, float) and index.is_integer():
                    index = int(index)
                return name, index if isinstance(index, int) else None
        return stripped, None

    return str(value).strip(), None


def _resolve_mapped_bom_header(idx, header, exact_index_mapping, header_name_mapping, explicit_std_fields):
    if idx in exact_index_mapping:
        return exact_index_mapping[idx], 2
    if header in header_name_mapping:
        return header_name_mapping[header], 1
    if header in explicit_std_fields:
        return None, -1
    return header, 0


def _validate_import_required_config(config):
    bom_header = config.get("bom_header") or {}
    if not bom_header.get("row"):
        raise ValueError("BOM表头行必选")

    cabinet_cfg = config.get("cabinet") or {}
    field_mapping = cabinet_cfg.get("fieldMapping") or {}
    cabinet_no = field_mapping.get("柜号") or {}
    cabinet_no_value = cabinet_no.get("value") if isinstance(cabinet_no, dict) else cabinet_no
    cabinet_no_text = str(cabinet_no_value or "").strip()
    if not cabinet_no_text or cabinet_no_text in ("(空)", "(待填充)"):
        raise ValueError("柜号必填")


def parse_excel_with_config_to_json(client_data, config):
    """
    使用用户配置解析Excel文件为JSON格式
    
    参数:
        client_data: 上传文件的 BytesIO 对象
        config: 配置字典，结构如下:
            {
                "name": "配置名称",
                "category": {"keyword": "分类名称", "keyword_col": 1, "value_col": 2},
                "cabinet": {"keyword": "柜号", "value_col": 4},
                "bom_header": {"row": 5, "keywords": ["元件名称"]},
                "column_mapping": {
                    "元件名称": "物品名称",
                    "型号规格": "最终报价型号",
                    ...
                }
            }
    
    返回:
        JSON字符串，包含解析后的数据结构
    """
    # 1. 读取上传文件（支持指定 sheet）
    sheet_name = config.get("baseline_sheet_name") or config.get("sheet_name", None)
    with _SuppressPrintAreaWarning():
        if sheet_name:
            raw = pd.read_excel(client_data, header=None, sheet_name=sheet_name)
        else:
            raw = pd.read_excel(client_data, header=None)
    
    # 2. 根据配置解析分类和柜子
    sections = []  # [(category_name, [(cab_info, cab_raw_rows, bom_header, bom_rows), ...])]
    current_category = None
    current_cabinets = []
    current_cabinet_info = None
    current_cabinet_raw_rows = {}  # 保存原始多行数据 {row_offset: row_data}
    current_bom_header = None
    current_bom_rows = []
    last_bom_header = None  # 保存上一个BOM表头，用于共用表头的情况
    
    # 分类配置 - 如果用户跳过了分类，config.get("category") 返回 None
    cat_config = config.get("category")
    skip_category_detection = cat_config is None  # 是否跳过分类检测
    cat_keyword = cat_config.get("keyword", "") if cat_config else ""
    cat_value_col = cat_config.get("value_col", 2) - 1 if cat_config else 1
    cat_non_empty_cols = cat_config.get("non_empty_cols") if cat_config else None  # 分类行非空列结构
    cat_start_row = cat_config.get("row", 1) - 1 if cat_config else 0  # 分类行起始位置（0-based），之前的行是文件头部
    
    cab_config = config.get("cabinet") or {}
    cab_keyword = cab_config.get("keyword", "柜号") if cab_config else "柜号"
    cab_value_col = cab_config.get("value_col", 4) - 1 if cab_config else 3
    cab_rows = sorted(set(cab_config.get("rows", []))) if cab_config else []  # 多行柜信息的行号列表
    # 优先使用用户明确标记的起始行（cabinet.row），避免被自动识别到的更早行干扰
    cab_first_row = cab_config.get("row") if cab_config and cab_config.get("row") else (cab_rows[0] if cab_rows else None)
    
    # 获取配置中柜号所在的列（提前获取，避免每行重复计算）
    cab_field_mapping = cab_config.get('fieldMapping', {})
    cabinet_id_col = None
    cabinet_id_row_offset = None
    if cab_field_mapping and cab_field_mapping.get('柜号'):
        cabinet_id_col = cab_field_mapping['柜号'].get('col')
        cabinet_id_row = cab_field_mapping['柜号'].get('row')
        if cab_first_row and cabinet_id_row:
            try:
                cabinet_id_row_offset = int(cabinet_id_row) - int(cab_first_row)
            except Exception:
                cabinet_id_row_offset = None
    logger.info("柜号检测配置: keyword='%s', cabinet_id_col=%s, cab_first_row=%s", cab_keyword, cabinet_id_col, cab_first_row)
    # 计算多行柜信息的行间距（用于识别同一柜的多行信息）
    # 安全过滤：只保留合理的行偏移（≤5行），忽略来自远端行（如总计行）的大偏移
    cab_row_offsets = []
    if len(cab_rows) > 1:
        MAX_REASONABLE_OFFSET = 5
        cab_row_offsets = [cab_rows[i] - cab_rows[0] for i in range(1, len(cab_rows)) if (cab_rows[i] - cab_rows[0]) <= MAX_REASONABLE_OFFSET]
    
    # 预检测 fieldMapping 中引用了汇总行（总计/合计等）的字段
    # 这些字段的值需要从每个柜子各自的汇总行读取，而不是使用配置中的固定值
    _summary_field_configs = {}
    if cab_field_mapping and cab_first_row:
        for _fn, _mi in cab_field_mapping.items():
            if _mi and isinstance(_mi, dict) and _mi.get('row') and _mi.get('col'):
                _m_row_0 = _mi['row'] - 1  # 0-based
                if 0 <= _m_row_0 < len(raw):
                    _row_text = "".join(str(v) if pd.notna(v) else "" for v in raw.iloc[_m_row_0])
                    for _skw in ["总计", "合计", "汇总"]:
                        if _skw in _row_text:
                            _summary_field_configs[_fn] = {
                                'col': _mi['col'] - 1,
                                'keyword': _skw,
                            }
                            break
    if _summary_field_configs:
        logger.info("检测到汇总行字段映射: %s", {k: v['keyword'] for k, v in _summary_field_configs.items()})

    bom_config = config.get("bom_header") or {}
    bom_keywords = bom_config.get("keywords", ["元件名称", "物品名称"]) if bom_config else ["元件名称", "物品名称"]
    bom_header_row = bom_config.get("row") if bom_config else None  # BOM表头行号（1-based）
    # 严格模式：后续柜严格按第一柜（或配置指定行）的BOM表头解析
    strict_first_bom_header = config.get("strict_first_bom_header", True)
    locked_bom_header = None
    configured_bom_header_idx = (bom_header_row - 1) if isinstance(bom_header_row, int) and bom_header_row > 0 else None
    
    # 扩展BOM关键词：合并用户配置的关键词和默认的BOM表头关键词
    # 适配特殊模板：全局BOM表头在文件头部，每个柜内可能有子表头（列名不同）
    # 例如全局表头含"物品名称"，子表头含"元件名称"，两者都应被识别为BOM表头行
    _DEFAULT_BOM_HEADER_KW = ["元器件名", "元件名称", "产品名称", "物料名称", "物品名称"]
    all_bom_keywords = list(set(bom_keywords + _DEFAULT_BOM_HEADER_KW))
    
    # 特殊模式：柜信息和BOM表头在同一行（用户配置的行号相同）
    cabinet_bom_same_row_mode = False
    if cab_first_row is not None and bom_header_row is not None:
        cabinet_bom_same_row_mode = (cab_first_row == bom_header_row)
    
    # 柜子开始前标识关键词（遇到这些行表示新柜子开始前的信息行）
    cabinet_start_keywords = config.get("cabinet_start_keywords") or []
    
    # 过滤关键词（提前加载，分类检测时需要排除这些行）
    skip_row_keywords = config.get("skip_row_keywords") or []
    
    # 记录需要跳过的柜信息后续行索引
    cabinet_skip_rows = set()
    
    # 分类和柜信息在同一行时（如配电箱报价清单格式），分类检测后不应跳过柜信息检测
    category_cabinet_same_row = (
        not skip_category_detection and
        cab_first_row is not None and
        cat_start_row == (cab_first_row - 1)  # cat_start_row是0-based，cab_first_row是1-based
    )
    
    for idx in range(len(raw)):
        # 跳过柜信息的后续行（已在柜信息行检测时收集过了）
        if idx in cabinet_skip_rows:
            continue
        
        row = raw.iloc[idx]
        row_str = "".join(str(v) if pd.notna(v) else "" for v in row)
        row_str_compact = re.sub(r"\s+", "", row_str)
        first_cell = str(row.iloc[0]) if pd.notna(row.iloc[0]) else ""

        # 优先锁定配置中的BOM表头行，作为全局唯一表头
        if strict_first_bom_header and locked_bom_header is None and bom_header_row and idx == (bom_header_row - 1):
            locked_bom_header = [str(v).strip() if pd.notna(v) else "" for v in row]
            last_bom_header = locked_bom_header
        
        # 先检测是否是 BOM 表头行（使用扩展关键词，同时识别全局表头和子表头）
        # 关键：配置中明确指定的BOM表头行强制标记为True，防止关键词不匹配时被误判为分类行
        if configured_bom_header_idx is not None and idx == configured_bom_header_idx:
            is_bom_header_row = True
        else:
            is_bom_header_row = any(kw in row_str for kw in all_bom_keywords) and (first_cell == "" or "序" in first_cell)
        
        # 检测分类行（如果用户跳过了分类，则不检测）
        # 只在配置的分类行位置及之后检测，之前的行是文件头部信息
        # 排除：过滤关键词行、柜子结束标识行
        is_category_row = False
        is_skip_or_end_row = (skip_row_keywords and any(re.sub(r"\s+", "", str(kw)) in row_str_compact for kw in skip_row_keywords if kw)) or \
                             (cabinet_start_keywords and any(re.sub(r"\s+", "", str(kw)) in row_str_compact for kw in cabinet_start_keywords if kw))
        
        if not skip_category_detection and idx >= cat_start_row and not is_bom_header_row and not is_skip_or_end_row:
            if cat_keyword and cat_keyword in row_str:
                # 方式1：关键词匹配（如 "分类名称：xxx"）
                is_category_row = True
            elif cat_non_empty_cols is not None:
                if not (current_category is not None and not current_cabinets and current_cabinet_info is None):
                    row_non_empty_cols = []
                    for ci in range(len(row)):
                        if pd.notna(row.iloc[ci]) and str(row.iloc[ci]).strip():
                            row_non_empty_cols.append(ci)
                    
                    cat_val_in_row = cat_value_col < len(row) and pd.notna(row.iloc[cat_value_col]) and str(row.iloc[cat_value_col]).strip()
                    similar_structure = len(row_non_empty_cols) <= len(cat_non_empty_cols) + 2 and len(row_non_empty_cols) <= 3
                    
                    if cat_val_in_row and similar_structure:
                        cat_cell_val = str(row.iloc[cat_value_col]).strip()
                        is_pure_number = cat_cell_val.replace('.', '', 1).isdigit()
                        if not is_pure_number:
                            is_category_row = True
        
        if is_category_row:
            # 保存上一个柜子
            if current_cabinet_info is not None or current_bom_rows:
                current_cabinets.append((current_cabinet_info, current_cabinet_raw_rows, current_bom_header, current_bom_rows))
            # 保存上一个分类
            if current_category is not None or current_cabinets:
                sections.append((current_category or "", current_cabinets))
            
            # 保存当前BOM表头供新分类使用（跨分类共用表头场景）
            if current_bom_header:
                last_bom_header = current_bom_header
            
            # 提取分类名
            current_category = None
            
            # 从 value_col 获取分类名
            if cat_value_col < len(row) and pd.notna(row.iloc[cat_value_col]):
                val = str(row.iloc[cat_value_col]).strip()
                # 如果值中包含关键词和冒号，从冒号后提取
                if cat_keyword and cat_keyword in val and ('：' in val or ':' in val):
                    parts = val.replace("：", ":").split(":", 1)
                    if len(parts) > 1 and parts[1].strip():
                        current_category = parts[1].strip()
                elif not cat_keyword or cat_keyword not in val:
                    # 值不包含关键词
                    # 如果值是"标签:值"格式（如"分项名称:xxx"），提取冒号后的值
                    if not cat_keyword and ('：' in val or ':' in val):
                        parts = val.replace("：", ":").split(":", 1)
                        if len(parts) > 1 and parts[1].strip():
                            current_category = parts[1].strip()
                        else:
                            current_category = val
                    else:
                        current_category = val
            
            # 回退：如果 value_col 没取到，遍历非空列取第一个有效值
            if not current_category:
                for col_idx, cell in enumerate(row):
                    if pd.notna(cell):
                        cell_str = str(cell).strip()
                        if cell_str:
                            if cat_keyword and cat_keyword in cell_str and ('：' in cell_str or ':' in cell_str):
                                parts = cell_str.replace("：", ":").split(":", 1)
                                if len(parts) > 1 and parts[1].strip():
                                    current_category = parts[1].strip()
                                    break
                            elif not cat_keyword or cat_keyword not in cell_str:
                                current_category = cell_str
                                break
            
            current_cabinets = []
            current_cabinet_info = None
            current_cabinet_raw_rows = {}
            current_bom_header = None
            current_bom_rows = []
            if not category_cabinet_same_row:
                continue
            # 分类和柜信息在同一行 → 不continue，让后续柜信息检测逻辑也处理该行
        
        # 检测柜子开始前标识行（如"工程名称"等项目信息行）
        # 遇到这些行表示当前柜子的BOM已结束，准备开始新柜子
        # 注意：如果该行同时包含柜信息关键词，优先作为柜信息行处理
        is_cabinet_start_marker = cabinet_start_keywords and any(re.sub(r"\s+", "", str(kw)) in row_str_compact for kw in cabinet_start_keywords if kw)
        
        # 柜信息行检测：根据配置中柜号所在的列来判断
        is_cabinet_info_row = False
        cabinet_row_tokens = ['柜号：', '柜号:', '设备编号：', '设备编号:', '柜名：', '柜名:', '箱柜']
        can_detect_cabinet_here = (cab_first_row is None) or (idx >= (cab_first_row - 1))
        
        if not is_bom_header_row and can_detect_cabinet_here:
            if cabinet_id_col is not None:
                # 配置了柜号列，严格按列检测
                col_idx = cabinet_id_col - 1  # 转为0-based
                in_bom_collecting = current_bom_header is not None
                row_has_cabinet_token = any(tok in row_str for tok in cabinet_row_tokens)
                if 0 <= col_idx < len(row):
                    cell_val = row.iloc[col_idx]
                    if pd.notna(cell_val):
                        cell_str = str(cell_val).strip()
                        if cell_str:
                            # 严格匹配：必须是表头行（包含纯关键词如"柜号"），或者是"柜号：xxx"这种格式
                            cabinet_id_keywords = ['柜号', '设备编号', '柜名', '箱柜编号']
                            # 形如 1AH / 2AH / A-21AA01 这类柜号值，优先识别为有效柜信息行
                            cabinet_id_like = bool(re.match(r"^[A-Za-z0-9#\-]{2,24}$", cell_str)) and (not bool(re.search(r"[\u4e00-\u9fff]", cell_str))) and (not cell_str.isdigit())
                            
                            # 情况1：单元格值就是表头关键词（如"柜号"、"设备编号"）
                            is_header = cell_str in cabinet_id_keywords
                            
                            # 情况2：单元格值是"关键词：值"格式（如"柜号：CMD190"、"设备编号：1AL"）
                            has_keyword_prefix = any(cell_str.startswith(kw + '：') or cell_str.startswith(kw + ':') for kw in cabinet_id_keywords)
                            
                            # 情况3：柜号列的值就是柜号值（如"2AL1"），需要通过cab_keyword在同行确认
                            # 此时整行中必须有cab_keyword出现（如行中有"柜号："），且当前不在BOM数据收集状态
                            has_keyword_in_row = cab_keyword and cab_keyword in row_str
                            has_explicit_cab_keyword = bool(cab_keyword and str(cab_keyword).strip())
                            
                            if is_header or has_keyword_prefix:
                                is_cabinet_info_row = True
                            elif has_keyword_in_row:
                                # 行内包含 cab_keyword（如"柜号"/"产品编号"），无论是否在BOM收集状态
                                # 都识别为柜信息行。cab_keyword 是用户配置的柜信息特有标识，
                                # 不会出现在普通BOM数据行中，因此无需 in_bom_collecting 限制。
                                is_cabinet_info_row = True
                            elif (not has_explicit_cab_keyword) and cabinet_id_like and not in_bom_collecting:
                                # 仅在未配置明确柜关键词时才允许 id_like 兜底，避免把BOM行误识别为柜行
                                is_cabinet_info_row = True
                            elif (not has_explicit_cab_keyword) and row_has_cabinet_token and not in_bom_collecting:
                                # 兜底：后续柜字段顺序可能与首柜不同，按整行特征识别
                                is_cabinet_info_row = True
                            elif cabinet_bom_same_row_mode:
                                # 特殊模式：柜信息和BOM同行
                                header_keywords = ['设备代号', '柜号', '编号', '序号', '名称', '型号', '元件名称']
                                is_header_content = cell_str in header_keywords
                                if not is_header_content:
                                    is_cabinet_info_row = True
                            
                            if is_cabinet_info_row:
                                logger.info("行%d 识别为柜号行: 柜号列[%d]='%s'", idx+1, cabinet_id_col, cell_str)
                # 兜底：配置列为空或位置变化时，仍可按整行柜信息特征识别
                if (not is_cabinet_info_row) and (not in_bom_collecting) and (not (cab_keyword and str(cab_keyword).strip())) and row_has_cabinet_token:
                    is_cabinet_info_row = True
                # 兜底2：柜号列检测失败（单元格为空），但行内包含cab_keyword
                # 适用于同一Sheet中不同柜的柜号列位置不一致的情况
                if (not is_cabinet_info_row) and cab_keyword and cab_keyword in row_str:
                    is_cabinet_info_row = True
                    logger.info("行%d 柜号列[%d]为空但行内含'%s'，按关键词兜底识别为柜号行", idx+1, cabinet_id_col, cab_keyword)
            else:
                # 没有配置柜号列，回退到原来的逻辑（检查整行）
                is_cabinet_info_row = cab_keyword in row_str
        
        if is_cabinet_start_marker and not is_cabinet_info_row:
            # 只是柜子开始前标识，不是柜信息行
            # 保存当前柜子
            if current_cabinet_info is not None or current_bom_rows:
                current_cabinets.append((current_cabinet_info, current_cabinet_raw_rows, current_bom_header, current_bom_rows))
            
            # 保存当前的BOM表头供后续使用
            if current_bom_header is not None:
                last_bom_header = current_bom_header
            
            # 重置当前柜子状态，等待下一个柜信息行
            current_cabinet_info = None
            current_cabinet_raw_rows = {}
            current_bom_header = None
            current_bom_rows = []
            continue  # 跳过这一行，不当作BOM数据
        
        # 检测柜信息行（包括同时包含柜子开始前标识的情况）
        if is_cabinet_info_row:
            # 保存上一个柜子
            if current_cabinet_info is not None or current_bom_rows:
                current_cabinets.append((current_cabinet_info, current_cabinet_raw_rows, current_bom_header, current_bom_rows))
            
            # 保存当前的BOM表头供后续柜子使用（共用表头场景）
            # 只有当前表头有值时才更新，避免覆盖掉跨分类继承的表头
            if current_bom_header is not None:
                last_bom_header = current_bom_header
            
            # 收集柜信息行（支持多行）
            # 关键修复：如果当前命中的是“柜号所在行”（通常是第二行），
            # 需要按柜号字段的行偏移反推出柜信息第一行，避免字段行偏移错位。
            current_cabinet_start_idx = idx
            if cabinet_id_row_offset and cabinet_id_row_offset > 0 and (idx - cabinet_id_row_offset) >= 0:
                current_cabinet_start_idx = idx - cabinet_id_row_offset
            elif cab_row_offsets:
                # 通用回溯：当未配置柜号字段行号时，尝试根据多行结构回溯到柜信息首行
                header_tokens = ['型号', '产品名称', '柜名', '箱柜名称']
                for off in sorted(cab_row_offsets, reverse=True):
                    cand_idx = idx - off
                    if cand_idx < 0:
                        continue
                    cand_row = raw.iloc[cand_idx]
                    cand_text = "".join(str(v) if pd.notna(v) else "" for v in cand_row)
                    looks_like_cabinet_header = (
                        ('产品名称' in cand_text) or
                        ('箱柜名称' in cand_text) or
                        ('柜名' in cand_text) or
                        (('型号' in cand_text) and ('数量（台）' not in cand_text) and ('数量(台)' not in cand_text))
                    )
                    if looks_like_cabinet_header and any(tok in cand_text for tok in header_tokens):
                        current_cabinet_start_idx = cand_idx
                        break

            base_row = raw.iloc[current_cabinet_start_idx]
            current_cabinet_info = base_row
            current_cabinet_raw_rows = {0: list(base_row)}  # 保存原始行数据 {offset: row_data}
            current_cabinet_raw_rows["_start_idx"] = current_cabinet_start_idx  # 保存柜信息在raw中的起始行索引
            
            # 记录需要跳过的行索引（柜信息的后续行）
            skip_row_indices = set()
            
            # 如果有多行柜信息配置，收集后续行的数据
            if cab_row_offsets:
                # 合并多行数据：将后续行的非空单元格添加到 current_cabinet_info
                cabinet_info_combined = list(base_row)  # 转为列表以便修改
                for offset in cab_row_offsets:
                    next_idx = current_cabinet_start_idx + offset
                    if next_idx < len(raw):
                        next_row = raw.iloc[next_idx]
                        next_row_str = "".join(str(v) if pd.notna(v) else "" for v in next_row)
                        
                        # 检查该行是否像是BOM表头行（严格判断）
                        # 若用户已指定BOM表头行，则只认该行，避免两行柜信息误判为BOM。
                        if strict_first_bom_header and configured_bom_header_idx is not None:
                            is_bom_header_like = (next_idx == configured_bom_header_idx)
                        else:
                            next_first = str(next_row.iloc[0]).strip() if len(next_row) > 0 and pd.notna(next_row.iloc[0]) else ""
                            next_has_name = any(kw in next_row_str for kw in ["元件名称", "元器件名", "物料名称", "产品名称", "物品名称"])
                            next_has_spec_or_qty = any(kw in next_row_str for kw in ["型号", "规格", "型号规格", "规格型号", "数量", "单位"])
                            is_bom_header_like = next_first_ok and next_has_name and next_has_spec_or_qty
                        
                        if not is_bom_header_like:
                            # 不是BOM表头行，作为柜信息的一部分收集
                            skip_row_indices.add(next_idx)  # 标记需要跳过的行
                            current_cabinet_raw_rows[offset] = list(next_row)  # 保存原始行数据
                            for col_i, cell in enumerate(next_row):
                                if pd.notna(cell):
                                    cell_str = str(cell).strip()
                                    if cell_str:
                                        # 如果当前位置为空或只包含空白，用新值填充
                                        if col_i < len(cabinet_info_combined):
                                            if pd.isna(cabinet_info_combined[col_i]) or str(cabinet_info_combined[col_i]).strip() == "":
                                                cabinet_info_combined[col_i] = cell
                                        else:
                                            cabinet_info_combined.append(cell)
                # 创建一个 Series 来保持与原 row 相同的接口
                current_cabinet_info = pd.Series(cabinet_info_combined)
            
            # 添加需要跳过的行索引到全局集合
            cabinet_skip_rows.update(skip_row_indices)
            
            current_bom_header = None  # 先置空，看下一行是否有新表头
            current_bom_rows = []
            
            # 特殊模式：柜信息和BOM数据在同一行（根据用户配置的行号判断）
            if cabinet_bom_same_row_mode and last_bom_header:
                # 该行同时包含柜信息和BOM数据，使用已有的BOM表头
                current_bom_header = last_bom_header
                # 提取BOM数据部分
                row_data = [v if pd.notna(v) else None for v in row]
                current_bom_rows.append(row_data)

            # 严格模式：新柜开始时直接沿用锁定表头
            if strict_first_bom_header and locked_bom_header:
                current_bom_header = locked_bom_header
            
            continue
        
        # 检测BOM表头行（使用扩展关键词，适配全局表头和子表头列名不同的情况）
        # 注意：BOM表头可能在柜信息之前出现（如表头在第1行，柜信息在第2行的情况）
        if any(kw in row_str for kw in all_bom_keywords):
            # 检查是否真的是表头（第一列通常为空或"序号"）
            if first_cell == "" or "序" in first_cell:
                # 严格模式+已配置行号：仅该行可被当作BOM表头，其它候选行直接跳过
                # 注意：必须用 continue 而不是 pass，否则会落入后续的汇总行检测
                # （BOM表头行常包含"合计"列名，会被误判为汇总行）
                if strict_first_bom_header and configured_bom_header_idx is not None and idx != configured_bom_header_idx:
                    continue
                else:
                    detected_bom_header = [str(v).strip() if pd.notna(v) else "" for v in row]
                    if strict_first_bom_header:
                        # 严格模式下：如果配置了 bom_header.row，只能锁定该指定行；否则锁定首次表头
                        can_lock_this_row = (configured_bom_header_idx is None) or (idx == configured_bom_header_idx)
                        if locked_bom_header is None and can_lock_this_row:
                            locked_bom_header = detected_bom_header
                            last_bom_header = detected_bom_header
                        if current_cabinet_info is not None and locked_bom_header is not None:
                            current_bom_header = locked_bom_header
                    else:
                        # 保存到 last_bom_header 供后续使用
                        last_bom_header = detected_bom_header
                        # 如果已有柜信息，也设置当前表头
                        if current_cabinet_info is not None:
                            current_bom_header = detected_bom_header
                    continue
        
        # BOM数据行 - 如果没有当前表头，尝试使用上一个表头（共用表头场景）
        if current_cabinet_info is not None and current_bom_header is None and last_bom_header:
            current_bom_header = last_bom_header

        # 严格模式兜底：始终优先使用锁定表头
        if strict_first_bom_header and current_cabinet_info is not None and locked_bom_header is not None:
            current_bom_header = locked_bom_header
        
        # 汇总行检测（合计/总计等）- 表示当前柜子的BOM数据结束
        # 注意：不包含"小计"——"元件小计"后可能还有"外壳"等额外BOM行，
        #       "小计"行本身由 skip_row_keywords 过滤掉即可，不应触发cabinet状态重置。
        # 必须保存当前柜子并重置状态，否则后续柜信息行因 in_bom_collecting=True 无法被识别
        if current_cabinet_info is not None:
            if any(kw in row_str_compact for kw in ["合计", "汇总", "总计"]):
                # 如果用户已将 **触发汇总检测的精确关键词**（"合计"/"汇总"/"总计" 之一）
                # 本身加入了过滤关键词列表，则仅跳过该行，不结束柜子。
                # 注意：必须检查精确触发词，而不是任意 skip_row_keyword 子串匹配，
                # 否则 skip_row_keywords=['单台合计'] 会因为"单台合计"包含"合计"子串而
                # 错误地阻止柜子结束，导致同一个柜吃掉后续所有柜的行。
                triggered_kw = next((kw for kw in ["合计", "汇总", "总计"] if kw in row_str_compact), None)
                if skip_row_keywords and triggered_kw:
                    non_empty_cells = [re.sub(r"\s+", "", str(v)).rstrip(":：") for v in row if pd.notna(v) and str(v).strip()]
                    normalized_skip_keywords = [re.sub(r"\s+", "", str(kw)).rstrip(":：") for kw in skip_row_keywords if kw]
                    exact_skip_match = next((kw for kw in normalized_skip_keywords if any(cell == kw for cell in non_empty_cells)), None)
                    if exact_skip_match:
                        continue
                # 保存当前柜子
                if current_bom_rows:
                    current_cabinets.append((current_cabinet_info, current_cabinet_raw_rows, current_bom_header, current_bom_rows))
                # 保存BOM表头供后续柜复用（共用表头场景）
                if current_bom_header:
                    last_bom_header = current_bom_header
                # 重置状态，等待下一个柜信息行
                current_cabinet_info = None
                current_cabinet_raw_rows = {}
                current_bom_header = None
                current_bom_rows = []
                continue
        
        if current_cabinet_info is not None and current_bom_header is not None:
            # 检查是否为空行
            if row.isna().all():
                continue
            
            row_data = [v if pd.notna(v) else None for v in row]
            current_bom_rows.append(row_data)
    
    # 保存最后一个柜子和分类
    if current_cabinet_info is not None or current_bom_rows:
        current_cabinets.append((current_cabinet_info, current_cabinet_raw_rows, current_bom_header, current_bom_rows))
    if current_category is not None or current_cabinets:
        sections.append((current_category or "", current_cabinets))
    
    # 合并同名分类（分类+柜信息在同一行时，每个柜都会创建一个同名分类）
    if category_cabinet_same_row and len(sections) > 1:
        merged_sections = []
        seen = {}  # {category_name: index_in_merged}
        for cat_name, cabinets in sections:
            if cat_name in seen:
                merged_sections[seen[cat_name]][1].extend(cabinets)
            else:
                seen[cat_name] = len(merged_sections)
                merged_sections.append((cat_name, list(cabinets)))
        sections = merged_sections
    
    # 3. 构建JSON结构
    result = []
    
    # 统计有效分类数量
    total_categories = len(sections)
    
    for cat_idx, (cat_name, cabinets) in enumerate(sections):
        # 处理分类名称
        if cat_name and cat_name.strip():
            # 有具体的分类名称，使用它
            final_cat_name = cat_name.strip()
        elif total_categories == 1:
            # 只有一个分类且名称为空，默认为"分类1"
            final_cat_name = "分类1"
        else:
            # 多个分类且当前分类名称为空，使用"分类X"格式
            final_cat_name = f"分类{cat_idx + 1}"
        
        category_data = {
            "category_name": final_cat_name,
            "cabinets": []
        }
        
        for cab_idx, (cab_info, cab_raw_rows, bom_header, bom_rows) in enumerate(cabinets):
            # 从上传文件的柜信息行提取各字段（柜号、型号、名称、备注等）
            cabinet_field_synonyms = get_cabinet_field_synonyms()
            
            cabinet_fields = {}
            
            # 优先使用前端配置的 fieldMapping（用列索引和行偏移从原始行取值）
            field_mapping = cab_config.get('fieldMapping', {})
            if field_mapping and cab_raw_rows:
                for field_name, mapping_info in field_mapping.items():
                    if mapping_info and isinstance(mapping_info, dict) and mapping_info.get('col'):
                        # col 是 1-based 的列索引，转换为 0-based
                        col_idx = mapping_info['col'] - 1
                        # row 是原始配置时的行号，计算相对于柜信息起始行的偏移量
                        mapping_row = mapping_info.get('row', 0)
                        has_explicit_row = bool(mapping_row)
                        row_offset = (mapping_row - cab_first_row) if cab_first_row and has_explicit_row else 0
                        
                        cell_val = None
                        source_row = None
                        # 从对应的原始行取值
                        if row_offset in cab_raw_rows:
                            raw_row = cab_raw_rows[row_offset]
                            source_row = raw_row
                            if 0 <= col_idx < len(raw_row):
                                cell_val = raw_row[col_idx]
                        elif (not has_explicit_row) and 0 in cab_raw_rows:
                            # 未指定行时，仅使用柜信息首行，避免多行合并导致同列串值
                            raw_row = cab_raw_rows[0]
                            source_row = raw_row
                            if 0 <= col_idx < len(raw_row):
                                cell_val = raw_row[col_idx]
                        elif has_explicit_row and row_offset > max((k for k in cab_raw_rows if isinstance(k, int)), default=0) + 3:
                            # 映射行远离柜信息区（如来自总计行）
                            # 优先从当前柜各自的汇总行（总计/合计）读取对应列的值
                            if field_name in _summary_field_configs:
                                _scfg = _summary_field_configs[field_name]
                                _cab_start = cab_raw_rows.get("_start_idx")
                                if _cab_start is not None:
                                    _skw = _scfg['keyword']
                                    for _scan_i in range(_cab_start + 1, len(raw)):
                                        _scan_row = raw.iloc[_scan_i]
                                        _scan_text = "".join(str(v) if pd.notna(v) else "" for v in _scan_row)
                                        if _skw in _scan_text:
                                            if 0 <= col_idx < len(_scan_row):
                                                cell_val = _scan_row.iloc[col_idx]
                                            break
                                        # 遇到下一个柜信息行则停止搜索（避免越界到下一个柜）
                                        if _scan_i > _cab_start + 2 and cab_keyword and cab_keyword in _scan_text:
                                            break
                            # 兜底：汇总行未找到值，从柜首行同列取值
                            if cell_val is None and 0 in cab_raw_rows:
                                raw_row = cab_raw_rows[0]
                                source_row = raw_row
                                if 0 <= col_idx < len(raw_row):
                                    cell_val = raw_row[col_idx]
                        
                        if cell_val is not None and (not isinstance(cell_val, float) or not pd.isna(cell_val)):
                            cell_str = str(cell_val).strip()

                            # 如果单元格值包含冒号，提取冒号后面的内容
                            if '：' in cell_str or ':' in cell_str:
                                parts = cell_str.replace('：', ':').split(':', 1)
                                if len(parts) > 1:
                                    cell_str = parts[1].strip()  # 冒号后为空则为空字符串
                            if cell_str:
                                cabinet_fields[field_name] = cell_str
                        elif mapping_info.get('value'):
                            # 行偏移超出cab_raw_rows范围（如用户从汇总行选取了数量/单位），
                            # 回退使用配置时保存的原始值
                            fallback_val = str(mapping_info['value']).strip()
                            # 过滤掉前端占位符
                            if fallback_val and fallback_val not in ('(空)', '(待填充)'):
                                cabinet_fields[field_name] = fallback_val
            else:
                # 如果没有 fieldMapping 或没有解析到足够的字段，则从原始数据解析
                if cab_info is not None:
                    for c in range(len(cab_info)):
                        cell_val = cab_info.iloc[c]
                        if pd.notna(cell_val):
                            cell_str = str(cell_val).strip()
                            # 解析"字段：值"格式
                            if '：' in cell_str or ':' in cell_str:
                                parts = cell_str.replace('：', ':').split(':', 1)
                                field_name = parts[0].strip()
                                field_value = parts[1].strip() if len(parts) > 1 else ''
                                
                                # 如果冒号后面没有值，尝试从下一个单元格获取
                                if not field_value and c + 1 < len(cab_info):
                                    next_val = cab_info.iloc[c + 1]
                                    if pd.notna(next_val):
                                        next_str = str(next_val).strip()
                                        if next_str and '：' not in next_str and ':' not in next_str:
                                            field_value = next_str
                                
                                # 映射到标准字段名
                                for std_field, synonyms in cabinet_field_synonyms.items():
                                    if field_name in synonyms or any(syn in field_name for syn in synonyms):
                                        cabinet_fields[std_field] = field_value
                                        break
                                else:
                                    if field_value:  # 只有有值时才存储
                                        cabinet_fields[field_name] = field_value
                            elif c + 1 < len(cab_info):
                                # 可能是标签在当前列，值在下一列
                                next_val = cab_info.iloc[c + 1]
                                if pd.notna(next_val):
                                    for std_field, synonyms in cabinet_field_synonyms.items():
                                        if cell_str in synonyms or any(syn in cell_str for syn in synonyms):
                                            cabinet_fields[std_field] = str(next_val).strip()
                                            break
            # 构建BOM数据列表
            bom_data_list = []
            bom_header_stripped = [str(h).strip() if h else "" for h in bom_header] if bom_header else []
            
            # 构建列映射
            column_mapping = config.get("column_mapping") or {}
            skip_row_keywords = config.get("skip_row_keywords") or []  # 不导入行关键词列表
            exact_index_mapping = {}
            header_name_mapping = {}
            explicit_std_fields = set()
            for std_field, uploaded_col in column_mapping.items():
                col_name, col_index = _decode_mapped_column(uploaded_col)
                if not col_name and col_index is None:
                    continue
                explicit_std_fields.add(std_field)
                if col_index is not None:
                    exact_index_mapping[col_index] = std_field
                elif col_name:
                    header_name_mapping[col_name] = std_field

            resolved_bom_header = []
            for idx, header in enumerate(bom_header_stripped):
                mapped_header, _ = _resolve_mapped_bom_header(
                    idx,
                    header,
                    exact_index_mapping,
                    header_name_mapping,
                    explicit_std_fields
                )
                resolved_bom_header.append(mapped_header or "")
            
            for row_data in bom_rows:
                # 检查是否包含不导入行关键词
                if skip_row_keywords:
                    row_text = re.sub(r"\s+", "", ' '.join(str(v) if pd.notna(v) else '' for v in row_data))
                    if any(re.sub(r"\s+", "", str(kw)) in row_text for kw in skip_row_keywords if kw):
                        continue  # 跳过该行
                
                bom_item = {}
                bom_item_priority = {}
                for idx, header in enumerate(bom_header_stripped):
                    if idx < len(row_data) and row_data[idx] is not None:
                        mapped_header, mapping_priority = _resolve_mapped_bom_header(
                            idx,
                            header,
                            exact_index_mapping,
                            header_name_mapping,
                            explicit_std_fields
                        )
                        # 跳过空列头：原始表头为空，或用户将该列映射为""（表示不导入）
                        if not mapped_header:
                            continue
                        if mapped_header not in bom_item or mapping_priority > bom_item_priority.get(mapped_header, -1):
                            bom_item[mapped_header] = row_data[idx]
                            bom_item_priority[mapped_header] = mapping_priority
                
                if bom_item:  # 只添加非空项
                    bom_data_list.append(bom_item)
            
            cabinet_data = {
                "cabinet_info": cabinet_fields,
                "cabinet_id": f"{cat_idx + 1}-{cab_idx + 1}",
                "bom_header": resolved_bom_header,
                "bom_data": bom_data_list
            }
            
            category_data["cabinets"].append(cabinet_data)
        
        result.append(category_data)
    
    return json.dumps(result, ensure_ascii=False, indent=2)


def convert_to_import_json(parsed_data, column_mapping=None):
    """
    将解析后的数据转换为导入系统所需的JSON格式
    
    输入格式（parse_excel_with_config_to_json的输出）:
    [
        {
            "category_name": "分类名",
            "cabinets": [
                {
                    "cabinet_info": {"柜号": "1AH", "型号": "KYN28A-12", ...},
                    "bom_header": [...],
                    "bom_data": [...]
                }
            ]
        }
    ]
    
    输出格式:
    {
        "T_Folder": [...],   # 分类数组
        "T_Cabinet": [...],  # 柜子数组
        "T_Bom": [...]       # BOM数组
    }
    """
    if isinstance(parsed_data, str):
        parsed_data = json.loads(parsed_data)
    
    bom_field_mapping = {
        '元件名称': 'F_Name',
        '型号规格': 'F_Model',
        '生产厂家': 'F_Manufacturer',
        '单价': 'F_Marked_Price',
        '单位': 'F_Unit',
        '总价': 'F_Total_Price',
        '数量': 'F_Numbers',
        '备注': 'F_Remark',
        '物料编码': 'F_Material_Code',
        '产地': 'F_Address'
    }
    bom_std_columns = list(bom_field_mapping.keys())
    strict_index_fields = set()
    disabled_bom_fields = set()
    if column_mapping:
        for std_field, mapped_col in column_mapping.items():
            if std_field not in bom_field_mapping:
                continue
            mapped_name, mapped_index = _decode_mapped_column(mapped_col)
            if mapped_index is not None:
                strict_index_fields.add(std_field)
            if mapped_index is None and not mapped_name:
                disabled_bom_fields.add(std_field)
    
    t_folder = []
    t_cabinet = []
    t_bom = []
    
    for cat_idx, category in enumerate(parsed_data):
        cat_name = category.get("category_name", f"分类{cat_idx + 1}")
        
        folder_id = _generate_uuid()
        t_folder.append({
            "F_ProjectTree_ID_Tmp": folder_id,
            "F_ProjectTree_ID": None,
            "F_Name": cat_name,
            "F_OrderID": None
        })
        
        cabinets = category.get("cabinets", [])
        for cab_idx, cabinet in enumerate(cabinets):
            cab_info = cabinet.get("cabinet_info", {})
            cabinet_id = _generate_uuid()
            
            t_cabinet.append({
                "F_ProjectTree_ID": cabinet_id,
                "F_ParentID": folder_id,
                "F_Name": cab_info.get("柜号", ""),
                "F_Model": cab_info.get("型号", ""),
                "F_Name2": cab_info.get("名称", ""),
                "F_Unit": cab_info.get("单位", ""),
                "F_Remark": cab_info.get("备注", ""),
                "F_Size": cab_info.get("尺寸", ""),
                "F_OrderID": cab_idx,
                "F_Number": cab_info.get("数量", "1"),
                "F_Price": None,
                "F_Price2": None,
                "F_TotalPrice2": None,
                "F_isShow": None,
                "F_Type": None,
                "F_CAD_No": cab_info.get("图号", None)
            })
            
            bom_data = cabinet.get("bom_data", [])
            
            for bom_idx, bom_item in enumerate(bom_data):
                bom_id = _generate_uuid()
                bom_record = {
                    "F_BOM_ID": bom_id,
                    "F_ProjectTree_ID": cabinet_id,
                    "F_Name": "",
                    "F_Model": "",
                    "F_Manufacturer": "",
                    "F_OrderID": bom_idx,
                    "F_Marked_Price": "",
                    "F_Unit": "",
                    "F_Discount": None,
                    "F_PriceDetail": None,
                    "F_OrderNo": None,
                    "F_QuoteDiscount": None,
                    "F_Market_Price": None,
                    "F_Cost_Price": None,
                    "F_Total_Cost_Price": None,
                    "F_Total_Price": "",
                    "F_Numbers": "",
                    "F_Quotation_Factor": None,
                    "F_Remark": "",
                    "F_Type": "",
                    "F_BOM_Type": 0,
                    "F_Material_Code": "",
                    "F_Address": "",
                    "F_Process_Fee": None,
                    "F_Labour": None,
                    "F_Accurate": None,
                    "F_Labour_Source": None,
                    "F_Labour_Algorithm": None,
                    "F_Accurate_Source": None,
                    "F_Accurate_Algorithm": None,
                    "F_OrinignalModel": None,
                    "F_ExtraData": None
                }

                normalized_bom = {}
                for raw_key, raw_val in (bom_item or {}).items():
                    if raw_key is None:
                        continue
                    key_str = str(raw_key).strip()
                    if not key_str:
                        continue
                    std_key = match_bom_column(key_str, bom_std_columns)
                    if std_key and std_key not in normalized_bom:
                        normalized_bom[std_key] = raw_val
                
                for header_name, json_field in bom_field_mapping.items():
                    if header_name in disabled_bom_fields:
                        continue

                    value = bom_item.get(header_name)
                    strict_index_mode = header_name in strict_index_fields

                    if value is None and (not strict_index_mode) and header_name in normalized_bom:
                        value = normalized_bom.get(header_name)
                    
                    if value is None and (not strict_index_mode) and column_mapping:
                        for std_col, mapped_col in column_mapping.items():
                            if std_col == header_name and mapped_col:
                                mc, _ = _decode_mapped_column(mapped_col)
                                if mc in bom_item:
                                    value = bom_item.get(mc)
                                    break
                    
                    if value is None and (not strict_index_mode):
                        for key, val in bom_item.items():
                            if not key:
                                continue
                            key_clean = str(key).replace(" ", "").lower()
                            header_clean = header_name.replace(" ", "").lower()
                            if header_clean in key_clean or key_clean in header_clean:
                                value = val
                                break
                    
                    if value is not None:
                        if pd.notna(value):
                            bom_record[json_field] = str(value).strip()
                
                component_name = bom_record.get("F_Name", "").lower()
                if any(keyword in component_name for keyword in ["小计", "合计", "总计", "费", "税", "利润"]):
                    bom_record["F_BOM_Type"] = 1

                has_required_value = any([
                    bom_record.get("F_Name"),
                    bom_record.get("F_Model"),
                    bom_record.get("F_Material_Code"),
                    bom_record.get("F_Address")
                ])
                if has_required_value:
                    t_bom.append(bom_record)
    
    return {
        "T_Folder": t_folder,
        "T_Cabinet": t_cabinet,
        "T_Bom": t_bom
    }

def export_to_import_json(client_data, config):
    """
    将Excel文件转换为导入系统所需的JSON格式（组合函数）
    
    参数:
        client_data: 上传文件的 BytesIO 对象
        config: 配置字典
    
    ...
    返回:
        JSON字符串
    """
    _validate_import_required_config(config)

    apply_all_sheets = bool(config.get("apply_all_sheets", False))

    # 为了支持多Sheet循环解析，先把文件读取为bytes
    if hasattr(client_data, "getvalue"):
        file_bytes = client_data.getvalue()
    else:
        file_bytes = client_data.read()

    excel_engine = "openpyxl"
    if len(file_bytes) >= 4 and file_bytes[:4] != b"PK\x03\x04":
        excel_engine = "xlrd"
    with _SuppressPrintAreaWarning():
        xls = pd.ExcelFile(io.BytesIO(file_bytes), engine=excel_engine)

    selected_sheet = config.get("baseline_sheet_name") or config.get("sheet_name")
    if selected_sheet and selected_sheet not in xls.sheet_names:
        raise ValueError(f"所选模板与当前文件不适配：配置中的 Sheet「{selected_sheet}」不存在，请重新选择匹配模板。")

    # 1. 先用配置解析Excel
    if apply_all_sheets:
        bom_cfg = config.get("bom_header") or {}
        bom_row_idx = (bom_cfg.get("row", 0) - 1) if bom_cfg.get("row") else None
        bom_keywords = bom_cfg.get("keywords") or ["元件名称", "物品名称", "型号规格", "单位", "数量"]
        cab_cfg = config.get("cabinet") or {}
        cab_keyword = cab_cfg.get("keyword") or "柜号"
        ref_cat_idx = ((config.get("category") or {}).get("row") or 0) - 1 if config.get("category") else None
        ref_cab_idx = ((cab_cfg.get("row") or 0) - 1) if cab_cfg.get("row") else None

        info_sheet_keywords = ["项目信息", "说明", "封面", "目录", "汇总"]

        def _is_info_like_sheet_name(name):
            n = (name or "").strip()
            return any(kw in n for kw in info_sheet_keywords)

        # 构建参考Sheet的表头签名（用于筛选“几乎一样”的工作表）
        anchor_tokens = set()
        ref_header_kind = None  # component | cabinet_summary | unknown
        ref_top_non_empty_idx = 0

        def _header_kind_from_row(row_values):
            row_text = "".join(str(v) if pd.notna(v) else "" for v in row_values)
            has_component_signal = any(tok in row_text for tok in ["元件", "元器件", "物料", "器件"])
            has_cabinet_summary_signal = any(tok in row_text for tok in ["柜号", "箱柜名称", "箱柜型号", "箱柜尺寸", "柜名", "箱柜"])
            if has_component_signal and not has_cabinet_summary_signal:
                return "component"
            if has_cabinet_summary_signal and not has_component_signal:
                return "cabinet_summary"
            return "unknown"

        if selected_sheet and bom_row_idx is not None and bom_row_idx >= 0:
            try:
                anchor_df = pd.read_excel(io.BytesIO(file_bytes), header=None, sheet_name=selected_sheet)
                for ridx in range(len(anchor_df)):
                    row_text = "".join(str(v).strip() if pd.notna(v) else "" for v in anchor_df.iloc[ridx])
                    if row_text:
                        ref_top_non_empty_idx = ridx
                        break
                if bom_row_idx < len(anchor_df):
                    row = anchor_df.iloc[bom_row_idx]
                    ref_header_kind = _header_kind_from_row(row)
                    for v in row:
                        if pd.notna(v):
                            s = str(v).strip().replace(" ", "")
                            if s:
                                anchor_tokens.add(s)
            except Exception:
                anchor_tokens = set()

        def _detect_category_row_idx(df, bom_idx):
            if bom_idx is None:
                return None
            upper = min(len(df), max(0, bom_idx + 1))
            for i in range(upper):
                row_text = "".join(str(v) if pd.notna(v) else "" for v in df.iloc[i])
                if "分类" in row_text:
                    return i
            return None

        def _detect_cabinet_row_idx(df, bom_idx):
            if bom_idx is None:
                return None
            scan_start = max(0, bom_idx - 12)
            scan_end = min(len(df), bom_idx)
            tokens = [cab_keyword, "柜号", "设备编号", "箱柜", "台号", "产品编号"]
            for i in range(scan_start, scan_end):
                row_text = "".join(str(v) if pd.notna(v) else "" for v in df.iloc[i])
                if any(tok and tok in row_text for tok in tokens):
                    return i
            return None

        def _detect_bom_row_idx_for_similarity(df, preferred_idx):
            """为相似度筛选探测本地BOM行，兼容前导空行导致的行号偏移。"""
            if len(df) == 0:
                return None

            def _is_bom_header_row_local(i):
                if i < 0 or i >= len(df):
                    return False
                row = df.iloc[i]
                row_text = "".join(str(v) if pd.notna(v) else "" for v in row)
                first_cell = str(row.iloc[0]) if len(row) > 0 and pd.notna(row.iloc[0]) else ""
                has_kw = any(kw in row_text for kw in bom_keywords)
                first_ok = (first_cell == "" or "序" in first_cell)
                if not (has_kw and first_ok):
                    return False
                # 排除柜汇总表头（序号/柜号/箱柜名称...）
                # 但如果参考Sheet本身就是柜汇总表头，则允许匹配
                has_component_signal = any(tok in row_text for tok in ["元件", "元器件", "物料", "器件"])
                has_cab_summary = any(tok in row_text for tok in ["柜号", "箱柜名称", "箱柜型号", "箱柜尺寸", "柜名", "箱柜"])
                if has_cab_summary and (not has_component_signal) and ref_header_kind != "cabinet_summary":
                    return False
                return True

            if isinstance(preferred_idx, int) and preferred_idx >= 0:
                for delta in range(0, 25):  # 扩大到±25行，适应不同Sheet中BOM位置的差异
                    for cand in (preferred_idx - delta, preferred_idx + delta):
                        if _is_bom_header_row_local(cand):
                            return cand

            upper = min(len(df), 80)
            for i in range(upper):
                if _is_bom_header_row_local(i):
                    return i
            return None

        def _is_similar_sheet(df):
            """
            检测sheet与参考sheet是否结构相似。
            返回本地检测到的BOM行索引（int）表示通过，返回None表示不通过。
            """
            # 必要条件1：BOM表头行存在且包含至少一个BOM关键词
            local_bom_row_idx = _detect_bom_row_idx_for_similarity(df, bom_row_idx)
            if local_bom_row_idx is None:
                return None

            bom_row = df.iloc[local_bom_row_idx]
            bom_row_text = "".join(str(v) if pd.notna(v) else "" for v in bom_row)
            if not any(kw in bom_row_text for kw in bom_keywords):
                return None

            cur_header_kind = _header_kind_from_row(bom_row)
            if cur_header_kind == "cabinet_summary" and ref_header_kind != "cabinet_summary":
                return None
            if ref_header_kind == "component" and cur_header_kind != "component":
                return None

            # 条件2：柜信息关键词在BOM表头前若干行内出现（若缺失，不立刻淘汰，转入表头相似度判断）
            scan_start = max(0, local_bom_row_idx - 6)
            scan_end = local_bom_row_idx
            has_cabinet_marker = False
            for i in range(scan_start, scan_end):
                row_text = "".join(str(v) if pd.notna(v) else "" for v in df.iloc[i])
                if cab_keyword in row_text or "柜号：" in row_text or "柜号:" in row_text or "设备编号" in row_text:
                    has_cabinet_marker = True
                    break

            # 相似度约束：与参考Sheet的BOM表头至少有2个 token 交集（若参考可用）
            if anchor_tokens:
                cur_tokens = set()
                for v in bom_row:
                    if pd.notna(v):
                        s = str(v).strip().replace(" ", "")
                        if s:
                            cur_tokens.add(s)
                overlap = len(anchor_tokens.intersection(cur_tokens))
                min_overlap = max(2, min(4, int(len(anchor_tokens) * 0.2)))
                if not has_cabinet_marker:
                    min_overlap = max(min_overlap, 3)
                if overlap < min_overlap:
                    return None
            elif not has_cabinet_marker:
                # 无参考表头且无柜标记时，保守跳过，避免把明显无关Sheet并入
                return None

            local_cat_idx = _detect_category_row_idx(df, local_bom_row_idx)
            local_cab_idx = _detect_cabinet_row_idx(df, local_bom_row_idx)

            # 顺序约束（存在时必须满足）：分类 < 柜信息 < BOM表头
            # 柜汇总模板中不存在单独的柜信息行，跳过顺序约束
            if ref_header_kind != "cabinet_summary":
                if local_cab_idx is not None and local_cab_idx >= local_bom_row_idx:
                    return None
                if local_cat_idx is not None and local_cab_idx is not None and local_cat_idx >= local_cab_idx:
                    return None

            # 返回本地检测到的BOM行索引，供后续解析使用
            return local_bom_row_idx

        parsed_data = []
        for sheet in xls.sheet_names:
            # 排除明显信息页（但保留当前选中sheet）
            if _is_info_like_sheet_name(sheet) and (not selected_sheet or sheet != selected_sheet):
                logger.info("跳过信息页Sheet: %s", sheet)
                continue

            local_detected_bom_idx = None
            try:
                with _SuppressPrintAreaWarning():
                    probe_df = pd.read_excel(io.BytesIO(file_bytes), header=None, sheet_name=sheet, nrows=200)
                # 非选中sheet必须通过结构相似性过滤，避免"仅关键词命中"误并入
                if selected_sheet and sheet != selected_sheet:
                    detected = _is_similar_sheet(probe_df)
                    if detected is None:
                        logger.info("跳过结构不相似Sheet: %s", sheet)
                        continue
                    # 记录本地检测到的BOM行，供后续解析时使用（比单纯偏移更准确）
                    local_detected_bom_idx = detected
            except Exception as e:
                logger.warning("跳过Sheet %s，探测失败: %s", sheet, e)
                continue

            sheet_cfg = {**config, "sheet_name": sheet, "baseline_sheet_name": sheet}
            try:
                with _SuppressPrintAreaWarning():
                    probe_df_for_row = pd.read_excel(io.BytesIO(file_bytes), header=None, sheet_name=sheet, nrows=200)
                # BOM行号对齐策略：
                # 优先使用相似度检测时已探测到的实际BOM行（适配不同sheet中BOM位置差异）
                # 退而其次按前导空行差偏移
                local_top_non_empty_idx = 0
                for ridx in range(len(probe_df_for_row)):
                    row_text = "".join(str(v).strip() if pd.notna(v) else "" for v in probe_df_for_row.iloc[ridx])
                    if row_text:
                        local_top_non_empty_idx = ridx
                        break

                if isinstance(bom_row_idx, int) and bom_row_idx >= 0:
                    if local_detected_bom_idx is not None:
                        # 使用相似度检测时找到的实际BOM行
                        adjusted_bom_idx = local_detected_bom_idx
                    else:
                        adjusted_bom_idx = bom_row_idx + (local_top_non_empty_idx - ref_top_non_empty_idx)
                    if adjusted_bom_idx < 0:
                        adjusted_bom_idx = 0

                    sheet_bom_cfg = {**(sheet_cfg.get("bom_header") or {})}
                    sheet_bom_cfg["row"] = adjusted_bom_idx + 1
                    sheet_cfg["bom_header"] = sheet_bom_cfg

                    # 同步推导柜信息行号（仅当使用检测BOM行时）
                    if local_detected_bom_idx is not None and isinstance(ref_cab_idx, int) and ref_cab_idx >= 0:
                        cab_offset = ref_cab_idx - bom_row_idx  # 通常为-1（柜信息行在BOM表头前一行）
                        derived_cab_idx = local_detected_bom_idx + cab_offset
                        if derived_cab_idx >= 0:
                            sheet_cab_cfg = {**(sheet_cfg.get("cabinet") or {})}
                            original_cab_row = sheet_cab_cfg.get("row")  # 参考sheet的原始行号(1-based)
                            sheet_cab_cfg["row"] = derived_cab_idx + 1
                            # 同步更新 fieldMapping 中各字段的 row 值
                            # 否则 parse_excel_with_config_to_json 中
                            # row_offset = (mapping_row - cab_first_row) 会因行号不匹配而取不到值
                            if original_cab_row and sheet_cab_cfg.get("fieldMapping"):
                                row_shift = (derived_cab_idx + 1) - original_cab_row
                                adjusted_fm = {}
                                for fm_field, fm_info in sheet_cab_cfg["fieldMapping"].items():
                                    if isinstance(fm_info, dict) and fm_info.get("row"):
                                        adjusted_fm[fm_field] = {**fm_info, "row": fm_info["row"] + row_shift}
                                    else:
                                        adjusted_fm[fm_field] = fm_info
                                sheet_cab_cfg["fieldMapping"] = adjusted_fm
                            # 同步更新 rows 列表（多行柜信息的行号）
                            if original_cab_row and sheet_cab_cfg.get("rows"):
                                row_shift = (derived_cab_idx + 1) - original_cab_row
                                sheet_cab_cfg["rows"] = [r + row_shift for r in sheet_cab_cfg["rows"]]
                            sheet_cfg["cabinet"] = sheet_cab_cfg
            except Exception:
                pass

            try:
                parsed_json_str = parse_excel_with_config_to_json(io.BytesIO(file_bytes), sheet_cfg)
                one_sheet_data = json.loads(parsed_json_str)
                # 非选中sheet仅纳入有效分类（有柜），避免误导入空分类
                valid_categories = [
                    c for c in one_sheet_data
                    if isinstance(c, dict) and c.get("cabinets") and len(c.get("cabinets")) > 0
                ]
                categories_to_use = valid_categories
                if sheet == selected_sheet:
                    # 选中sheet作为基准sheet，保留其解析结果用于定位问题
                    categories_to_use = one_sheet_data if one_sheet_data else [{"category_name": sheet, "cabinets": []}]

                if not categories_to_use:
                    logger.info("跳过Sheet %s，未解析到有效分类/柜", sheet)
                    continue

                normalized_categories = []
                for c in categories_to_use:
                    cat_name = (c.get("category_name") or "").strip() if isinstance(c, dict) else ""
                    cabinets = c.get("cabinets", []) if isinstance(c, dict) else []
                    if not cat_name:
                        cat_name = sheet
                    # 若分类名是自动生成的默认名（如"分类1"），用sheet名替代
                    # 避免多sheet导入时出现多个同名的"分类1"（含选中sheet）
                    elif re.match(r"^分类\d+$", cat_name):
                        cat_name = sheet
                    normalized_categories.append({"category_name": cat_name, "cabinets": cabinets})

                if not normalized_categories:
                    normalized_categories = [{"category_name": sheet, "cabinets": []}]

                parsed_data.extend(normalized_categories)
            except Exception as e:
                logger.warning("跳过Sheet %s，解析失败: %s", sheet, e)
    else:
        parsed_json_str = parse_excel_with_config_to_json(io.BytesIO(file_bytes), config)
        parsed_data = json.loads(parsed_json_str)
    
    # 2. 转换为导入格式
    column_mapping = config.get("column_mapping", {})
    import_data = convert_to_import_json(parsed_data, column_mapping)
    
    return json.dumps(import_data, ensure_ascii=False, indent=2)