"""
按柜子一一对应填充：
- 标准模板每个柜：分类行 → 柜号+型号行(保留) → BOM表头(保留) → BOM数据区(填充)
- 上传文件每个柜：分类行 → 柜信息行 → 柜BOM表头 → BOM数据
- 只填：分类名称、柜号(柜信息行)、BOM数据；不覆盖型号行、BOM表头。
"""
import warnings
import io
import re
import pandas as pd
from openpyxl import load_workbook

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


def _is_merged_cell(ws, row, col):
    """检查单元格是否是合并单元格的一部分"""
    cell = ws.cell(row=row, column=col)
    for merged_range in ws.merged_cells.ranges:
        if cell.coordinate in merged_range:
            return True, merged_range
    return False, None


def _safe_write_cell(ws, row, col, value):
    """安全地写入单元格值，处理合并单元格"""
    from openpyxl.cell.cell import MergedCell
    
    cell = ws.cell(row=row, column=col)
    
    # 如果是 MergedCell（合并单元格的非主单元格），直接跳过
    if isinstance(cell, MergedCell):
        return
    
    is_merged, merged_range = _is_merged_cell(ws, row, col)
    if is_merged:
        # 只写入合并区域的主单元格（左上角）
        if merged_range.min_row == row and merged_range.min_col == col:
            cell.value = value
    else:
        cell.value = value


def _copy_cell_style(source_cell, target_cell):
    """复制单元格样式"""
    from copy import copy
    from openpyxl.cell.cell import MergedCell
    
    # 跳过 MergedCell（合并单元格的非主单元格）
    if isinstance(source_cell, MergedCell) or isinstance(target_cell, MergedCell):
        return
    
    if source_cell.has_style:
        target_cell.font = copy(source_cell.font)
        target_cell.border = copy(source_cell.border)
        target_cell.fill = copy(source_cell.fill)
        target_cell.number_format = source_cell.number_format
        target_cell.protection = copy(source_cell.protection)
        target_cell.alignment = copy(source_cell.alignment)


def _is_cabinet_row(ws, row_idx):
    """
    检查是否为柜号行（严格模式）
    必须满足以下条件之一：
    1. 某列的值为"柜号"、"柜号："、"柜号:"等表头名称
    2. 第一列匹配柜号模式（如"柜号：xxx"、"1-1"）
    """
    # 检查前10列是否有柜号表头
    for c in range(1, 11):
        cell_val = ws.cell(row=row_idx, column=c).value
        cell_str = str(cell_val).strip() if cell_val else ""
        if cell_str in ["柜号", "柜号：", "柜号:", "柜名", "柜名：", "柜名:", "箱柜编号", "设备编号"]:
            return True
    
    # 检查第一列是否匹配柜号模式
    first = ws.cell(row=row_idx, column=1).value
    if first:
        first_val = str(first).strip()
        # 检查是否为"柜号：xxx"格式
        if first_val.startswith("柜号：") or first_val.startswith("柜号:") or first_val.startswith("柜名：") or first_val.startswith("柜名:"):
            return True
        # 检查是否为标准模板的柜号格式（如"1-1"）
        if any(p in first_val for p in STD_CABINET_ROW_PATTERNS):
            return True
    
    return False


def _parse_std_template_cabinets(ws):
    """
    解析标准模板：找到每个柜的柜号+型号行、BOM表头行、BOM数据区。
    返回: (category_rows, cabinets)
    - category_rows: [row_idx, ...] 分类名称行
    - cabinets: [(cabinet_row, header_row, data_start, data_end), ...]
    """
    category_rows = []
    cabinets = []
    
    r = 1
    while r <= min(ws.max_row, 200):
        # 分类名称行（第一列以"分类"开头，如"分类1"、"分类名称：xxx"）
        first = ws.cell(row=r, column=1).value
        first_str = str(first).strip() if first else ""
        
        # 分类行：第一列以"分类"开头，且该行不是柜号行
        if first_str.startswith("分类") and not _is_cabinet_row(ws, r):
            category_rows.append(r)
            r += 1
            continue
        
        # 柜号+型号行检测
        if _is_cabinet_row(ws, r):
            cabinet_row = r
            header_row = r + 1
            data_start = r + 2
            # 找BOM数据区结束（到下一个柜号行或分类行或总计行）
            data_end = data_start
            while data_end <= min(ws.max_row, 200):
                next_first = ws.cell(row=data_end, column=1).value
                next_first_str = str(next_first).strip() if next_first else ""
                next_str = "".join(str(ws.cell(row=data_end, column=c).value or "") for c in range(1, 20))
                
                # 检测汇总行
                if any(k in next_str for k in SUMMARY_KEYWORDS):
                    data_end -= 1
                    break
                
                # 检测分类行：第一列以"分类"开头，且不是柜号行
                if next_first_str.startswith("分类") and not _is_cabinet_row(ws, data_end):
                    data_end -= 1
                    break
                
                # 检测下一个柜号行
                if _is_cabinet_row(ws, data_end):
                    data_end -= 1
                    break
                
                data_end += 1
            cabinets.append((cabinet_row, header_row, data_start, data_end))
            r = data_end + 1  # 继续检查下一行
            continue
        
        r += 1
    
    return category_rows, cabinets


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


def _get_template_cabinet_info(ws):
    """
    获取标准模板中第一个柜子的结构信息，用于复制。
    返回: (cabinet_row, header_row, data_start, data_end, max_col, cabinet_row_data, header_row_data)
    """
    category_rows, cabinets = _parse_std_template_cabinets(ws)
    
    if not cabinets:
        return None
    
    # 使用第一个柜子作为模板
    cabinet_row, header_row, data_start, data_end = cabinets[0]
    max_col = ws.max_column
    
    # 保存柜号行和表头行的数据和样式
    cabinet_row_data = []
    for col in range(1, max_col + 1):
        cell = ws.cell(row=cabinet_row, column=col)
        cabinet_row_data.append({
            'value': cell.value,
            'font': cell.font.copy() if cell.font else None,
            'border': cell.border.copy() if cell.border else None,
            'fill': cell.fill.copy() if cell.fill else None,
            'alignment': cell.alignment.copy() if cell.alignment else None,
            'number_format': cell.number_format,
        })
    
    header_row_data = []
    for col in range(1, max_col + 1):
        cell = ws.cell(row=header_row, column=col)
        header_row_data.append({
            'value': cell.value,
            'font': cell.font.copy() if cell.font else None,
            'border': cell.border.copy() if cell.border else None,
            'fill': cell.fill.copy() if cell.fill else None,
            'alignment': cell.alignment.copy() if cell.alignment else None,
            'number_format': cell.number_format,
        })
    
    # 保存数据行的样式（使用第一行数据作为模板）
    data_row_style = []
    for col in range(1, max_col + 1):
        cell = ws.cell(row=data_start, column=col)
        data_row_style.append({
            'font': cell.font.copy() if cell.font else None,
            'border': cell.border.copy() if cell.border else None,
            'fill': cell.fill.copy() if cell.fill else None,
            'alignment': cell.alignment.copy() if cell.alignment else None,
            'number_format': cell.number_format,
        })
    
    # 保存合并单元格信息
    cabinet_row_merges = []
    header_row_merges = []
    category_row_merges = []
    
    # 分类行的合并单元格（如果有分类行）
    first_category_row = category_rows[0] if category_rows else None
    
    for merged_range in ws.merged_cells.ranges:
        # 分类行的合并单元格
        if first_category_row and merged_range.min_row == first_category_row and merged_range.max_row == first_category_row:
            category_row_merges.append({
                'min_col': merged_range.min_col,
                'max_col': merged_range.max_col,
            })
        # 柜号行的合并单元格
        if merged_range.min_row == cabinet_row and merged_range.max_row == cabinet_row:
            cabinet_row_merges.append({
                'min_col': merged_range.min_col,
                'max_col': merged_range.max_col,
            })
        # 表头行的合并单元格
        if merged_range.min_row == header_row and merged_range.max_row == header_row:
            header_row_merges.append({
                'min_col': merged_range.min_col,
                'max_col': merged_range.max_col,
            })
    
    return {
        'category_rows': category_rows,
        'first_cabinet_row': cabinet_row,
        'first_header_row': header_row,
        'max_col': max_col,
        'cabinet_row_data': cabinet_row_data,
        'header_row_data': header_row_data,
        'data_row_style': data_row_style,
        'cabinet_row_merges': cabinet_row_merges,
        'header_row_merges': header_row_merges,
        'category_row_merges': category_row_merges,
    }


def process_excel(client_data, standard_template_path):
    """
    按柜子一一对应填充：为每个上传的柜子创建独立的结构区域。
    
    参数:
        client_data: 上传文件的 BytesIO 对象
        standard_template_path: 标准模板文件路径
    
    返回:
        BytesIO 对象，包含处理后的 Excel 文件
    """
    from openpyxl.cell.cell import MergedCell
    from copy import copy
    
    # 1. 解析上传文件
    with _SuppressPrintAreaWarning():
        raw = pd.read_excel(client_data, header=None)
    uploaded_sections = _parse_uploaded_cabinets(raw)
    
    # 2. 打开标准模板
    with _SuppressPrintAreaWarning():
        wb = load_workbook(standard_template_path, keep_vba=True)
    ws = wb.active
    
    # 3. 获取模板信息
    template_info = _get_template_cabinet_info(ws)
    if not template_info:
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        return output
    
    # 4. 检查是否有数据
    if not uploaded_sections:
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        return output
    
    # 5. 准备模板信息
    max_col = template_info['max_col']
    cabinet_row_data = template_info['cabinet_row_data']
    header_row_data = template_info['header_row_data']
    data_row_style = template_info['data_row_style']
    
    # 获取分类行样式（从模板的第一个分类行）
    category_rows = template_info.get('category_rows', [])
    category_row_style = []
    first_category_row = None
    if category_rows:
        first_category_row = category_rows[0]
        for col in range(1, max_col + 1):
            cell = ws.cell(row=first_category_row, column=col)
            category_row_style.append({
                'value': cell.value,
                'font': cell.font.copy() if cell.font else None,
                'border': cell.border.copy() if cell.border else None,
                'fill': cell.fill.copy() if cell.fill else None,
                'alignment': cell.alignment.copy() if cell.alignment else None,
                'number_format': cell.number_format,
            })
    
    # 从模板第一个分类行开始写（保留模板头部）
    if first_category_row:
        current_row = first_category_row
    else:
        current_row = template_info['first_cabinet_row']
    
    # 计算总共需要多少行
    total_rows_needed = 0
    for cat_name, cabinets in uploaded_sections:
        total_rows_needed += 1  # 分类行
        for cab_info, bom_header, bom_rows in cabinets:
            total_rows_needed += 2 + len(bom_rows)  # 柜号行 + 表头行 + 数据行
    
    # 确保有足够的行
    rows_available = ws.max_row - current_row + 1
    if total_rows_needed > rows_available:
        ws.insert_rows(current_row + rows_available, total_rows_needed - rows_available + 100)
    
    # 7. 获取标准模板表头
    std_header = [h['value'] for h in header_row_data]
    std_header = [h if h is not None else "" for h in std_header]
    std_header_stripped = [str(h).strip() if h else "" for h in std_header]
    
    # 获取合并单元格信息
    cabinet_row_merges = template_info.get('cabinet_row_merges', [])
    header_row_merges = template_info.get('header_row_merges', [])
    category_row_merges = template_info.get('category_row_merges', [])
    
    # 8. 按分类-柜子结构写入
    for cat_idx, (cat_name, cabinets) in enumerate(uploaded_sections):
        category_num = cat_idx + 1  # 分类编号从1开始
        category_row_num = current_row  # 记录分类行的行号
        
        # 8.0 写分类名称行
        for col in range(1, max_col + 1):
            cell = ws.cell(row=current_row, column=col)
            if isinstance(cell, MergedCell):
                continue
            
            # 复制分类行样式（包括背景色）
            if category_row_style and col <= len(category_row_style):
                style = category_row_style[col - 1]
                if style.get('font'):
                    cell.font = copy(style['font'])
                if style.get('border'):
                    cell.border = copy(style['border'])
                if style.get('fill'):
                    cell.fill = copy(style['fill'])
                if style.get('alignment'):
                    cell.alignment = copy(style['alignment'])
                if style.get('number_format'):
                    cell.number_format = style['number_format']
            
            # 第1列：保留模板格式，在分类名称标签后追加分类名
            if col == 1:
                # 如果分类名为空，使用默认分类名"分类1"、"分类2"等
                display_cat_name = cat_name if cat_name else f"分类{category_num}"
                
                template_val = category_row_style[0].get('value', '') if category_row_style else ''
                if template_val and ('分类名称' in str(template_val) or '分类' in str(template_val)):
                    # 模板格式如 "分类名称：高压配电室"，替换为 "分类名称：{上传的分类名}"
                    if '：' in str(template_val) or ':' in str(template_val):
                        prefix = str(template_val).replace('：', ':').split(':')[0]
                        cell.value = f"{prefix}：{display_cat_name}"
                    else:
                        cell.value = f"分类名称：{display_cat_name}"
                else:
                    cell.value = f"分类名称：{display_cat_name}"
            else:
                # 其他列保持空（不写入值，但样式已复制）
                cell.value = None
        
        # 复制分类行的合并单元格
        for merge_info in category_row_merges:
            try:
                ws.merge_cells(
                    start_row=category_row_num,
                    start_column=merge_info['min_col'],
                    end_row=category_row_num,
                    end_column=merge_info['max_col']
                )
            except:
                pass
        
        current_row += 1
        
        # 8.1-8.3 写入该分类下的所有柜子
        for cab_idx, (cab_info, bom_header, bom_rows) in enumerate(cabinets):
            cabinet_num = cab_idx + 1  # 柜子编号从1开始
            cabinet_id = f"{category_num}-{cabinet_num}"  # 如 1-1, 1-2, 2-1, 2-2
            
            cabinet_row_num = current_row  # 记录柜号行的行号
            
            # 从上传文件的柜信息行提取各字段（柜号、型号、名称、备注等）
            # 字段同义词映射：从配置文件加载
            cabinet_field_synonyms = get_cabinet_field_synonyms()
            
            uploaded_cab_fields = {}  # {标准字段名: 值}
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
                                    uploaded_cab_fields[std_field] = field_value
                                    break
                            else:
                                if field_value:  # 只有有值时才存储
                                    uploaded_cab_fields[field_name] = field_value
                        elif c + 1 < len(cab_info):
                            # 可能是标签在当前列，值在下一列
                            next_val = _cell_str(cab_info.iloc[c + 1])
                            if next_val:
                                for std_field, synonyms in cabinet_field_synonyms.items():
                                    if val in synonyms or any(syn in val for syn in synonyms):
                                        uploaded_cab_fields[std_field] = next_val
                                        break
            
            # 写柜号行
            written_fields = set()  # 记录已写入的字段
            
            for col in range(1, max_col + 1):
                cell = ws.cell(row=current_row, column=col)
                if isinstance(cell, MergedCell):
                    continue
                
                style = cabinet_row_data[col - 1] if col <= len(cabinet_row_data) else {}
                
                # 复制样式
                if style.get('font'):
                    cell.font = copy(style['font'])
                if style.get('border'):
                    cell.border = copy(style['border'])
                if style.get('fill'):
                    cell.fill = copy(style['fill'])
                if style.get('alignment'):
                    cell.alignment = copy(style['alignment'])
                if style.get('number_format'):
                    cell.number_format = style['number_format']
                
                # 获取模板原始值
                template_val = style.get('value', '')
                template_val_str = str(template_val) if template_val else ''
                
                # 第1列写柜子编号
                if col == 1:
                    cell.value = cabinet_id
                else:
                    # 尝试匹配模板字段和上传文件的字段
                    matched = False
                    for std_field in ['柜号', '型号', '名称', '备注', '尺寸', '数量', '单位', '图号']:
                        # 检查模板字段是否匹配（支持同义词）
                        synonyms = cabinet_field_synonyms.get(std_field, [std_field])
                        if any(syn in template_val_str for syn in synonyms):
                            if std_field in uploaded_cab_fields:
                                # 保持模板格式，填入上传文件的值
                                if '：' in template_val_str or ':' in template_val_str:
                                    prefix = template_val_str.replace('：', ':').split(':')[0]
                                    cell.value = f"{prefix}：{uploaded_cab_fields[std_field]}"
                                else:
                                    cell.value = uploaded_cab_fields[std_field]
                                written_fields.add(std_field)
                                matched = True
                            break
                    if not matched:
                        cell.value = template_val
            
            # 将未写入的字段追加到柜号行末尾的空白列
            unwritten_fields = {k: v for k, v in uploaded_cab_fields.items() 
                               if k not in written_fields and k in cabinet_field_synonyms}
            if unwritten_fields:
                # 找到下一个空白列
                next_col = max_col + 1
                for field_name, field_value in unwritten_fields.items():
                    cell = ws.cell(row=current_row, column=next_col)
                    if not isinstance(cell, MergedCell):
                        cell.value = f"{field_name}：{field_value}"
                        # 复制样式（使用最后一列的样式）
                        if cabinet_row_data and len(cabinet_row_data) > 0:
                            last_style = cabinet_row_data[-1]
                            if last_style.get('font'):
                                cell.font = copy(last_style['font'])
                            if last_style.get('border'):
                                cell.border = copy(last_style['border'])
                            if last_style.get('alignment'):
                                cell.alignment = copy(last_style['alignment'])
                        next_col += 1
            
            # 复制柜号行的合并单元格
            for merge_info in cabinet_row_merges:
                try:
                    ws.merge_cells(
                        start_row=cabinet_row_num, 
                        start_column=merge_info['min_col'],
                        end_row=cabinet_row_num, 
                        end_column=merge_info['max_col']
                    )
                except:
                    pass  # 如果已经合并或出错，跳过
            
            current_row += 1
            header_row_num = current_row  # 记录表头行的行号
            
            # 8.2 写表头行
            for col in range(1, max_col + 1):
                cell = ws.cell(row=current_row, column=col)
                if isinstance(cell, MergedCell):
                    continue
                
                style = header_row_data[col - 1] if col <= len(header_row_data) else {}
                
                # 复制样式和值
                if style.get('font'):
                    cell.font = copy(style['font'])
                if style.get('border'):
                    cell.border = copy(style['border'])
                if style.get('fill'):
                    cell.fill = copy(style['fill'])
                if style.get('alignment'):
                    cell.alignment = copy(style['alignment'])
                if style.get('number_format'):
                    cell.number_format = style['number_format']
                cell.value = style.get('value')
            
            # 复制表头行的合并单元格
            for merge_info in header_row_merges:
                try:
                    ws.merge_cells(
                        start_row=header_row_num, 
                        start_column=merge_info['min_col'],
                        end_row=header_row_num, 
                        end_column=merge_info['max_col']
                    )
                except:
                    pass  # 如果已经合并或出错，跳过
            
            current_row += 1
            header_row_for_mapping = current_row - 1  # 表头行的行号
            
            # 8.3 写BOM数据行
            # 构建上传文件列名到索引的映射
            bom_header_stripped = [str(h).strip() if h else "" for h in bom_header] if bom_header else []
            bom_col_to_idx = {name: idx for idx, name in enumerate(bom_header_stripped) if name}
            # 构建去空格版本的映射，用于模糊匹配
            bom_col_to_idx_nospace = {name.replace(" ", "").replace("　", ""): idx 
                                      for name, idx in bom_col_to_idx.items()}
            
            # 构建模板列名到上传文件列索引的映射（优先直接匹配，其次AI匹配）
            template_to_bom_idx = {}
            for col_idx, template_col in enumerate(std_header_stripped):
                if not template_col:
                    continue
                
                # 使用智能匹配（同义词配置 + 模糊匹配）
                matched_bom_col = None
                
                # 1. 直接匹配
                if template_col in bom_col_to_idx:
                    template_to_bom_idx[col_idx] = bom_col_to_idx[template_col]
                    continue
                
                # 2. 去空格后直接匹配
                template_col_nospace = template_col.replace(" ", "").replace("　", "")
                if template_col_nospace in bom_col_to_idx_nospace:
                    template_to_bom_idx[col_idx] = bom_col_to_idx_nospace[template_col_nospace]
                    continue
                
                # 3. 同义词配置匹配
                bom_synonyms = get_bom_column_synonyms()
                for bom_name, bom_idx in bom_col_to_idx.items():
                    # 检查上传文件的列名是否匹配模板列的同义词
                    synonyms_list = bom_synonyms.get(template_col, [])
                    bom_name_nospace = bom_name.replace(" ", "").replace("　", "")
                    for syn in synonyms_list:
                        syn_nospace = syn.replace(" ", "").replace("　", "")
                        if bom_name_nospace == syn_nospace or syn_nospace in bom_name_nospace:
                            template_to_bom_idx[col_idx] = bom_idx
                            matched_bom_col = bom_name
                            break
                    if matched_bom_col:
                        break
                
                if matched_bom_col:
                    continue
                
                # 4. 模糊匹配兜底
                all_bom_names = list(bom_col_to_idx.keys())
                fuzzy_result, score = fuzzy_match(template_col, all_bom_names, threshold=0.5)
                if fuzzy_result:
                    template_to_bom_idx[col_idx] = bom_col_to_idx[fuzzy_result]
            
            seq_num = 1
            for row_data in bom_rows:
                for col in range(1, max_col + 1):
                    cell = ws.cell(row=current_row, column=col)
                    if isinstance(cell, MergedCell):
                        continue
                    
                    # 复制数据行样式
                    style = data_row_style[col - 1] if col <= len(data_row_style) else {}
                    if style.get('font'):
                        cell.font = copy(style['font'])
                    if style.get('border'):
                        cell.border = copy(style['border'])
                    if style.get('fill'):
                        cell.fill = copy(style['fill'])
                    if style.get('alignment'):
                        cell.alignment = copy(style['alignment'])
                    if style.get('number_format'):
                        cell.number_format = style['number_format']
                    
                    # 第一列是序号
                    if col == 1:
                        cell.value = seq_num
                    else:
                        val = None
                        col_idx = col - 1  # 0-based index
                        
                        # 从映射中获取上传文件的列索引
                        if col_idx in template_to_bom_idx:
                            bom_idx = template_to_bom_idx[col_idx]
                            if bom_idx < len(row_data):
                                v = row_data[bom_idx]
                                val = None if pd.isna(v) else v
                    
                        cell.value = val
                
                current_row += 1
                seq_num += 1
    
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output


def process_excel_with_config(client_data, standard_template_path, config):
    """
    使用用户配置处理Excel文件
    
    参数:
        client_data: 上传文件的 BytesIO 对象
        standard_template_path: 标准模板文件路径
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
        BytesIO 对象，包含处理后的 Excel 文件
    """
    from openpyxl.cell.cell import MergedCell
    from copy import copy
    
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
    cab_rows = cab_config.get("rows", []) if cab_config else []  # 多行柜信息的行号列表
    cab_first_row = cab_rows[0] if cab_rows else None  # 柜信息的第一行行号（用于计算偏移）
    # 计算多行柜信息的行间距（用于识别同一柜的多行信息）
    cab_row_offsets = []
    if len(cab_rows) > 1:
        cab_row_offsets = [cab_rows[i] - cab_rows[0] for i in range(1, len(cab_rows))]
    
    # 获取配置中柜号所在的列（提前获取）
    cab_field_mapping = cab_config.get('fieldMapping', {})
    cabinet_id_col = None
    if cab_field_mapping and cab_field_mapping.get('柜号'):
        cabinet_id_col = cab_field_mapping['柜号'].get('col')
    
    bom_config = config.get("bom_header") or {}
    bom_keywords = bom_config.get("keywords", ["元件名称", "物品名称"]) if bom_config else ["元件名称", "物品名称"]
    # 合并默认BOM表头关键词，避免“第一柜和后续柜表头字段不一致”导致后续表头漏识别
    _DEFAULT_BOM_HEADER_KW = ["元器件名", "元件名称", "产品名称", "物料名称", "物品名称", "型号规格", "单位", "数量", "单价", "总价", "生产厂家"]
    all_bom_keywords = list(set((bom_keywords or []) + _DEFAULT_BOM_HEADER_KW))
    bom_header_row = bom_config.get("row") if bom_config else None  # BOM表头行号（1-based）
    # 严格模式：后续柜严格按第一柜（或配置指定行）的BOM表头解析
    strict_first_bom_header = config.get("strict_first_bom_header", True)
    locked_bom_header = None
    configured_bom_header_idx = (bom_header_row - 1) if isinstance(bom_header_row, int) and bom_header_row > 0 else None
    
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
    
    for idx in range(len(raw)):
        row = raw.iloc[idx]
        row_str = "".join(str(v) if pd.notna(v) else "" for v in row)
        row_str_compact = re.sub(r"\s+", "", row_str)
        first_cell = str(row.iloc[0]) if pd.notna(row.iloc[0]) else ""

        # 优先锁定配置中的BOM表头行，作为全局唯一表头
        if strict_first_bom_header and locked_bom_header is None and bom_header_row and idx == (bom_header_row - 1):
            locked_bom_header = [str(v).strip() if pd.notna(v) else "" for v in row]
            last_bom_header = locked_bom_header
        
        # 先检测是否是 BOM 表头行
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
                    # 值不包含关键词，直接使用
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
            current_bom_header = None
            current_bom_rows = []
            continue
        
        # 检测柜子开始前标识行（如"工程名称"等项目信息行）
        # 遇到这些行表示当前柜子的BOM已结束，准备开始新柜子
        # 注意：如果该行同时包含柜信息关键词，优先作为柜信息行处理
        is_cabinet_start_marker = cabinet_start_keywords and any(kw in row_str for kw in cabinet_start_keywords)
        
        # 柜信息行检测：根据配置中柜号所在的列来判断
        is_cabinet_info_row = False
        cabinet_row_tokens = ['柜号：', '柜号:', '设备编号：', '设备编号:', '柜名：', '柜名:', '箱柜']
        
        if not is_bom_header_row:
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
                            cabinet_id_keywords = ['柜号', '设备编号', '柜名', '箱柜编号']
                            
                            is_header = cell_str in cabinet_id_keywords
                            has_keyword_prefix = any(cell_str.startswith(kw + '：') or cell_str.startswith(kw + ':') for kw in cabinet_id_keywords)
                            
                            # 柜号列有值，且行内有关键词，且不在BOM数据收集状态
                            has_keyword_in_row = cab_keyword and cab_keyword in row_str
                            
                            if is_header or has_keyword_prefix:
                                is_cabinet_info_row = True
                            elif has_keyword_in_row and not in_bom_collecting:
                                is_cabinet_info_row = True
                            elif row_has_cabinet_token and not in_bom_collecting:
                                # 兜底：后续柜字段顺序可能与首柜不同，按整行特征识别
                                is_cabinet_info_row = True
                            elif cabinet_bom_same_row_mode:
                                header_keywords = ['设备代号', '柜号', '编号', '序号', '名称', '型号', '元件名称']
                                is_header_content = cell_str in header_keywords
                                if not is_header_content:
                                    is_cabinet_info_row = True

                # 兜底：配置列为空或位置变化时，仍可按整行柜信息特征识别
                if not is_cabinet_info_row and not in_bom_collecting and row_has_cabinet_token:
                    is_cabinet_info_row = True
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
            current_cabinet_info = row
            current_cabinet_start_idx = idx  # 记录当前柜子起始行索引
            current_cabinet_raw_rows = {0: list(row)}  # 保存原始行数据 {offset: row_data}
            
            # 记录需要跳过的行索引（柜信息的后续行）
            skip_row_indices = set()
            
            # 如果有多行柜信息配置，收集后续行的数据
            if cab_row_offsets:
                # 合并多行数据：将后续行的非空单元格添加到 current_cabinet_info
                cabinet_info_combined = list(row)  # 转为列表以便修改
                for offset in cab_row_offsets:
                    next_idx = idx + offset
                    if next_idx < len(raw):
                        next_row = raw.iloc[next_idx]
                        next_row_str = "".join(str(v) if pd.notna(v) else "" for v in next_row)
                        
                        # 检查该行是否像是BOM表头行（包含BOM关键词）
                        # 如果是BOM表头行，不应该被跳过
                        is_bom_header_like = any(kw in next_row_str for kw in all_bom_keywords)
                        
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
        
        # 检测BOM表头行
        # 注意：BOM表头可能在柜信息之前出现（如表头在第1行，柜信息在第2行的情况）
        if any(kw in row_str for kw in all_bom_keywords):
            # 检查是否真的是表头（第一列通常为空或"序号"）
            if first_cell == "" or "序" in first_cell:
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

        # 汇总行检测（合计/汇总/总计）: 结束当前柜，允许后续柜重新识别
        if current_cabinet_info is not None and any(kw in row_str_compact for kw in ["合计", "汇总", "总计"]):
            # 如果用户已将触发汇总检测的精确关键词本身加入了过滤列表，则仅跳过该行，不结束柜子
            # 注意：必须检查精确触发词（"合计"/"汇总"/"总计"），不能用子串匹配 skip_row_keywords，
            # 否则 skip=['单台合计'] 会因 "单台合计" 包含 "合计" 而误阻止柜子结束
            triggered_kw = next((kw for kw in ["合计", "汇总", "总计"] if kw in row_str_compact), None)
            if skip_row_keywords and triggered_kw:
                non_empty_cells = [re.sub(r"\s+", "", str(v)).rstrip(":：") for v in row if pd.notna(v) and str(v).strip()]
                normalized_skip_keywords = [re.sub(r"\s+", "", str(kw)).rstrip(":：") for kw in skip_row_keywords if kw]
                exact_skip_match = next((kw for kw in normalized_skip_keywords if any(cell == kw for cell in non_empty_cells)), None)
                if exact_skip_match:
                    continue
            # 存储汇总行数据供柜信息字段映射使用（如用户从合计行拾取单位/数量）
            summary_row_data = [v if pd.notna(v) else None for v in row]
            current_cabinet_raw_rows['_summary'] = summary_row_data
            if current_bom_rows:
                current_cabinets.append((current_cabinet_info, current_cabinet_raw_rows, current_bom_header, current_bom_rows))
            if current_bom_header is not None:
                last_bom_header = current_bom_header
            current_cabinet_info = None
            current_cabinet_raw_rows = {}
            current_bom_header = None
            current_bom_rows = []
            continue
        
        # BOM数据行 - 如果没有当前表头，尝试使用上一个表头（共用表头场景）
        if current_cabinet_info is not None and current_bom_header is None and last_bom_header:
            current_bom_header = last_bom_header

        # 严格模式兜底：始终优先使用锁定表头
        if strict_first_bom_header and current_cabinet_info is not None and locked_bom_header is not None:
            current_bom_header = locked_bom_header
        
        if current_cabinet_info is not None and current_bom_header is not None:
            # 小计行仅跳过，不结束柜（后续可能还有外壳/水平母排等行）
            if "小计" in row_str:
                continue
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
    
    # 调试日志
    import logging
    logger = logging.getLogger("uvicorn.error")
    logger.info(f"[分类检测] cat_keyword='{cat_keyword}', cat_value_col={cat_value_col}, cat_non_empty_cols={cat_non_empty_cols}, cat_start_row={cat_start_row}")
    logger.info(f"[分类检测] 解析结果: 共 {len(sections)} 个分类")
    for si, (scat, scabs) in enumerate(sections):
        logger.info(f"  分类{si+1}: '{scat}', 柜子数: {len(scabs)}")
    
    # 4. 打开标准模板
    with _SuppressPrintAreaWarning():
        wb = load_workbook(standard_template_path)
    ws = wb.active
    
    # 5. 获取模板信息
    template_info = _get_template_cabinet_info(ws)
    if not template_info:
        wb.save(output_path)
        return {}
    
    # 6. 准备模板数据
    max_col = template_info['max_col']
    cabinet_row_data = template_info['cabinet_row_data']
    header_row_data = template_info['header_row_data']
    data_row_style = template_info['data_row_style']
    
    # 获取分类行样式
    category_rows = template_info.get('category_rows', [])
    category_row_style = []
    first_category_row = None
    if category_rows:
        first_category_row = category_rows[0]
        for col in range(1, max_col + 1):
            cell = ws.cell(row=first_category_row, column=col)
            category_row_style.append({
                'value': cell.value,
                'font': cell.font.copy() if cell.font else None,
                'border': cell.border.copy() if cell.border else None,
                'fill': cell.fill.copy() if cell.fill else None,
                'alignment': cell.alignment.copy() if cell.alignment else None,
                'number_format': cell.number_format,
            })
    
    # 确定起始行
    if first_category_row:
        current_row = first_category_row
    else:
        current_row = template_info['first_cabinet_row']
    
    # 计算需要的行数
    total_rows_needed = 0
    for cat_name, cabinets in sections:
        total_rows_needed += 1  # 分类行
        for cab_info, cab_raw_rows, bom_header, bom_rows in cabinets:
            total_rows_needed += 2 + len(bom_rows)
    
    # 确保有足够行
    rows_available = ws.max_row - current_row + 1
    if total_rows_needed > rows_available:
        ws.insert_rows(current_row + rows_available, total_rows_needed - rows_available + 100)
    
    # 获取模板表头
    std_header = [h['value'] for h in header_row_data]
    std_header_stripped = [str(h).strip() if h else "" for h in std_header]
    
    # 获取合并单元格信息
    cabinet_row_merges = template_info.get('cabinet_row_merges', [])
    header_row_merges = template_info.get('header_row_merges', [])
    category_row_merges = template_info.get('category_row_merges', [])
    
    # 8. 写入数据
    column_mapping = config.get("column_mapping") or {}
    skip_row_keywords = config.get("skip_row_keywords") or []  # 不导入行关键词列表
    
    for cat_idx, (cat_name, cabinets) in enumerate(sections):
        category_num = cat_idx + 1
        category_row_num = current_row  # 记录分类行的行号
        
        # 写分类行
        for col in range(1, max_col + 1):
            cell = ws.cell(row=current_row, column=col)
            if isinstance(cell, MergedCell):
                continue
            
            if category_row_style and col <= len(category_row_style):
                style = category_row_style[col - 1]
                if style.get('font'):
                    cell.font = copy(style['font'])
                if style.get('border'):
                    cell.border = copy(style['border'])
                if style.get('fill'):
                    cell.fill = copy(style['fill'])
                if style.get('alignment'):
                    cell.alignment = copy(style['alignment'])
            
            if col == 1:
                # 如果分类名为空，使用默认分类名"分类1"、"分类2"等
                display_cat_name = cat_name if cat_name else f"分类{category_num}"
                cell.value = f"分类名称：{display_cat_name}"
            else:
                cell.value = None
        
        # 复制分类行的合并单元格
        for merge_info in category_row_merges:
            try:
                ws.merge_cells(
                    start_row=category_row_num,
                    start_column=merge_info['min_col'],
                    end_row=category_row_num,
                    end_column=merge_info['max_col']
                )
            except:
                pass
        
        current_row += 1
        
        # 写每个柜子
        for cab_idx, (cab_info, cab_raw_rows, bom_header, bom_rows) in enumerate(cabinets):
            cabinet_num = cab_idx + 1
            cabinet_id = f"{category_num}-{cabinet_num}"
            
            # 从上传文件的柜信息行提取各字段（柜号、型号、名称、备注等）
            # 字段同义词映射：从配置文件加载
            cabinet_field_synonyms = get_cabinet_field_synonyms()
            
            uploaded_cab_fields = {}  # {标准字段名: 值}
            
            # 优先使用前端配置的 fieldMapping（用列索引和行偏移从原始行取值）
            field_mapping = cab_config.get('fieldMapping', {})
            if field_mapping and cab_raw_rows:
                for field_name, mapping_info in field_mapping.items():
                    if mapping_info and isinstance(mapping_info, dict) and mapping_info.get('col'):
                        # col 是 1-based 的列索引，转换为 0-based
                        col_idx = mapping_info['col'] - 1
                        # row 是原始配置时的行号，计算相对于柜信息起始行的偏移量
                        mapping_row = mapping_info.get('row', 0)
                        row_offset = (mapping_row - cab_first_row) if cab_first_row and mapping_row else 0
                        
                        cell_val = None
                        # 从对应的原始行取值
                        if row_offset in cab_raw_rows:
                            raw_row = cab_raw_rows[row_offset]
                            if 0 <= col_idx < len(raw_row):
                                cell_val = raw_row[col_idx]
                        else:
                            # 检查字段是否来自远离柜信息的行（如汇总/合计行）
                            max_cab_offset = max((k for k in cab_raw_rows if isinstance(k, int)), default=0)
                            if '_summary' in cab_raw_rows and row_offset > max_cab_offset + 5:
                                # 从当前柜子的汇总行读取（每个柜有自己的汇总行）
                                raw_row = cab_raw_rows['_summary']
                                if 0 <= col_idx < len(raw_row):
                                    cell_val = raw_row[col_idx]
                            # 回退到合并后的 cab_info
                            if cell_val is None and cab_info is not None and 0 <= col_idx < len(cab_info):
                                cell_val = cab_info.iloc[col_idx]
                        
                        if cell_val is not None and (not isinstance(cell_val, float) or not pd.isna(cell_val)):
                            cell_str = str(cell_val).strip()
                            # 如果单元格值包含冒号，提取冒号后面的内容
                            if '：' in cell_str or ':' in cell_str:
                                parts = cell_str.replace('：', ':').split(':', 1)
                                if len(parts) > 1:
                                    cell_str = parts[1].strip()  # 冒号后为空则为空字符串
                            uploaded_cab_fields[field_name] = cell_str
            
            # 如果没有 fieldMapping 或没有解析到足够的字段，则从原始数据解析
            if not uploaded_cab_fields and cab_info is not None:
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
                                    uploaded_cab_fields[std_field] = field_value
                                    break
                            else:
                                if field_value:  # 只有有值时才存储
                                    uploaded_cab_fields[field_name] = field_value
                        elif c + 1 < len(cab_info):
                            # 可能是标签在当前列，值在下一列
                            next_val = cab_info.iloc[c + 1]
                            if pd.notna(next_val):
                                for std_field, synonyms in cabinet_field_synonyms.items():
                                    if cell_str in synonyms or any(syn in cell_str for syn in synonyms):
                                        uploaded_cab_fields[std_field] = str(next_val).strip()
                                        break
            
            cabinet_row_num = current_row
            
            # 写柜号行
            written_fields = set()  # 记录已写入的字段
            
            for col in range(1, max_col + 1):
                cell = ws.cell(row=current_row, column=col)
                if isinstance(cell, MergedCell):
                    continue
                
                style = cabinet_row_data[col - 1] if col <= len(cabinet_row_data) else {}
                
                if style.get('font'):
                    cell.font = copy(style['font'])
                if style.get('border'):
                    cell.border = copy(style['border'])
                if style.get('fill'):
                    cell.fill = copy(style['fill'])
                if style.get('alignment'):
                    cell.alignment = copy(style['alignment'])
                
                template_val = style.get('value', '')
                template_val_str = str(template_val) if template_val else ''
                
                if col == 1:
                    cell.value = cabinet_id
                else:
                    # 尝试匹配模板字段和上传文件的字段
                    matched = False
                    for std_field in ['柜号', '型号', '名称', '备注', '尺寸', '数量', '单位', '图号']:
                        # 检查模板字段是否匹配（支持同义词）
                        synonyms = cabinet_field_synonyms.get(std_field, [std_field])
                        if any(syn in template_val_str for syn in synonyms):
                            if std_field in uploaded_cab_fields:
                                # 保持模板格式，填入上传文件的值
                                if '：' in template_val_str or ':' in template_val_str:
                                    prefix = template_val_str.replace('：', ':').split(':')[0]
                                    cell.value = f"{prefix}：{uploaded_cab_fields[std_field]}"
                                else:
                                    cell.value = uploaded_cab_fields[std_field]
                                written_fields.add(std_field)
                                matched = True
                            break
                    if not matched:
                        cell.value = template_val
            
            # 将未写入的字段追加到柜号行末尾的空白列
            unwritten_fields = {k: v for k, v in uploaded_cab_fields.items() 
                               if k not in written_fields and k in cabinet_field_synonyms}
            if unwritten_fields:
                next_col = max_col + 1
                for field_name, field_value in unwritten_fields.items():
                    cell = ws.cell(row=current_row, column=next_col)
                    if not isinstance(cell, MergedCell):
                        cell.value = f"{field_name}：{field_value}"
                        if cabinet_row_data and len(cabinet_row_data) > 0:
                            last_style = cabinet_row_data[-1]
                            if last_style.get('font'):
                                cell.font = copy(last_style['font'])
                            if last_style.get('border'):
                                cell.border = copy(last_style['border'])
                            if last_style.get('alignment'):
                                cell.alignment = copy(last_style['alignment'])
                        next_col += 1
            
            # 合并单元格
            for merge_info in cabinet_row_merges:
                try:
                    ws.merge_cells(
                        start_row=cabinet_row_num,
                        start_column=merge_info['min_col'],
                        end_row=cabinet_row_num,
                        end_column=merge_info['max_col']
                    )
                except:
                    pass
            
            current_row += 1
            header_row_num = current_row
            
            # 写表头行
            for col in range(1, max_col + 1):
                cell = ws.cell(row=current_row, column=col)
                if isinstance(cell, MergedCell):
                    continue
                
                style = header_row_data[col - 1] if col <= len(header_row_data) else {}
                
                if style.get('font'):
                    cell.font = copy(style['font'])
                if style.get('border'):
                    cell.border = copy(style['border'])
                if style.get('fill'):
                    cell.fill = copy(style['fill'])
                if style.get('alignment'):
                    cell.alignment = copy(style['alignment'])
                cell.value = style.get('value')
            
            for merge_info in header_row_merges:
                try:
                    ws.merge_cells(
                        start_row=header_row_num,
                        start_column=merge_info['min_col'],
                        end_row=header_row_num,
                        end_column=merge_info['max_col']
                    )
                except:
                    pass
            
            current_row += 1
            
            # 构建列映射
            bom_header_stripped = [str(h).strip() if h else "" for h in bom_header] if bom_header else []
            bom_col_to_idx = {name: idx for idx, name in enumerate(bom_header_stripped) if name}
            # 构建去空格版本的映射，用于模糊匹配
            bom_col_to_idx_nospace = {name.replace(" ", "").replace("　", ""): idx 
                                      for name, idx in bom_col_to_idx.items()}
            
            template_to_bom_idx = {}
            for col_idx, template_col in enumerate(std_header_stripped):
                if not template_col:
                    continue
                
                template_col_nospace = template_col.replace(" ", "").replace("　", "")
                
                # 优先使用用户配置的映射
                if template_col in column_mapping:
                    mapped_col = column_mapping[template_col]
                    mapped_col_nospace = mapped_col.replace(" ", "").replace("　", "")
                    if mapped_col in bom_col_to_idx:
                        template_to_bom_idx[col_idx] = bom_col_to_idx[mapped_col]
                        continue
                    # 去空格后匹配
                    if mapped_col_nospace in bom_col_to_idx_nospace:
                        template_to_bom_idx[col_idx] = bom_col_to_idx_nospace[mapped_col_nospace]
                        continue
                
                # 直接匹配
                if template_col in bom_col_to_idx:
                    template_to_bom_idx[col_idx] = bom_col_to_idx[template_col]
                    continue
                
                # 去空格后直接匹配
                if template_col_nospace in bom_col_to_idx_nospace:
                    template_to_bom_idx[col_idx] = bom_col_to_idx_nospace[template_col_nospace]
                    continue
                
                # 模糊匹配（去空格后）
                for bom_name, bom_idx in bom_col_to_idx.items():
                    bom_name_nospace = bom_name.replace(" ", "").replace("　", "")
                    if template_col_nospace in bom_name_nospace or bom_name_nospace in template_col_nospace:
                        template_to_bom_idx[col_idx] = bom_idx
                        break
            
            # 写BOM数据行
            seq_num = 1
            for row_data in bom_rows:
                # 检查是否包含不导入行关键词
                if skip_row_keywords:
                    row_text = re.sub(r"\s+", "", ' '.join(str(v) if pd.notna(v) else '' for v in row_data))
                    if any(re.sub(r"\s+", "", str(kw)) in row_text for kw in skip_row_keywords if kw):
                        continue  # 跳过该行
                
                for col in range(1, max_col + 1):
                    cell = ws.cell(row=current_row, column=col)
                    if isinstance(cell, MergedCell):
                        continue
                    
                    style = data_row_style[col - 1] if col <= len(data_row_style) else {}
                    if style.get('font'):
                        cell.font = copy(style['font'])
                    if style.get('border'):
                        cell.border = copy(style['border'])
                    if style.get('fill'):
                        cell.fill = copy(style['fill'])
                    if style.get('alignment'):
                        cell.alignment = copy(style['alignment'])
                    
                    if col == 1:
                        cell.value = seq_num
                    else:
                        val = None
                        col_idx = col - 1
                        if col_idx in template_to_bom_idx:
                            bom_idx = template_to_bom_idx[col_idx]
                            if bom_idx < len(row_data):
                                v = row_data[bom_idx]
                                val = None if pd.isna(v) else v
                        cell.value = val
                
                current_row += 1
                seq_num += 1
    
    output = io.BytesIO()
    wb.save(output)
    output.seek(0)
    return output
