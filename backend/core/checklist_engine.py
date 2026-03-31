"""自动检点系统引擎功能：根据检点表规则自动检查BOM表数据
核心设计：1. 语义解析：理解检查内容的真实含义
         2. 目标定位：找到BOM中对应的产品/元器件
         3. 属性检测：检查目标产品的规格参数是否符合要求"""
import pandas as pd
import re
import io
import json
import logging
import math  # 添加math模块用于检查NaN和无穷大
from typing import List, Dict, Any, Optional, Tuple
from dataclasses import dataclass, field, asdict
from enum import Enum
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

logger = logging.getLogger("uvicorn.error")

class RuleType(str, Enum):
    """规则类型枚举"""
    PRODUCT_ATTR_CHECK = "product_attr_check"  # 产品属性检查（核心类型）
    EXISTENCE_CHECK = "existence_check"        # 存在性检查
    VALUE_RANGE = "value_range"                # 数值范围
    COMPLETENESS = "completeness"              # 完整性检查
    RELATIONSHIP = "relationship"              # 关联检查
    MANUAL = "manual"                          # 需人工确认

class CheckStatus(str, Enum):
    """检查状态"""
    PASS = "pass"
    WARN = "warn"
    FAIL = "fail"
    SKIP = "skip"

# ============================================
# 产品关键词库（用于识别BOM中的产品类型）
# ============================================
PRODUCT_KEYWORDS = {
    "框架断路器": ["框架断路器", "ACB", "万能断路器", "DW45", "DW15", "AW45"],
    "塑壳断路器": ["塑壳断路器", "MCCB", "塑壳开关", "CM1", "NSX", "NM8"],
    "小型断路器": ["小型断路器", "MCB", "微型断路器", "DZ47", "C65"],
    "真空断路器": ["真空断路器", "VCB", "VS1", "ZN63", "ZN73"],
    "隔离开关": ["隔离开关", "刀开关", "刀闸", "HD", "HS", "HR"],
    "接触器": ["接触器", "交流接触器", "CJ", "LC1", "CJX"],
    "热继电器": ["热继电器", "热过载", "JR", "LR"],
    "电流互感器": ["电流互感器", "CT", "互感器", "LMZJ", "BH"],
    "电压互感器": ["电压互感器", "PT", "VT", "JDZX"],
    "电容器": ["电容器", "电容", "补偿电容", "BSMJ"],
    "变压器": ["变压器", "配电变压器", "干式变压器", "油浸变压器", "S11", "SCB"],
    "电表": ["电表", "电能表", "电度表", "多功能表", "三相表"],
    "仪表": ["仪表", "电流表", "电压表", "功率表", "频率表"],
    "指示灯": ["指示灯", "信号灯", "AD16", "指示器"],
    "按钮": ["按钮", "按钮开关", "LA39", "XB2"],
    "熔断器": ["熔断器", "保险丝", "熔丝", "RT", "RM"],
    "浪涌保护器": ["浪涌", "SPD", "防雷器", "电涌保护"],
    "接地开关": ["接地开关", "接地刀", "接地"],
    "手车": ["手车", "抽屉"],
}

# ============================================
# 属性关键词库（用于识别检查的属性要求）
# ============================================
ATTR_PATTERNS = {
    "极数": {
        "pattern": r"(\d)[Pp极]",
        "keywords": ["3P", "4P", "5P", "3极", "4极", "三极", "四极"],
        "extract": lambda m: f"{m.group(1)}P"
    },
    "欠压": {
        "pattern": r"欠压|UV|欠电压",
        "keywords": ["欠压", "欠压脱扣", "UV", "欠电压", "瞬时欠压", "延时欠压"],
        "variations": ["瞬时", "延时", "带欠压", "无欠压"]
    },
    "分励": {
        "pattern": r"分励|SHT|分励脱扣",
        "keywords": ["分励", "分励脱扣", "SHT"]
    },
    "电压等级": {
        "pattern": r"(\d+(?:\.\d+)?)\s*[Kk]?[Vv]",
        "keywords": ["10KV", "35KV", "0.4KV", "220V", "380V"],
    },
    "电流等级": {
        "pattern": r"(\d+)\s*[Aa]",
        "keywords": ["630A", "1250A", "1600A", "2000A","2500A", "3150A", "4000A"],
    },
    "分断能力": {
        "pattern": r"(\d+(?:\.\d+)?)\s*[Kk][Aa]",
        "keywords": ["20KA", "25KA", "31.5KA", "40KA", "50KA"],
    },
}

@dataclass
class CheckRule:
    """检点规则"""
    id: str
    name: str # 项目名称
    content: str # 检查内容描述
    rule_type: RuleType = RuleType.PRODUCT_ATTR_CHECK
    config: Dict[str, Any] = field(default_factory=dict)
    description: str = ""

    def to_dict(self):
        return {
            "id": self.id,
            "name": self.name,
            "content": self.content,
            "rule_type": self.rule_type.value if isinstance(self.rule_type, RuleType) else self.rule_type,
            "config": self.config,
            "description": self.description
        }

@dataclass
class CheckResult:
    """检查结果"""
    rule_id: str
    rule_name: str
    status: CheckStatus
    message: str
    matched_value: str = ""
    bom_row: int = -1
    details: Dict[str, Any] = field(default_factory=dict)

    def to_dict(self):
        return {
            "rule_id": self.rule_id,
            "rule_name": self.rule_name,
            "status": self.status.value if isinstance(self.status, CheckStatus) else self.status,
            "message": self.message,
            "matched_value": self.matched_value,
            "bom_row": self.bom_row,
            "details": self.details
        }

class SemanticParser:
    """语义解析器 - 理解检查内容的真实含义（支持LLM增强）"""
    
    def __init__(self, use_llm: bool = False, llm_provider = None):
        self.use_llm = use_llm
        self.llm_provider = llm_provider
    
    def parse(self, content: str) -> Dict[str, Any]:
        """解析单个检点内容"""
        # 如果启用LLM且有provider，使用LLM解析
        if self.use_llm and self.llm_provider:
            try:
                llm_result = self.llm_provider.parse_semantic(content)
                if llm_result and not llm_result.get("need_manual", True):
                    return self._convert_llm_result(llm_result, content)
            except Exception as e:
                logger.warning(f"LLM解析失败，回退到本地规则: {e}")
        
        # 本地规则解析
        return self._local_parse(content)
    
    def parse_batch(self, contents: List[str]) -> List[Dict[str, Any]]:
        """批量解析检点内容（节省LLM调用）"""
        if self.use_llm and self.llm_provider:
            try:
                llm_results = self.llm_provider.parse_semantic_batch(contents)
                results = []
                for i, (content, llm_result) in enumerate(zip(contents, llm_results)):
                    if llm_result and not llm_result.get("need_manual", True):
                        results.append(self._convert_llm_result(llm_result, content))
                    else:
                        results.append(self._local_parse(content))
                return results
            except Exception as e:
                logger.warning(f"LLM批量解析失败，回退到本地规则: {e}")
        
        return [self._local_parse(c) for c in contents]
    
    def _convert_llm_result(self, llm_result: Dict, content: str) -> Dict[str, Any]:
        """将LLM结果转换为标准格式"""
        result = {
            "target_product": llm_result.get("target_product"),
            "target_keywords": llm_result.get("target_keywords", []),
            "check_attrs": [],
            "check_values": {},
            "check_type": "product_attribute",
            "is_boolean_check": False,
            "raw_content": content,
            "llm_parsed": True
        }
        
        # 转换checks
        for check in llm_result.get("checks", []):
            attr = check.get("attribute", "")
            if attr:
                result["check_attrs"].append(attr)
                result["check_values"][attr] = check.get("expected_values", [])
                if check.get("check_type") == "boolean":
                    result["is_boolean_check"] = True
        
        # 确定检查类型
        if llm_result.get("need_manual"):
            result["check_type"] = "manual"
        elif result["target_product"] and result["check_attrs"]:
            result["check_type"] = "product_attribute"
        elif result["target_product"]:
            result["check_type"] = "existence"
        else:
            result["check_type"] = "manual"
        
        return result
    
    def _local_parse(self, content: str) -> Dict[str, Any]:
        """本地规则解析（原有逻辑）"""
        result = {
            "target_product": None,
            "target_keywords": [],
            "check_attrs": [],
            "check_values": {},
            "check_type": "attribute",
            "is_boolean_check": False,
            "raw_content": content,
            "llm_parsed": False
        }

        # 1. 识别目标产品
        for product_name, keywords in PRODUCT_KEYWORDS.items():
            for kw in keywords:
                if kw in content:
                    result["target_product"] = product_name
                    result["target_keywords"] = keywords
                    break
            if result["target_product"]:
                break

        # 2. 识别检查属性和期望值
        for attr_name, attr_config in ATTR_PATTERNS.items():
            keywords = attr_config.get("keywords", [])
            pattern = attr_config.get("pattern", "")

            found_values = []
            for kw in keywords:
                if kw.upper() in content.upper():
                    found_values.append(kw)

            if pattern:
                matches = re.findall(pattern, content, re.IGNORECASE)
                for m in matches:
                    if isinstance(m, tuple):
                        found_values.append("".join(m))
                    else:
                        found_values.append(m)

            if found_values:
                result["check_attrs"].append(attr_name)
                result["check_values"][attr_name] = list(set(found_values))

        # 3. 检测"是否"类型检查
        if "是否" in content:
            result["is_boolean_check"] = True
            bool_match = re.search(r"是否[带有配]?(.+?)(?:[,，。]|$)", content)
            if bool_match:
                check_item = bool_match.group(1).strip()
                for attr_name, attr_config in ATTR_PATTERNS.items():
                    if any(kw in check_item for kw in attr_config.get("keywords", [])):
                        if attr_name not in result["check_attrs"]:
                            result["check_attrs"].append(attr_name)
                        break

        # 4. 确定检查类型
        if not result["target_product"] and not result["check_attrs"]:
            result["check_type"] = "manual"
        elif result["target_product"] and result["check_attrs"]:
            result["check_type"] = "product_attribute"
        elif result["target_product"]:
            result["check_type"] = "existence"
        else:
            result["check_type"] = "attribute_only"

        return result

class ChecklistParser:
    """检点表解析器"""

    DEFAULT_COLUMN_MAP = {
        "序号": ["序号", "编号", "No", "NO", "#"],
        "项目": ["项目", "检查项", "检点项", "项目名称"],
        "内容": ["内容", "检查内容", "检点内容", "详细内容", "规则"],
        "扒图自检确认": ["扒图自检确认", "扒图自检", "扒图确认"],
        "报价自检确认": ["报价自检确认", "报价自检", "报价确认"],
        "审核确认": ["审核确认", "审核"],
        "备注": ["备注", "说明", "注释"]
    }

    def __init__(self, use_llm: bool = False, llm_provider = None):
        self.column_map = self.DEFAULT_COLUMN_MAP.copy()
        self.semantic_parser = SemanticParser(use_llm=use_llm, llm_provider=llm_provider)
        self.use_llm = use_llm
        self.llm_provider = llm_provider

    def parse_checklist(self, excel_data: io.BytesIO, sheet_name: str = None) -> Tuple[List[CheckRule], Dict]:
        """解析检点表Excel为规则列表"""
        # 重要：先重置指针位置
        excel_data.seek(0)
        file_content = excel_data.read()

        # 检查文件大小（可选，防止过大的无效文件）
        if len(file_content) == 0:
            raise ValueError("上传的检点表文件为空")

        # --- 关键修改：使用 Pandas 直接读取，自动处理 .xls 和 .xlsx ---
        try:
            # 将读取的 bytes 内容重新封装为 BytesIO 对象，传递给 pandas
            # pandas 会自动检测格式并选择合适的引擎
            df_all_sheets = pd.read_excel(io.BytesIO(file_content), sheet_name=None, engine=None)
        except Exception as e:
            # 如果 pandas 读取失败，捕获并提供更清晰的错误信息
            logger.exception(f"使用 pandas 读取检点表时失败: {e}")
            raise ValueError(f"无法解析 Excel 文件，请确认文件格式正确且未损坏。内部错误: {e}")

        # --- 从这里开始，逻辑与原代码基本一致 ---
        # 获取目标工作表名称
        available_sheets = list(df_all_sheets.keys())
        if not available_sheets:
            raise ValueError("Excel 文件中未找到任何工作表。")

        if sheet_name and sheet_name in available_sheets:
            target_sheet = sheet_name
        else:
            target_sheet = available_sheets[0]  # 默认使用第一个工作表

        # 读取目标工作表
        df = df_all_sheets[target_sheet]

        header_row_idx = self._find_header_row(df)
        if header_row_idx is None:
            raise ValueError("无法识别检点表表头，请确保表头包含'项目'和'内容'列")

        header_row = df.iloc[header_row_idx]
        column_indices = self._map_columns(header_row)

        # 提取项目名称
        project_name = ""
        for i in range(header_row_idx):
            row_str = " ".join(str(v) for v in df.iloc[i] if pd.notna(v))
            if "项目名称" in row_str or "检点表" in row_str:
                for v in df.iloc[i]:
                    if pd.notna(v) and "项目名称" not in str(v) and "检点表" not in str(v):
                        project_name = str(v).strip()
                        break
                break

        # 解析规则
        rules_data = []  # 先收集数据，后批量解析
        data_start = header_row_idx + 1
        current_category = ""
        rule_idx = 0

        for row_idx in range(data_start, len(df)):
            row = df.iloc[row_idx]

            if row.isna().all():
                continue

            project_col = column_indices.get("项目")
            content_col = column_indices.get("内容")

            if project_col is None or content_col is None:
                continue

            project = str(row.iloc[project_col]).strip() if pd.notna(row.iloc[project_col]) else ""
            content = str(row.iloc[content_col]).strip() if pd.notna(row.iloc[content_col]) else ""

            if not project and not content:
                continue

            if project and not content:
                current_category = project
                continue

            # 收集内容用于后续批量解析
            rule_idx += 1
            rule_id = f"CHK_{rule_idx:03d}"

            rules_data.append({
                "rule_id": rule_id,
                "project": project,
                "content": content,
                "category": current_category
            })

        # 批量语义解析（如果启用LLM，可以减少API调用）
        contents = [r["content"] for r in rules_data]
        if self.use_llm and self.llm_provider and len(contents) > 0:
            # 假设 semantic_parser 有 parse_batch 方法
            parsed_list = self.semantic_parser.parse_batch(contents)
        else:
            # 假设 semantic_parser 有 parse 方法
            parsed_list = [self.semantic_parser.parse(c) for c in contents]

        # 创建规则对象
        rules = []
        for rule_data, parsed in zip(rules_data, parsed_list):
            # 根据解析结果确定规则类型
            check_type = parsed.get("check_type", "product_attribute")  # 添加默认值
            if check_type == "manual":
                rule_type = RuleType.MANUAL
            elif check_type == "product_attribute":
                rule_type = RuleType.PRODUCT_ATTR_CHECK
            elif check_type == "existence":
                rule_type = RuleType.EXISTENCE_CHECK
            else:
                rule_type = RuleType.PRODUCT_ATTR_CHECK  # 默认类型

            rule = CheckRule(
                id=rule_data["rule_id"],
                name=f"{rule_data['category']} - {rule_data['project']}" if rule_data['category'] else rule_data[
                    'project'],
                content=rule_data["content"],
                rule_type=rule_type,
                config=parsed,
                description=f"类别: {rule_data['category']}" if rule_data['category'] else ""
            )
            rules.append(rule)

        metadata = {
            "project_name": project_name,
            "sheet_name": target_sheet,
            "total_rules": len(rules),
            "header_row": header_row_idx + 1,
            "llm_enabled": self.use_llm
        }

        return rules, metadata

    # 以下方法需要您自行实现或确认已存在
    def _find_header_row(self, df: pd.DataFrame):
        # 实现查找表头行的逻辑
        # 示例：查找包含 '项目' 和 '内容' 的行
        for idx, row in df.iterrows():
            if '项目' in row.values and '内容' in row.values:
                return idx
        return None

    def _map_columns(self, header_row: pd.Series):
        # 实现映射列名到索引的逻辑
        # 示例：返回包含 '项目' 和 '内容' 列索引的字典
        column_map = {}
        for col_idx, col_name in enumerate(header_row):
            if pd.notna(col_name):
                col_name_str = str(col_name).strip()
                if col_name_str == '项目':
                    column_map["项目"] = col_idx
                elif col_name_str == '内容':
                    column_map["内容"] = col_idx
        return column_map

    def _find_header_row(self, df: pd.DataFrame) -> Optional[int]:
        for idx in range(min(10, len(df))):
            row = df.iloc[idx]
            row_str = " ".join(str(v) for v in row if pd.notna(v))
            if "项目" in row_str and "内容" in row_str:
                return idx
        return None

    def _map_columns(self, header_row: pd.Series) -> Dict[str, int]:
        indices = {}
        for col_idx, cell in enumerate(header_row):
            if pd.isna(cell):
                continue
            cell_str = str(cell).strip()
            for standard_name, synonyms in self.column_map.items():
                if cell_str in synonyms or any(syn in cell_str for syn in synonyms):
                    indices[standard_name] = col_idx
                    break
        return indices

class BOMProcessor:
    """BOM表数据处理器"""

    def __init__(self):
        self.data = None
        self.header = None
        self.raw_df = None
        self.name_col = None # 产品名称列
        self.spec_col = None # 规格型号列
        self.remark_col = None # 备注列

    def load_bom(self, excel_data: io.BytesIO, sheet_name: str = None) -> Dict:
        """加载BOM数据"""
        excel_data.seek(0)
        xls = pd.ExcelFile(excel_data, engine='openpyxl')

        if sheet_name and sheet_name in xls.sheet_names:
            target_sheet = sheet_name
        else:
            target_sheet = xls.sheet_names[0]

        raw_df = pd.read_excel(xls, sheet_name=target_sheet, header=None)
        header_row = self._find_bom_header(raw_df)

        excel_data.seek(0) # 重新定位到文件开头
        if header_row > 0:
            self.raw_df = pd.read_excel(excel_data, sheet_name=target_sheet, header=header_row, engine='openpyxl')
        else:
            self.raw_df = pd.read_excel(excel_data, sheet_name=target_sheet, engine='openpyxl')

        self.header = list(self.raw_df.columns)
        self.data = self.raw_df.to_dict('records')

        # 识别关键列
        self._identify_key_columns()

        return {
            "sheet_name": target_sheet,
            "header": self.header,
            "row_count": len(self.data),
            "col_count": len(self.header),
            "name_col": self.name_col,
            "spec_col": self.spec_col
        }

    def _identify_key_columns(self):
        """识别BOM中的关键列（产品名称、规格型号等）"""
        name_keywords = ["元件名称", "产品名称", "名称", "物料名称", "设备名称", "器件名称"]
        spec_keywords = ["型号规格", "规格型号", "型号", "规格", "技术参数"]
        remark_keywords = ["备注", "说明", "技术要求"]

        for col in self.header:
            col_str = str(col)
            if not self.name_col and any(kw in col_str for kw in name_keywords):
                self.name_col = col
            if not self.spec_col and any(kw in col_str for kw in spec_keywords):
                self.spec_col = col
            if not self.remark_col and any(kw in col_str for kw in remark_keywords):
                self.remark_col = col

    def _find_bom_header(self, df: pd.DataFrame) -> int:
        bom_keywords = ["序号", "元件名称", "产品名称", "物料名称", "型号规格", "单价", "数量"]
        for idx in range(min(20, len(df))):
            row = df.iloc[idx]
            row_str = " ".join(str(v) for v in row if pd.notna(v))
            matches = sum(1 for kw in bom_keywords if kw in row_str)
            if matches >= 2:
                return idx
        return 0

    def find_products(self, product_keywords: List[str]) -> List[Dict]:
        """
        在BOM中查找匹配的产品
        返回包含产品信息的列表
        """
        if self.raw_df is None:
            return []

        results = []
        for idx, row in self.raw_df.iterrows():
            row_dict = row.to_dict()
            row_text = " ".join(str(v) for v in row_dict.values() if pd.notna(v))

            # 检查是否匹配任一关键词
            for kw in product_keywords:
                if kw.upper() in row_text.upper():
                    results.append({
                        "row_num": idx + 2, # Excel行号（考虑表头）
                        "name": str(row_dict.get(self.name_col, "")) if self.name_col else "",
                        "spec": str(row_dict.get(self.spec_col, "")) if self.spec_col else "",
                        "remark": str(row_dict.get(self.remark_col, "")) if self.remark_col else "",
                        "full_text": row_text,
                        "data": row_dict
                    })
                    break
        return results

    def check_product_attribute(self, product: Dict, attr_name: str, expected_values: List[str]) -> Tuple[bool, str]:
        """
        检查产品的某个属性是否符合预期
        Args:
            product: 产品信息字典
            attr_name: 属性名称（如"极数"、"欠压"）
            expected_values: 期望的属性值列表
        Returns:
            (是否符合, 实际找到的值)
        """
        # 组合产品的所有文本信息
        check_text = f"{product.get('name', '')} {product.get('spec', '')} {product.get('remark', '')} {product.get('full_text', '')}"
        check_text_upper = check_text.upper()

        attr_config = ATTR_PATTERNS.get(attr_name, {})
        pattern = attr_config.get("pattern", "")

        # 使用正则提取实际值
        found_value = None
        if pattern:
            match = re.search(pattern, check_text, re.IGNORECASE)
            if match:
                if match.groups():
                    found_value = match.group(0)
                else:
                    found_value = match.group(0)

        # 关键词匹配
        for ev in expected_values:
            if ev.upper() in check_text_upper:
                return True, ev

        # 如果是布尔检查（是否带XX），检查是否存在
        keywords = attr_config.get("keywords", [])
        for kw in keywords:
            if kw.upper() in check_text_upper:
                return True, kw

        return False, found_value or "未找到"

    def get_column_values(self, col_name: str) -> List[Any]:
        if self.raw_df is None:
            return []
        if col_name in self.raw_df.columns:
            return self.raw_df[col_name].tolist()
        for col in self.raw_df.columns:
            if col_name in str(col) or str(col) in col_name:
                return self.raw_df[col].tolist()
        return []

    def search_value(self, value: str, columns: List[str] = None) -> List[Tuple[int, str, Any]]:
        if self.raw_df is None:
            return []
        results = []
        search_cols = columns if columns else self.raw_df.columns
        for col in search_cols:
            if col not in self.raw_df.columns:
                continue
            for idx, cell in enumerate(self.raw_df[col]):
                if pd.notna(cell) and value.lower() in str(cell).lower():
                    results.append((idx + 1, col, cell))
        return results

class RuleEngine:
    """规则执行引擎"""

    def __init__(self):
        self.handlers = {
            RuleType.PRODUCT_ATTR_CHECK: self._check_product_attribute,
            RuleType.EXISTENCE_CHECK: self._check_existence,
            RuleType.VALUE_RANGE: self._check_value_range,
            RuleType.COMPLETENESS: self._check_completeness,
            RuleType.RELATIONSHIP: self._check_relationship,
            RuleType.MANUAL: self._check_manual,
        }

    def execute(self, rule: CheckRule, bom: BOMProcessor) -> CheckResult:
        rule_type = rule.rule_type
        if isinstance(rule_type, str):
            rule_type = RuleType(rule_type)

        handler = self.handlers.get(rule_type, self._check_manual)
        try:
            return handler(rule, bom)
        except Exception as e:
            logger.exception(f"规则执行失败: {rule.id}")
            return CheckResult(
                rule_id=rule.id,
                rule_name=rule.name,
                status=CheckStatus.FAIL,
                message=f"执行出错: {str(e)}"
            )

    def execute_all(self, rules: List[CheckRule], bom: BOMProcessor) -> List[CheckResult]:
        results = []
        for rule in rules:
            result = self.execute(rule, bom)
            results.append(result)
        return results

    def _check_product_attribute(self, rule: CheckRule, bom: BOMProcessor) -> CheckResult:
        """
        产品属性检查 - 核心检查逻辑
        例如: "框架断路器4P/3P, 是否带欠压（瞬时或延时）"
        1. 找到BOM中所有"框架断路器"
        2. 检查每个断路器的极数是否是4P或3P
        3. 检查每个断路器是否带欠压功能
        """
        config = rule.config
        target_product = config.get("target_product")
        target_keywords = config.get("target_keywords", [])
        check_attrs = config.get("check_attrs", [])
        check_values = config.get("check_values", {})
        is_boolean_check = config.get("is_boolean_check", False)

        # 如果没有识别出目标产品，转为人工检查
        if not target_product:
            return CheckResult(
                rule_id=rule.id,
                rule_name=rule.name,
                status=CheckStatus.WARN,
                message="未识别出目标产品，请人工确认",
                details={"raw_content": rule.content}
            )

        # 在BOM中查找目标产品
        products = bom.find_products(target_keywords)
        if not products:
            return CheckResult(
                rule_id=rule.id,
                rule_name=rule.name,
                status=CheckStatus.WARN,
                message=f"BOM中未找到【{target_product}】，请确认是否需要",
                details={"searched_keywords": target_keywords}
            )

        # 检查每个产品的属性
        check_results = []
        all_pass = True
        for product in products:
            product_result = {
                "row": product["row_num"],
                "name": product["name"],
                "spec": product["spec"],
                "attr_checks": {}
            }
            for attr in check_attrs:
                expected = check_values.get(attr, [])
                passed, actual = bom.check_product_attribute(product, attr, expected)
                product_result["attr_checks"][attr] = {
                    "expected": expected,
                    "actual": actual,
                    "passed": passed
                }
                if not passed:
                    all_pass = False
            check_results.append(product_result)

        # 生成结果消息
        if all_pass:
            matched_info = []
            for pr in check_results[:3]: # 限制展示条数
                info = f"第{pr['row']}行: {pr['name']}"
                for attr, check in pr["attr_checks"].items():
                    info += f" [{attr}:{check['actual']}]"
                matched_info.append(info)
            return CheckResult(
                rule_id=rule.id,
                rule_name=rule.name,
                status=CheckStatus.PASS,
                message=f"找到{len(products)}个【{target_product}】，属性检查全部通过",
                matched_value="; ".join(matched_info),
                details={"products": check_results}
            )
        else:
            # 找出未通过的项
            failed_items = []
            for pr in check_results:
                failed_attrs = [attr for attr, check in pr["attr_checks"].items() if not check["passed"]]
                if failed_attrs:
                    failed_items.append(f"第{pr['row']}行【{pr['name']}】: {','.join(failed_attrs)}未确认")

            return CheckResult(
                rule_id=rule.id,
                rule_name=rule.name,
                status=CheckStatus.WARN,
                message=f"找到{len(products)}个【{target_product}】，部分属性需确认",
                matched_value="; ".join(failed_items[:3]),
                details={"products": check_results, "issues": failed_items}
            )

    def _check_existence(self, rule: CheckRule, bom: BOMProcessor) -> CheckResult:
        """存在性检查 - 检查某类产品是否存在"""
        config = rule.config
        target_product = config.get("target_product")
        target_keywords = config.get("target_keywords", [])

        if not target_keywords:
            return CheckResult(
                rule_id=rule.id,
                rule_name=rule.name,
                status=CheckStatus.WARN,
                message="未识别出检查目标，请人工确认"
            )

        products = bom.find_products(target_keywords)
        if products:
            names = [p["name"] for p in products[:5]]
            return CheckResult(
                rule_id=rule.id,
                rule_name=rule.name,
                status=CheckStatus.PASS,
                message=f"找到{len(products)}个【{target_product or '目标产品'}】",
                matched_value=", ".join(names),
                details={"found_count": len(products), "products": products}
            )
        else:
            return CheckResult(
                rule_id=rule.id,
                rule_name=rule.name,
                status=CheckStatus.WARN,
                message=f"未找到【{target_product or '目标产品'}】，请确认是否需要",
                details={"searched_keywords": target_keywords}
            )

    def _check_value_range(self, rule: CheckRule, bom: BOMProcessor) -> CheckResult:
        """数值范围检查"""
        config = rule.config
        check_values = config.get("check_values", {})

        # 提取电压/电流等级要求
        for attr_name, expected in check_values.items():
            if attr_name in ["电压等级", "电流等级", "分断能力"]:
                # 在BOM中搜索这些值
                found = []
                for val in expected:
                    results = bom.search_value(val)
                    if results:
                        found.append(val)

                if found:
                    return CheckResult(
                        rule_id=rule.id,
                        rule_name=rule.name,
                        status=CheckStatus.PASS,
                        message=f"找到匹配的{attr_name}: {', '.join(found)}",
                        matched_value=", ".join(found)
                    )

        return CheckResult(
            rule_id=rule.id,
            rule_name=rule.name,
            status=CheckStatus.WARN,
            message="未找到匹配的数值，请人工确认"
        )

    def _check_completeness(self, rule: CheckRule, bom: BOMProcessor) -> CheckResult:
        """完整性检查"""
        return CheckResult(
            rule_id=rule.id,
            rule_name=rule.name,
            status=CheckStatus.WARN,
            message="完整性检查需人工确认"
        )

    def _check_relationship(self, rule: CheckRule, bom: BOMProcessor) -> CheckResult:
        """关联检查"""
        if bom.raw_df is None:
            return CheckResult(
                rule_id=rule.id,
                rule_name=rule.name,
                status=CheckStatus.SKIP,
                message="无BOM数据"
            )

        # 检查数量×单价=总价
        qty_col = price_col = total_col = None
        for col in bom.raw_df.columns:
            col_str = str(col)
            if "数量" in col_str:
                qty_col = col
            elif "单价" in col_str:
                price_col = col
            elif "总价" in col_str or "金额" in col_str:
                total_col = col

        if not all([qty_col, price_col, total_col]):
            return CheckResult(
                rule_id=rule.id,
                rule_name=rule.name,
                status=CheckStatus.SKIP,
                message="未找到数量/单价/总价列"
            )

        errors = []
        for idx, row in bom.raw_df.iterrows():
            try:
                # 处理数值转换，避免NaN和无穷大
                qty_val = row[qty_col] if pd.notna(row[qty_col]) else 0
                price_val = row[price_col] if pd.notna(row[price_col]) else 0
                total_val = row[total_col] if pd.notna(row[total_col]) else 0
                
                # 转换为浮点数并检查是否有效
                try:
                    qty = float(qty_val)
                    if math.isnan(qty) or math.isinf(qty):
                        qty = 0
                except (ValueError, TypeError):
                    qty = 0
                    
                try:
                    price = float(price_val)
                    if math.isnan(price) or math.isinf(price):
                        price = 0
                except (ValueError, TypeError):
                    price = 0
                    
                try:
                    total = float(total_val)
                    if math.isnan(total) or math.isinf(total):
                        total = 0
                except (ValueError, TypeError):
                    total = 0

                expected = qty * price
                if abs(expected - total) > 0.01: # 允许小误差
                    errors.append((idx + 1, f"期望{expected:.2f}, 实际{total:.2f}"))

            except Exception as e:
                logger.warning(f"处理第{idx + 1}行数值时出错: {e}")
                continue

        if errors:
            return CheckResult(
                rule_id=rule.id,
                rule_name=rule.name,
                status=CheckStatus.FAIL,
                message=f"发现{len(errors)}行计算错误",
                details={"errors": errors[:10]}
            )
        else:
            return CheckResult(
                rule_id=rule.id,
                rule_name=rule.name,
                status=CheckStatus.PASS,
                message="价格计算正确"
            )

    def _check_manual(self, rule: CheckRule, bom: BOMProcessor) -> CheckResult:
        """需人工确认的检查"""
        return CheckResult(
            rule_id=rule.id,
            rule_name=rule.name,
            status=CheckStatus.WARN,
            message="此项需人工确认",
            details={"reason": "无法自动识别检查规则", "content": rule.content}
        )

class ReportGenerator:
    """检点报告生成器"""

    def __init__(self):
        self.header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        self.header_font = Font(bold=True, color="FFFFFF")
        self.pass_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        self.fail_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        self.warn_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        self.thin_border = Border(
            left=Side(style='thin'),
            right=Side(style='thin'),
            top=Side(style='thin'),
            bottom=Side(style='thin')
        )

    def generate_report(self, rules: List[CheckRule], results: List[CheckResult], metadata: Dict = None) -> io.BytesIO:
        wb = Workbook()
        ws_summary = wb.active
        ws_summary.title = "检点汇总"
        self._write_summary_sheet(ws_summary, rules, results, metadata)

        ws_detail = wb.create_sheet("检点明细")
        self._write_detail_sheet(ws_detail, rules, results)

        ws_issues = wb.create_sheet("问题清单")
        self._write_issues_sheet(ws_issues, rules, results)

        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        return output

    def _write_summary_sheet(self, ws, rules: List[CheckRule], results: List[CheckResult], metadata: Dict = None):
        ws.merge_cells('A1:F1')
        ws['A1'] = "自动检点报告"
        ws['A1'].font = Font(bold=True, size=16)
        ws['A1'].alignment = Alignment(horizontal='center')

        total = len(results)
        passed = sum(1 for r in results if r.status == CheckStatus.PASS)
        failed = sum(1 for r in results if r.status == CheckStatus.FAIL)
        warned = sum(1 for r in results if r.status == CheckStatus.WARN)
        skipped = sum(1 for r in results if r.status == CheckStatus.SKIP)

        ws['A3'] = "检点项总数:"
        ws['B3'] = total
        ws['A4'] = "通过:"
        ws['B4'] = passed
        ws['B4'].fill = self.pass_fill
        ws['A5'] = "失败:"
        ws['B5'] = failed
        ws['B5'].fill = self.fail_fill
        ws['A6'] = "警告:"
        ws['B6'] = warned
        ws['B6'].fill = self.warn_fill
        ws['A7'] = "跳过:"
        ws['B7'] = skipped

        ws['D3'] = "通过率:"
        ws['E3'] = f"{passed/total*100:.1f}%" if total > 0 else "0%"

        if metadata:
            ws['A9'] = "项目名称:"
            ws['B9'] = metadata.get("project_name", "")

        ws.column_dimensions['A'].width = 15
        ws.column_dimensions['B'].width = 15
        ws.column_dimensions['D'].width = 12
        ws.column_dimensions['E'].width = 12

    def _write_detail_sheet(self, ws, rules: List[CheckRule], results: List[CheckResult]):
        headers = ["序号", "检点项", "检查内容", "状态", "结果说明", "匹配值"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.border = self.thin_border
            cell.alignment = Alignment(horizontal='center')

        for row_idx, (rule, result) in enumerate(zip(rules, results), 2):
            ws.cell(row=row_idx, column=1, value=row_idx - 1).border = self.thin_border
            ws.cell(row=row_idx, column=2, value=rule.name).border = self.thin_border
            ws.cell(row=row_idx, column=3, value=rule.content).border = self.thin_border

            status_cell = ws.cell(row=row_idx, column=4)
            status_cell.border = self.thin_border
            if result.status == CheckStatus.PASS:
                status_cell.value = "✓ 通过"
                status_cell.fill = self.pass_fill
            elif result.status == CheckStatus.FAIL:
                status_cell.value = "✗ 失败"
                status_cell.fill = self.fail_fill
            elif result.status == CheckStatus.WARN:
                status_cell.value = "⚠ 警告"
                status_cell.fill = self.warn_fill
            else:
                status_cell.value = "- 跳过"

            ws.cell(row=row_idx, column=5, value=result.message).border = self.thin_border
            ws.cell(row=row_idx, column=6, value=result.matched_value).border = self.thin_border

        ws.column_dimensions['A'].width = 8
        ws.column_dimensions['B'].width = 25
        ws.column_dimensions['C'].width = 40
        ws.column_dimensions['D'].width = 12
        ws.column_dimensions['E'].width = 30
        ws.column_dimensions['F'].width = 40

    def _write_issues_sheet(self, ws, rules: List[CheckRule], results: List[CheckResult]):
        headers = ["序号", "检点项", "问题类型", "问题说明", "建议操作"]
        for col, header in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=header)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.border = self.thin_border

        row_idx = 2
        for rule, result in zip(rules, results):
            if result.status not in [CheckStatus.FAIL, CheckStatus.WARN]:
                continue

            ws.cell(row=row_idx, column=1, value=row_idx - 1).border = self.thin_border
            ws.cell(row=row_idx, column=2, value=rule.name).border = self.thin_border

            type_cell = ws.cell(row=row_idx, column=3)
            type_cell.border = self.thin_border
            if result.status == CheckStatus.FAIL:
                type_cell.value = "失败"
                type_cell.fill = self.fail_fill
            else:
                type_cell.value = "警告"
                type_cell.fill = self.warn_fill

            ws.cell(row=row_idx, column=4, value=result.message).border = self.thin_border

            if result.status == CheckStatus.FAIL:
                suggestion = "请核实BOM数据并修正"
            else:
                suggestion = "请人工确认检查结果"
            ws.cell(row=row_idx, column=5, value=suggestion).border = self.thin_border

            row_idx += 1

        if row_idx == 2: # 如果没有问题
            ws.merge_cells('A2:E2')
            ws['A2'] = "恭喜！未发现问题"
            ws['A2'].fill = self.pass_fill
            ws['A2'].alignment = Alignment(horizontal='center')

        ws.column_dimensions['A'].width = 8
        ws.column_dimensions['B'].width = 25
        ws.column_dimensions['C'].width = 12
        ws.column_dimensions['D'].width = 35
        ws.column_dimensions['E'].width = 25


def auto_checklist(checklist_data: io.BytesIO, bom_data: io.BytesIO, 
                   checklist_sheet: str = None, bom_sheet: str = None,
                   use_llm: bool = False, llm_api_key: str = None) -> Tuple[io.BytesIO, Dict]:
    """
    自动检点主函数
    Args:
        checklist_data: 检点表Excel文件
        bom_data: BOM表Excel文件
        checklist_sheet: 检点表工作表名
        bom_sheet: BOM表工作表名
        use_llm: 是否使用LLM增强
        llm_api_key: 通义千问API Key（也可通过环境变量DASHSCOPE_API_KEY设置）
    Returns:
        (报告Excel, 结果摘要)
    """
    import os
    
    # 初始化LLM提供者（如果启用）
    llm_provider = None
    if use_llm:
        try:
            from backend.utils.llm_provider import get_llm_provider
            api_key = llm_api_key or os.environ.get("DASHSCOPE_API_KEY", "")
            if api_key:
                llm_provider = get_llm_provider("qwen", api_key=api_key, model="qwen-turbo")
                logger.info("[LLM] 已启用通义千问增强模式")
            else:
                logger.warning("[LLM] 未配置API Key，回退到本地规则模式")
                use_llm = False
        except Exception as e:
            logger.warning(f"[LLM] 初始化失败: {e}，回退到本地规则模式")
            use_llm = False
    
    # 1. 解析检点表（支持LLM批量解析）
    parser = ChecklistParser(use_llm=use_llm, llm_provider=llm_provider)
    rules, metadata = parser.parse_checklist(checklist_data, checklist_sheet)

    # 2. 加载BOM数据
    bom = BOMProcessor()
    bom_info = bom.load_bom(bom_data, bom_sheet)

    # 3. 执行检点
    engine = RuleEngine()
    results = engine.execute_all(rules, bom)

    # 4. 生成报告
    reporter = ReportGenerator()
    report = reporter.generate_report(rules, results, metadata)

    # 5. 汇总结果
    summary = {
        "total": len(results),
        "passed": sum(1 for r in results if r.status == CheckStatus.PASS),
        "failed": sum(1 for r in results if r.status == CheckStatus.FAIL),
        "warned": sum(1 for r in results if r.status == CheckStatus.WARN),
        "skipped": sum(1 for r in results if r.status == CheckStatus.SKIP),
        "rules": [r.to_dict() for r in rules],
        "results": [r.to_dict() for r in results],
        "metadata": metadata,
        "bom_info": bom_info,
        "llm_enabled": use_llm
    }

    return report, summary