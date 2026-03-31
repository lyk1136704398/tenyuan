"""
报价BOM校验引擎
按柜子拆分BOM → 调用元件API解析参数 → 逐柜执行校验规则 → 生成报告
"""
import pandas as pd
import re
import io
import json
import os
import math
import logging
from typing import List, Dict, Any, Optional, Tuple
from dataclasses import dataclass, field
from enum import Enum
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

logger = logging.getLogger("uvicorn.error")

# ============================================
# 数据结构定义
# ============================================

class Severity(str, Enum):
    ERROR = "error"
    WARNING = "warning"
    INFO = "info"

class ValidationStatus(str, Enum):
    PASS = "pass"
    FAIL = "fail"
    WARN = "warn"
    SKIP = "skip"


@dataclass
class BOMItem:
    """BOM中的单个元件"""
    row_num: int                     # Excel中的行号
    name: str                        # 元件名称
    model: str                       # 型号规格
    manufacturer: str = ""           # 厂家
    unit: str = ""                   # 单位
    quantity: float = 0              # 数量
    remark: str = ""                 # 备注
    full_text: str = ""              # 整行文本
    api_params: Dict[str, Any] = field(default_factory=dict)  # API解析的参数
    raw_data: Dict[str, Any] = field(default_factory=dict)    # 原始行数据
    
    def to_dict(self):
        # 品牌来源优先级: Excel填写 > API识别
        api_brand = self.api_params.get("factory", "") if self.api_params else ""
        display_brand = self.manufacturer or api_brand
        return {
            "row_num": self.row_num,
            "name": self.name,
            "model": self.model,
            "manufacturer": self.manufacturer,
            "unit": self.unit,
            "quantity": self.quantity,
            "remark": self.remark,
            "api_params": self.api_params,
            "api_type": self.api_params.get("type", ""),
            "brand": display_brand,
            "api_brand": api_brand,
        }


@dataclass
class Cabinet:
    """一个柜子的完整信息"""
    cabinet_id: str                 # 柜号
    cabinet_name: str               # 柜子名称
    cabinet_model: str = ""         # 柜子型号
    cabinet_type: str = ""          # 柜子类别（高压柜、低压抽屉柜等）
    sheet_name: str = ""            # 所属工作表
    header_row: int = 0             # BOM表头行号
    items: List[BOMItem] = field(default_factory=list)  # BOM元件列表
    raw_info: Dict[str, Any] = field(default_factory=dict)  # 原始柜信息
    
    def to_dict(self):
        return {
            "cabinet_id": self.cabinet_id,
            "cabinet_name": self.cabinet_name,
            "cabinet_model": self.cabinet_model,
            "cabinet_type": self.cabinet_type,
            "sheet_name": self.sheet_name,
            "item_count": len(self.items),
            "items": [item.to_dict() for item in self.items],
        }
    
    def find_items(self, keywords: List[str], exclude_keywords: List[str] = None, 
                    api_types: List[str] = None) -> List[BOMItem]:
        """在柜子BOM中查找匹配的元件
        
        Args:
            keywords: 匹配关键词列表
            exclude_keywords: 排除关键词列表
            api_types: API识别类型列表，如 ["电流互感器", "避雷器"]
        """
        results = []
        for item in self.items:
            search_text = f"{item.name} {item.model} {item.remark} {item.full_text}".upper()
            # API返回的type也参与匹配
            api_type = item.api_params.get("type", "").upper()
            
            matched = False
            for kw in keywords:
                if kw.upper() in search_text or kw.upper() in api_type:
                    matched = True
                    break
            
            if matched and exclude_keywords:
                for ekw in exclude_keywords:
                    if ekw.upper() in search_text or ekw.upper() in api_type:
                        matched = False
                        break
            
            # 额外检查api_types（如果指定，必须API类型匹配）
            if not matched and api_types and not keywords:
                # 只通过api_types匹配（无关键词时）
                for at in api_types:
                    if at.upper() in api_type or at.upper() == api_type:
                        matched = True
                        break
            elif matched and api_types:
                # 如果同时有keywords和api_types，keywords匹配即可（增强模式）
                pass
            elif not matched and api_types:
                # keywords没匹配到，但api_types匹配了
                for at in api_types:
                    if at.upper() in api_type or at.upper() == api_type:
                        matched = True
                        break
            
            if matched:
                results.append(item)
        return results
    
    def get_total_quantity(self, keywords: List[str], exclude_keywords: List[str] = None,
                          api_types: List[str] = None) -> Tuple[int, List[BOMItem]]:
        """获取匹配元件的总数量"""
        items = self.find_items(keywords, exclude_keywords, api_types)
        total = sum(item.quantity for item in items)
        return int(total), items
    
    def detect_category(self, categories: List[Dict] = None) -> str:
        """自动检测柜子分类（HV高压/LV低压）
        
        Args:
            categories: 规则分类定义列表
            
        Returns:
            分类ID，如 "HV" 或 "LV"，未识别返回 "UNKNOWN"
        """
        if not categories:
            return "UNKNOWN"
        
        cabinet_text = f"{self.cabinet_name} {self.cabinet_model} {self.cabinet_type}".upper()
        
        # 也检查BOM中是否有柜型特征元件
        bom_text = " ".join(f"{item.name} {item.model}" for item in self.items[:10]).upper()
        full_text = f"{cabinet_text} {bom_text}"
        
        for cat in categories:
            match_kws = cat.get("cabinet_match_keywords", [])
            for kw in match_kws:
                if kw.upper() in full_text:
                    return cat["id"]
        
        # 如果有真空断路器类元件，判定为高压
        hv_indicators = ["真空断路器", "VCB", "VS1", "ZN63", "ZN73", "ZN85"]
        for kw in hv_indicators:
            if kw.upper() in full_text:
                return "HV"
        
        # 默认低压
        return "LV"


@dataclass 
class ValidationResult:
    """单条校验结果"""
    rule_id: str
    rule_name: str
    cabinet_id: str
    cabinet_name: str
    status: ValidationStatus
    message: str
    severity: str = "error"
    details: Dict[str, Any] = field(default_factory=dict)
    item_name: str = ""  # 关联的BOM元件名（元件级别结果填写，柜级结果留空）
    
    def to_dict(self):
        return {
            "rule_id": self.rule_id,
            "rule_name": self.rule_name,
            "cabinet_id": self.cabinet_id,
            "cabinet_name": self.cabinet_name,
            "status": self.status.value,
            "message": self.message,
            "severity": self.severity,
            "details": self.details,
            "item_name": self.item_name,
        }


# ============================================
# 报价Excel解析器 - 按柜拆分BOM
# ============================================

class QuotationParser:
    """报价文件解析器 - 将报价Excel拆分为柜子列表"""
    
    # 柜信息行特征关键词
    CABINET_INFO_KEYWORDS = ["柜号:", "型号:", "名称:", "类别:"]
    # BOM表头特征关键词
    BOM_HEADER_KEYWORDS = ["序号", "元件名称", "型号规格", "数量", "单价"]
    # 汇总行特征（BOM结束标志）
    SUMMARY_KEYWORDS = ["元件小计", "加工费", "外壳", "合计", "税金", "单台合计", "总计"]
    # 非BOM元件关键词（不参与校验的行类型）
    SKIP_KEYWORDS = ["辅助材料", "辅材", "综合费", "小计", "加工费", "外壳", "税金", "包装费", "运输费"]
    
    def parse_quotation(self, excel_data: io.BytesIO, sheet_names: List[str] = None) -> List[Cabinet]:
        """
        解析报价Excel文件，返回柜子列表
        
        Args:
            excel_data: Excel文件数据
            sheet_names: 要解析的工作表列表，None表示解析所有
            
        Returns:
            Cabinet列表
        """
        excel_data.seek(0)
        import openpyxl
        wb = openpyxl.load_workbook(excel_data, data_only=True)
        
        all_cabinets = []
        target_sheets = sheet_names if sheet_names else wb.sheetnames
        
        for sn in target_sheets:
            if sn not in wb.sheetnames:
                continue
            ws = wb[sn]
            # 跳过项目信息等非BOM工作表
            if ws.max_row < 10:
                continue
            
            cabinets = self._parse_sheet(ws, sn)
            all_cabinets.extend(cabinets)
        
        return all_cabinets
    
    def _parse_sheet(self, ws, sheet_name: str) -> List[Cabinet]:
        """解析单个工作表中的所有柜子"""
        cabinets = []
        max_row = ws.max_row
        max_col = ws.max_column
        
        # 先找到所有柜信息行和BOM表头行的位置
        cabinet_sections = []
        current_cabinet_info = None
        
        row = 1
        while row <= max_row:
            row_data = self._get_row_data(ws, row, max_col)
            row_text = " ".join(str(v) for v in row_data.values() if v)
            
            # 检测柜信息行（包含 "柜号:" 等关键词）
            if self._is_cabinet_info_row(row_text):
                current_cabinet_info = {
                    "row": row,
                    "data": row_data,
                    "text": row_text
                }
            
            # 检测BOM表头行
            elif self._is_bom_header_row(row_text) and current_cabinet_info:
                cabinet_sections.append({
                    "info": current_cabinet_info,
                    "header_row": row,
                    "header_data": row_data,
                })
                current_cabinet_info = None
            
            row += 1
        
        # 解析每个柜子段落
        for i, section in enumerate(cabinet_sections):
            # 确定BOM数据的结束行
            bom_end_row = max_row
            if i + 1 < len(cabinet_sections):
                # 下一个柜信息行之前
                bom_end_row = cabinet_sections[i + 1]["info"]["row"] - 1
            
            cabinet = self._parse_cabinet_section(
                ws, section, bom_end_row, max_col, sheet_name
            )
            if cabinet and len(cabinet.items) > 0:
                cabinets.append(cabinet)
        
        # 如果没有找到按柜子分段的结构，尝试按总表解析
        if not cabinets:
            cabinets = self._parse_summary_sheet(ws, sheet_name, max_col)
        
        return cabinets
    
    def _parse_summary_sheet(self, ws, sheet_name: str, max_col: int) -> List[Cabinet]:
        """解析总表（只有汇总行没有明细BOM的工作表）"""
        # 查找总表的表头
        header_row = None
        for row in range(1, min(10, ws.max_row + 1)):
            row_data = self._get_row_data(ws, row, max_col)
            row_text = " ".join(str(v) for v in row_data.values() if v)
            if "序号" in row_text and ("柜号" in row_text or "箱柜名称" in row_text):
                header_row = row
                break
        
        if not header_row:
            return []
        
        # 读取总表的每一行作为一个"柜子"概要
        cabinets = []
        header_data = self._get_row_data(ws, header_row, max_col)
        
        # 找到各列索引
        col_map = {}
        for col, val in header_data.items():
            if val:
                val_str = str(val).strip()
                if "柜号" in val_str:
                    col_map["cabinet_id"] = col
                elif "箱柜名称" in val_str or "名称" in val_str:
                    col_map["cabinet_name"] = col
                elif "箱柜型号" in val_str or "型号" in val_str:
                    col_map["cabinet_model"] = col
                elif "类别" in val_str:
                    col_map["cabinet_type"] = col
        
        return cabinets  # 总表不包含BOM明细，返回空
    
    def _parse_cabinet_section(self, ws, section: Dict, end_row: int, max_col: int, sheet_name: str) -> Optional[Cabinet]:
        """解析一个柜子段落"""
        info = section["info"]
        header_row = section["header_row"]
        header_data = section["header_data"]
        
        # 解析柜信息
        cabinet_info = self._extract_cabinet_info(info["text"], info["data"])
        
        # 映射BOM列
        col_map = self._map_bom_columns(header_data)
        
        # 读取BOM行
        items = []
        for row in range(header_row + 1, end_row + 1):
            row_data = self._get_row_data(ws, row, max_col)
            row_text = " ".join(str(v) for v in row_data.values() if v).strip()
            
            if not row_text:
                continue
            
            # 检测BOM结束（汇总行）
            is_summary = any(kw in row_text for kw in self.SUMMARY_KEYWORDS)
            if is_summary:
                # 遇到"报价人"等表尾信息就完全结束
                if "报价人" in row_text:
                    break
                continue
            
            # 检查是否为另一个柜信息行开始
            if self._is_cabinet_info_row(row_text):
                break
            
            # 提取BOM元件
            item = self._extract_bom_item(row, row_data, col_map, row_text)
            if item and item.name and not self._is_skip_item(item):
                items.append(item)
        
        cabinet = Cabinet(
            cabinet_id=cabinet_info.get("id", ""),
            cabinet_name=cabinet_info.get("name", ""),
            cabinet_model=cabinet_info.get("model", ""),
            cabinet_type=cabinet_info.get("type", ""),
            sheet_name=sheet_name,
            header_row=header_row,
            items=items,
            raw_info=cabinet_info
        )
        
        return cabinet
    
    def _get_row_data(self, ws, row: int, max_col: int) -> Dict[int, Any]:
        """获取一行数据"""
        data = {}
        for col in range(1, max_col + 1):
            val = ws.cell(row, col).value
            if val is not None and str(val).strip():
                data[col] = val
        return data
    
    def _is_cabinet_info_row(self, row_text: str) -> bool:
        """判断是否为柜信息行"""
        matches = sum(1 for kw in self.CABINET_INFO_KEYWORDS if kw in row_text)
        return matches >= 2
    
    def _is_bom_header_row(self, row_text: str) -> bool:
        """判断是否为BOM表头行"""
        matches = sum(1 for kw in self.BOM_HEADER_KEYWORDS if kw in row_text)
        return matches >= 3
    
    def _extract_cabinet_info(self, text: str, data: Dict) -> Dict[str, str]:
        """从柜信息行提取柜号、名称、型号等"""
        info = {"id": "", "name": "", "model": "", "type": ""}
        
        values = list(data.values())
        keys_and_values = list(data.items())
        
        for i, (col, val) in enumerate(keys_and_values):
            val_str = str(val).strip()
            if val_str == "柜号:" or val_str == "柜号：":
                # 下一个单元格就是柜号值
                if i + 1 < len(keys_and_values):
                    info["id"] = str(keys_and_values[i + 1][1]).strip()
            elif val_str == "名称:" or val_str == "名称：":
                if i + 1 < len(keys_and_values):
                    info["name"] = str(keys_and_values[i + 1][1]).strip()
            elif val_str == "型号:" or val_str == "型号：":
                if i + 1 < len(keys_and_values):
                    info["model"] = str(keys_and_values[i + 1][1]).strip()
            elif val_str == "类别:" or val_str == "类别：":
                if i + 1 < len(keys_and_values):
                    info["type"] = str(keys_and_values[i + 1][1]).strip()
        
        # 补充：交替匹配柜号和名称中的冒号分隔
        if not info["id"]:
            m = re.search(r'柜号[:：]\s*(.+?)(?:\s|$)', text)
            if m:
                info["id"] = m.group(1).strip()
        if not info["name"]:
            m = re.search(r'名称[:：]\s*(.+?)(?:\s|$)', text)
            if m:
                info["name"] = m.group(1).strip()
        if not info["model"]:
            m = re.search(r'型号[:：]\s*(.+?)(?:\s|$)', text)
            if m:
                info["model"] = m.group(1).strip()
        
        return info
    
    def _map_bom_columns(self, header_data: Dict[int, Any]) -> Dict[str, int]:
        """映射BOM表头列"""
        col_map = {}
        name_kws = ["元件名称", "产品名称", "名称", "物料名称"]
        model_kws = ["型号规格", "规格型号", "型号", "规格"]
        factory_kws = ["生产厂家", "厂家", "品牌"]
        unit_kws = ["单位"]
        qty_kws = ["数量"]
        remark_kws = ["备注", "说明"]
        
        for col, val in header_data.items():
            val_str = str(val).strip().replace(" ", "")
            if not col_map.get("name") and any(kw in val_str for kw in name_kws):
                col_map["name"] = col
            elif not col_map.get("model") and any(kw in val_str for kw in model_kws):
                col_map["model"] = col
            elif not col_map.get("factory") and any(kw in val_str for kw in factory_kws):
                col_map["factory"] = col
            elif not col_map.get("unit") and any(kw in val_str for kw in unit_kws):
                col_map["unit"] = col
            elif not col_map.get("quantity") and any(kw in val_str for kw in qty_kws):
                col_map["quantity"] = col
            elif not col_map.get("remark") and any(kw in val_str for kw in remark_kws):
                col_map["remark"] = col
        
        return col_map
    
    def _extract_bom_item(self, row: int, data: Dict[int, Any], col_map: Dict[str, int], full_text: str) -> Optional[BOMItem]:
        """提取BOM元件"""
        name = ""
        model = ""
        factory = ""
        unit = ""
        quantity = 0
        remark = ""
        
        if "name" in col_map and col_map["name"] in data:
            name = str(data[col_map["name"]]).strip()
        if "model" in col_map and col_map["model"] in data:
            model = str(data[col_map["model"]]).strip()
        if "factory" in col_map and col_map["factory"] in data:
            factory = str(data[col_map["factory"]]).strip()
        if "unit" in col_map and col_map["unit"] in data:
            unit = str(data[col_map["unit"]]).strip()
        if "quantity" in col_map and col_map["quantity"] in data:
            try:
                qty_val = data[col_map["quantity"]]
                quantity = float(qty_val) if qty_val and not (isinstance(qty_val, float) and math.isnan(qty_val)) else 0
            except (ValueError, TypeError):
                quantity = 0
        if "remark" in col_map and col_map["remark"] in data:
            remark = str(data[col_map["remark"]]).strip()
        
        if not name:
            return None
        
        return BOMItem(
            row_num=row,
            name=name,
            model=model,
            manufacturer=factory,
            unit=unit,
            quantity=quantity,
            remark=remark,
            full_text=full_text,
            raw_data={str(k): str(v) for k, v in data.items()}
        )
    
    def _is_skip_item(self, item: BOMItem) -> bool:
        """判断是否为应跳过的项目"""
        name = item.name
        for kw in self.SKIP_KEYWORDS:
            if kw in name:
                return True
        return False


# ============================================
# 校验规则执行引擎
# ============================================

class ValidationEngine:
    """校验规则执行引擎 - 支持三层规则体系"""
    
    def __init__(self, rules_config: Dict = None):
        """
        Args:
            rules_config: 校验规则配置字典
        """
        if rules_config is None:
            rules_config = self._load_default_rules()
        self.rules = rules_config.get("rules", [])
        self.categories = rules_config.get("rule_categories", [])
        self._llm_provider = None  # 延迟初始化
    
    @property
    def llm_provider(self):
        """延迟加载LLM Provider"""
        if self._llm_provider is None:
            try:
                from backend.utils.llm_provider import get_llm_provider
                from backend.config.config import get_llm_config
                
                llm_config = get_llm_config()
                provider_type = llm_config.pop("provider_type", "qwen")
                
                self._llm_provider = get_llm_provider(provider_type, **llm_config)
                logger.info(f"[ValidationEngine] LLM Provider已初始化: {type(self._llm_provider).__name__}, 模型: {llm_config.get('model', 'N/A')}")
            except Exception as e:
                logger.warning(f"[ValidationEngine] LLM Provider初始化失败: {e}")
        return self._llm_provider
    
    def _load_default_rules(self) -> Dict:
        """加载默认校验规则"""
        rules_path = os.path.join(
            os.path.dirname(__file__), '..', 'config', 'validation_rules.json'
        )
        try:
            with open(rules_path, 'r', encoding='utf-8') as f:
                return json.load(f)
        except Exception as e:
            logger.error(f"加载校验规则失败: {e}")
            return {"rules": [], "rule_categories": []}
    
    def _filter_rules_for_cabinet(self, cabinet: Cabinet, rules: List[Dict]) -> List[Dict]:
        """根据柜子分类筛选适用的规则"""
        if not self.categories:
            return rules  # 无分类定义，所有规则适用
        
        cabinet_cat = cabinet.detect_category(self.categories)
        logger.info(f"[ValidationEngine] 柜子 {cabinet.cabinet_id} 检测为: {cabinet_cat}")
        
        filtered = []
        for rule in rules:
            rule_cat = rule.get("category", "")
            if not rule_cat:
                # 无分类的规则对所有柜子适用
                filtered.append(rule)
            elif rule_cat.upper() == cabinet_cat.upper():
                filtered.append(rule)
            elif cabinet_cat == "UNKNOWN":
                # 未识别分类的柜子，应用所有规则
                filtered.append(rule)
        
        logger.info(f"[ValidationEngine] 柜子 {cabinet.cabinet_id} 适用规则: {len(filtered)}/{len(rules)}")
        return filtered
    
    def validate_cabinet(self, cabinet: Cabinet, rules: List[Dict] = None) -> List[ValidationResult]:
        """对单个柜子执行所有校验规则"""
        if rules is None:
            rules = self.rules
        
        # 按柜子分类筛选规则
        applicable_rules = self._filter_rules_for_cabinet(cabinet, rules)
        
        results = []
        for rule in applicable_rules:
            if not rule.get("enabled", True):
                continue
            
            rule_type = rule.get("type", "")
            handler = self._get_handler(rule_type)
            
            if handler:
                try:
                    result = handler(cabinet, rule)
                    # 注入层级信息
                    if result and isinstance(result, ValidationResult):
                        result.details["layer"] = rule.get("layer", 0)
                        result.details["layer_name"] = rule.get("layer_name", "")
                        result.details["category"] = rule.get("category", "")
                    results.append(result)
                except Exception as e:
                    logger.exception(f"规则 {rule.get('id')} 执行失败")
                    results.append(ValidationResult(
                        rule_id=rule.get("id", ""),
                        rule_name=rule.get("name", ""),
                        cabinet_id=cabinet.cabinet_id,
                        cabinet_name=cabinet.cabinet_name,
                        status=ValidationStatus.SKIP,
                        message=f"规则执行出错: {str(e)}",
                        severity=rule.get("severity", "error"),
                        details={"layer": rule.get("layer", 0)}
                    ))
            else:
                results.append(ValidationResult(
                    rule_id=rule.get("id", ""),
                    rule_name=rule.get("name", ""),
                    cabinet_id=cabinet.cabinet_id,
                    cabinet_name=cabinet.cabinet_name,
                    status=ValidationStatus.SKIP,
                    message=f"未知的规则类型: {rule_type}",
                    severity=rule.get("severity", "error"),
                    details={"layer": rule.get("layer", 0)}
                ))
        
        return results
    
    def validate_all(self, cabinets: List[Cabinet], rules: List[Dict] = None) -> List[ValidationResult]:
        """对所有柜子执行所有校验规则"""
        all_results = []
        for cabinet in cabinets:
            results = self.validate_cabinet(cabinet, rules)
            all_results.extend(results)
        return all_results
    
    def _get_handler(self, rule_type: str):
        """获取规则处理器"""
        handlers = {
            # Layer 1 基础规则
            "quantity_ratio": self._check_quantity_ratio,
            "accessory_check": self._check_accessory,
            "conditional_accessory": self._check_conditional_accessory,
            "existence_check": self._check_existence,
            # Layer 2 工程规则
            "param_comparison": self._check_param_comparison,
            "cross_item_param": self._check_cross_item_param,
            "spec_comparison": self._check_spec_comparison,  # 向后兼容
            # Layer 3 经验规则 (AI)
            "ai_inference": self._check_ai_inference,
            "ai_review": self._check_ai_review,
        }
        return handlers.get(rule_type)
    
    def validate_brand_price(self, cabinets: List[Cabinet], brand_price_spec: Dict,
                             use_llm_brand_match: bool = False) -> List[ValidationResult]:
        """
        对所有柜子执行品牌价格校验（归入L2工程规则）
        结合LLM提取的规则（品牌/型号/范围/选型）+ 元件API解析参数进行智能校验
        
        Args:
            cabinets: 柜子列表
            brand_price_spec: 品牌价格规格字典
            use_llm_brand_match: 是否使用LLM进行智能品牌匹配
            
        Returns:
            品牌价格校验结果列表
        """
        from backend.core.brand_price_parser import BrandPriceSpec, BrandPriceRule, BrandPriceValidator
        
        # 从字典重建 BrandPriceSpec 对象（含扩展字段）
        spec = BrandPriceSpec(
            main_brand=brand_price_spec.get("main_brand", ""),
            cabinet_type=brand_price_spec.get("cabinet_type", ""),
            raw_text=brand_price_spec.get("raw_text", ""),
        )
        for rd in brand_price_spec.get("rules", []):
            spec.rules.append(BrandPriceRule(
                component_category=rd.get("component_category", ""),
                brand=rd.get("brand", ""),
                price_mode=rd.get("price_mode", "none"),
                price_multiplier=rd.get("price_multiplier", 0),
                price_fixed=rd.get("price_fixed", 0),
                series=rd.get("series", ""),
                brand_note=rd.get("brand_note", ""),
                special_note=rd.get("special_note", ""),
                match_keywords=rd.get("match_keywords", []),
                raw_text=rd.get("raw_text", ""),
                # 扩展字段
                rule_type=rd.get("rule_type", "brand_price"),
                model_spec=rd.get("model_spec", ""),
                scope_action=rd.get("scope_action", ""),
                selection_basis=rd.get("selection_basis", ""),
                parameter_requirements=rd.get("parameter_requirements", {}),
            ))
        
        if not spec.rules:
            return []
        
        validator = BrandPriceValidator(spec, use_llm_brand_match=use_llm_brand_match)
        all_results = []
        
        for cabinet in cabinets:
            # === 原有品牌/系列/价格校验 ===
            bp_result = validator.validate_cabinet_items(cabinet.items)
            
            for check in bp_result.get("results", []):
                check_type = check.get("check_type", "")
                status_str = check.get("status", "info")
                
                if status_str == "pass":
                    status = ValidationStatus.PASS
                elif status_str == "fail":
                    status = ValidationStatus.FAIL
                elif status_str == "warn":
                    status = ValidationStatus.WARN
                elif status_str == "info":
                    # 价格信息类（询价/面价/折扣系数）- 归为警告，使其在BOM内联状态列中可见
                    status = ValidationStatus.WARN
                else:
                    status = ValidationStatus.SKIP
                
                # 生成规则名称
                check_type_labels = {
                    "brand": "品牌校验",
                    "series": "系列校验",
                    "price": "价格校验",
                    "model_spec": "型号规格校验",
                    "scope": "报价范围校验",
                    "selection": "选型依据校验",
                    "api_brand": "API品牌校验",
                }
                rule_name = check_type_labels.get(check_type, "品牌价格校验")
                rule_name = f"{rule_name} - {check.get('item_name', '')}"
                
                all_results.append(ValidationResult(
                    rule_id=f"BP-{check_type.upper()}",
                    rule_name=rule_name,
                    cabinet_id=cabinet.cabinet_id,
                    cabinet_name=cabinet.cabinet_name,
                    status=status,
                    message=check.get("message", ""),
                    severity="warning" if check_type in ("price", "scope", "selection") else "error",
                    item_name=check.get("item_name", "").strip(),  # strip确保与cab.items名称精确匹配
                    details={
                        "layer": 2,
                        "layer_name": "工程规则",
                        "category": cabinet.detect_category(self.categories) if self.categories else "",
                        "check_type": check_type,
                        "expected": check.get("expected", ""),
                        "actual": check.get("actual", ""),
                        "brand_note": check.get("brand_note", ""),
                        "match_confidence": check.get("match_confidence", ""),
                    }
                ))
            
            # === 增强校验：结合API解析参数 + LLM规则 ===
            enhanced_results = self._enhanced_llm_api_validation(cabinet, spec)
            all_results.extend(enhanced_results)
        
        return all_results
    
    def _enhanced_llm_api_validation(self, cabinet: Cabinet, spec) -> List[ValidationResult]:
        """
        增强校验：结合LLM规则的model_spec/scope/selection + 元件API解析结果
        
        - model_spec: LLM要求的型号 vs BOM实际型号 + API解析参数对比
        - scope: 报价范围校验（需要/不需要报价的元件是否出现在BOM中）
        - api_brand: 用API识别的品牌与LLM规则品牌交叉验证
        """
        results = []
        
        for rule in spec.rules:
            # 匹配柜子中的BOM元件
            matched_items = self._find_items_for_rule(cabinet, rule)
            
            # === 1. 型号规格校验（LLM model_spec vs BOM/API） ===
            if rule.model_spec and rule.rule_type in ("brand_price", "model_spec"):
                for item in matched_items:
                    result = self._check_model_spec_with_api(item, rule, cabinet)
                    if result:
                        results.append(result)
            
            # === 2. 报价范围校验（scope exclude: 不应出现在BOM中） ===
            if rule.rule_type == "scope" and rule.scope_action == "exclude":
                for item in matched_items:
                    results.append(ValidationResult(
                        rule_id="BP-SCOPE",
                        rule_name=f"报价范围校验 - {rule.component_category}",
                        cabinet_id=cabinet.cabinet_id,
                        cabinet_name=cabinet.cabinet_name,
                        status=ValidationStatus.WARN,
                        message=f"⚠ {item.name}({item.model})按答疑要求不需要报价",
                        severity="warning",
                        item_name=item.name,
                        details={"layer": 2, "layer_name": "工程规则",
                                 "check_type": "scope", "special_note": rule.special_note}
                    ))
            
            # === 3. API品牌交叉验证 ===
            if rule.brand and matched_items:
                for item in matched_items:
                    api_brand = item.api_params.get("factory", "") if item.api_params else ""
                    if api_brand and not item.manufacturer:
                        # BOM未填品牌但API识别出了品牌，用API品牌校验
                        result = self._check_api_brand_match(item, rule, api_brand, cabinet)
                        if result:
                            results.append(result)
        
        return results
    
    def _find_items_for_rule(self, cabinet: Cabinet, rule) -> List['BOMItem']:
        """根据LLM规则的match_keywords在柜子BOM中查找匹配元件"""
        if not rule.match_keywords:
            # 没有关键词时用component_category匹配
            keywords = [rule.component_category] if rule.component_category else []
        else:
            keywords = rule.match_keywords
        
        if not keywords:
            return []
        
        return cabinet.find_items(keywords)
    
    def _check_model_spec_with_api(self, item: 'BOMItem', rule, cabinet: Cabinet) -> Optional[ValidationResult]:
        """
        型号规格校验：LLM要求的model_spec vs BOM实际型号 + API解析参数验证
        """
        expected_model = rule.model_spec.strip()
        actual_model = item.model.strip()
        
        if not actual_model:
            return ValidationResult(
                rule_id="BP-MODEL_SPEC",
                rule_name=f"型号规格校验 - {item.name}",
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.WARN,
                message=f"⚠ {item.name}: 未填写型号，要求为「{expected_model}」",
                severity="warning",
                item_name=item.name,
                details={"layer": 2, "layer_name": "工程规则",
                         "check_type": "model_spec",
                         "expected": expected_model, "actual": ""}
            )
        
        # 检查型号是否包含匹配
        model_match = expected_model.upper() in actual_model.upper() or actual_model.upper() in expected_model.upper()
        
        # 如果型号不直接匹配，进一步用API参数检查关键电气参数
        param_match_detail = ""
        if not model_match and item.api_params and rule.parameter_requirements:
            param_checks = []
            for param_key, expected_val in rule.parameter_requirements.items():
                if not expected_val or expected_val == "其他":
                    continue
                # 获取API解析的实际参数
                actual_val = ""
                if param_key == "breaking_capacity":
                    actual_val = item.api_params.get("breaking_capacity", "")
                elif param_key == "poles":
                    actual_val = item.api_params.get("poles", "")
                elif param_key == "voltage":
                    actual_val = item.api_params.get("rated_voltage", "")
                elif param_key == "current":
                    actual_val = item.api_params.get("rated_current", "")
                else:
                    # 从properties中查找
                    actual_val = item.api_params.get("properties", {}).get(param_key, "")
                
                if actual_val:
                    param_checks.append(f"{param_key}: 要求{expected_val}/实际{actual_val}")
            
            if param_checks:
                param_match_detail = "参数对比: " + "; ".join(param_checks)
        
        if model_match:
            return ValidationResult(
                rule_id="BP-MODEL_SPEC",
                rule_name=f"型号规格校验 - {item.name}",
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.PASS,
                message=f"✓ {item.name}: 型号「{actual_model}」符合要求「{expected_model}」",
                severity="warning",
                item_name=item.name,
                details={"layer": 2, "layer_name": "工程规则",
                         "check_type": "model_spec",
                         "expected": expected_model, "actual": actual_model}
            )
        else:
            msg = f"⚠ {item.name}: 型号「{actual_model}」与要求「{expected_model}」不同，请确认"
            if param_match_detail:
                msg += f"（{param_match_detail}）"
            return ValidationResult(
                rule_id="BP-MODEL_SPEC",
                rule_name=f"型号规格校验 - {item.name}",
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.WARN,
                message=msg,
                severity="warning",
                item_name=item.name,
                details={"layer": 2, "layer_name": "工程规则",
                         "check_type": "model_spec",
                         "expected": expected_model, "actual": actual_model,
                         "param_detail": param_match_detail}
            )
    
    def _check_api_brand_match(self, item: 'BOMItem', rule, api_brand: str,
                               cabinet: Cabinet) -> Optional[ValidationResult]:
        """
        API品牌交叉验证：BOM未填品牌，但API识别出品牌后与LLM规则对比
        """
        from backend.core.brand_price_parser import BrandPriceValidator
        
        # 用BrandPriceValidator的智能匹配
        temp_validator = BrandPriceValidator(None, use_llm_brand_match=False)
        is_match, confidence, detail = temp_validator._smart_brand_match(api_brand, rule.brand)
        
        if is_match:
            return ValidationResult(
                rule_id="BP-API_BRAND",
                rule_name=f"API品牌校验 - {item.name}",
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.PASS,
                message=f"✓ {item.name}: BOM未填品牌，API识别品牌「{api_brand}」匹配要求「{rule.brand}」（{detail}）",
                severity="warning",
                item_name=item.name,
                details={"layer": 2, "layer_name": "工程规则",
                         "check_type": "api_brand",
                         "expected": rule.brand, "actual": api_brand,
                         "match_confidence": confidence}
            )
        else:
            return ValidationResult(
                rule_id="BP-API_BRAND",
                rule_name=f"API品牌校验 - {item.name}",
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.WARN,
                message=f"⚠ {item.name}: BOM未填品牌，API识别品牌「{api_brand}」与要求「{rule.brand}」不同",
                severity="warning",
                item_name=item.name,
                details={"layer": 2, "layer_name": "工程规则",
                         "check_type": "api_brand",
                         "expected": rule.brand, "actual": api_brand}
            )
    
    # ----- 规则处理器 -----
    
    def _check_quantity_ratio(self, cabinet: Cabinet, rule: Dict) -> ValidationResult:
        """
        数量比例检查
        如：断路器:互感器 = 1:3
        """
        source_cfg = rule.get("source", {})
        target_cfg = rule.get("target", {})
        ratio = rule.get("ratio", 3)
        tolerance = rule.get("tolerance", 0)
        
        source_kw = source_cfg.get("keywords", [])
        source_exclude = source_cfg.get("exclude_keywords", [])
        target_kw = target_cfg.get("keywords", [])
        target_exclude = target_cfg.get("exclude_keywords", [])
        target_api_types = target_cfg.get("api_types", [])
        
        source_qty, source_items = cabinet.get_total_quantity(source_kw, source_exclude)
        target_qty, target_items = cabinet.get_total_quantity(target_kw, target_exclude, target_api_types)
        
        # 如果源和目标都不存在，跳过
        if source_qty == 0 and target_qty == 0:
            return ValidationResult(
                rule_id=rule["id"],
                rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.SKIP,
                message=f"柜内未找到相关元件，跳过检查",
                severity=rule.get("severity", "error"),
                details={"source_keywords": source_kw, "target_keywords": target_kw}
            )
        
        expected_target = source_qty * ratio
        diff = abs(target_qty - expected_target)
        
        source_names = [f"{item.name}({item.model})" for item in source_items]
        target_names = [f"{item.name}({item.model})" for item in target_items]
        affected = list({item.name for item in source_items} | {item.name for item in target_items})
        
        if diff <= tolerance:
            return ValidationResult(
                rule_id=rule["id"],
                rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.PASS,
                message=f"✓ 数量匹配正确：源{source_qty}只 × {ratio} = 期望{expected_target}只，实际{target_qty}只",
                severity=rule.get("severity", "error"),
                details={
                    "source_count": source_qty, "target_count": target_qty,
                    "expected": expected_target, "ratio": ratio,
                    "source_items": source_names, "target_items": target_names,
                    "affected_item_names": affected,
                }
            )
        else:
            return ValidationResult(
                rule_id=rule["id"],
                rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.FAIL,
                message=f"✗ 数量不匹配：源{source_qty}只 × {ratio} = 期望{expected_target}只，实际{target_qty}只（差{diff}只）",
                severity=rule.get("severity", "error"),
                details={
                    "source_count": source_qty, "target_count": target_qty,
                    "expected": expected_target, "actual": target_qty,
                    "ratio": ratio, "difference": diff,
                    "source_items": source_names, "target_items": target_names,
                    "affected_item_names": affected,
                }
            )
    
    def _check_accessory(self, cabinet: Cabinet, rule: Dict) -> ValidationResult:
        """
        配件检查
        如：框架断路器需配3个指示灯和2个按钮
        """
        trigger_cfg = rule.get("trigger", {})
        trigger_kw = trigger_cfg.get("keywords", [])
        required = rule.get("required_accessories", [])
        
        trigger_qty, trigger_items = cabinet.get_total_quantity(trigger_kw)
        
        if trigger_qty == 0:
            return ValidationResult(
                rule_id=rule["id"],
                rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.SKIP,
                message=f"柜内未找到触发元件，跳过检查",
                severity=rule.get("severity", "error")
            )
        
        all_pass = True
        check_details = []
        
        for acc in required:
            acc_name = acc.get("name", "")
            acc_kw = acc.get("keywords", [])
            expected_qty = acc.get("quantity", 1)
            per_trigger = acc.get("per_trigger", False)
            match_mode = acc.get("match_mode", "default")
            
            if per_trigger:
                expected_total = trigger_qty * expected_qty
            else:
                expected_total = expected_qty
            
            actual_qty, actual_items = cabinet.get_total_quantity(acc_kw)
            
            # 特殊匹配模式：任意一组关键词匹配即可
            if match_mode == "any_group" and actual_qty == 0:
                alt_groups = acc.get("alternative_keywords_groups", [])
                for group in alt_groups:
                    alt_qty, alt_items = cabinet.get_total_quantity(group)
                    if alt_qty > 0:
                        actual_qty = alt_qty
                        actual_items = alt_items
                        break
            
            passed = actual_qty >= expected_total
            if not passed:
                all_pass = False
            
            check_details.append({
                "accessory": acc_name,
                "expected": expected_total,
                "actual": actual_qty,
                "passed": passed,
                "items": [f"{item.name}({item.model})" for item in actual_items]
            })
        
        trigger_names = [item.name for item in trigger_items]
        
        if all_pass:
            detail_str = "; ".join(
                f"{d['accessory']}:期望{d['expected']}实际{d['actual']}✓" for d in check_details
            )
            return ValidationResult(
                rule_id=rule["id"],
                rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.PASS,
                message=f"✓ 配件检查通过 [{detail_str}]",
                severity=rule.get("severity", "error"),
                details={"trigger_count": trigger_qty, "checks": check_details,
                         "affected_item_names": trigger_names}
            )
        else:
            failed = [d for d in check_details if not d["passed"]]
            detail_str = "; ".join(
                f"{d['accessory']}:期望{d['expected']}实际{d['actual']}✗" for d in failed
            )
            return ValidationResult(
                rule_id=rule["id"],
                rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.FAIL,
                message=f"✗ 配件缺失 [{detail_str}]",
                severity=rule.get("severity", "error"),
                details={"trigger_count": trigger_qty, "checks": check_details,
                         "affected_item_names": trigger_names}
            )
    
    def _check_conditional_accessory(self, cabinet: Cabinet, rule: Dict) -> ValidationResult:
        """
        条件关联检查
        如：固定分隔柜内塑壳断路器需配插入式套件
        """
        condition = rule.get("condition", {})
        cabinet_type_kw = condition.get("cabinet_type_keywords", [])
        
        # 检查柜子是否满足条件
        cabinet_info_text = f"{cabinet.cabinet_model} {cabinet.cabinet_type} {cabinet.cabinet_name}"
        condition_met = any(kw.upper() in cabinet_info_text.upper() for kw in cabinet_type_kw)
        
        if not condition_met:
            return ValidationResult(
                rule_id=rule["id"],
                rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.SKIP,
                message=f"柜型不符合条件（{cabinet.cabinet_model}），跳过",
                severity=rule.get("severity", "warning")
            )
        
        # 满足条件后，执行与 accessory_check 相同的逻辑
        return self._check_accessory(cabinet, rule)
    
    def _check_spec_comparison(self, cabinet: Cabinet, rule: Dict) -> ValidationResult:
        """
        规格参数对比检查
        如：铜排载流量 ≥ 框架断路器额定电流
        """
        source_cfg = rule.get("source", {})
        target_cfg = rule.get("target", {})
        
        source_kw = source_cfg.get("keywords", [])
        target_kw = target_cfg.get("keywords", [])
        
        source_items = cabinet.find_items(source_kw)
        target_items = cabinet.find_items(target_kw)
        
        if not source_items:
            return ValidationResult(
                rule_id=rule["id"],
                rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.SKIP,
                message=f"未找到源元件（断路器），跳过",
                severity=rule.get("severity", "error")
            )
        
        if not target_items:
            return ValidationResult(
                rule_id=rule["id"],
                rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.WARN,
                message=f"⚠ 未找到铜排，请确认BOM",
                severity=rule.get("severity", "error")
            )
        
        # 从API参数中提取断路器额定电流
        breaker_current = 0
        breaker_info = ""
        for item in source_items:
            params = item.api_params
            rated = params.get("rated_current", "")
            if rated:
                # 提取数值
                match = re.search(r'(\d+)', str(rated))
                if match:
                    current_val = int(match.group(1))
                    if current_val > breaker_current:
                        breaker_current = current_val
                        breaker_info = f"{item.name}({item.model}): {rated}"
        
        # 如果API没拿到，尝试从型号中提取
        if breaker_current == 0:
            for item in source_items:
                model_text = f"{item.model} {item.full_text}"
                # 常见框架断路器额定电流: MT32=3200A, MT25=2500A, MT20=2000A, MT16=1600A 等
                match = re.search(r'(\d{3,4})\s*[Aa]', model_text)
                if match:
                    breaker_current = int(match.group(1))
                    breaker_info = f"{item.name}({item.model})"
                    break
                # Masterpact MT系列型号解析 MT32=3200A
                mt_match = re.search(r'MT(\d{2})', item.model, re.IGNORECASE)
                if mt_match:
                    mt_num = int(mt_match.group(1))
                    breaker_current = mt_num * 100
                    breaker_info = f"{item.name}({item.model}): 推算{breaker_current}A"
                    break
        
        # 查找铜排载流量
        copper_capacity = 0
        copper_info = ""
        capacity_table = rule.get("copper_carrying_capacity_table", {}).get("specs", {})
        
        for item in target_items:
            copper_text = f"{item.name} {item.model} {item.full_text}"
            # 尝试匹配铜排规格（如 TMY 80×6）
            spec_match = re.search(r'(\d+)\s*[×xX*]\s*(\d+)(?:\s*[×xX*]\s*(\d+))?', copper_text)
            if spec_match:
                w = spec_match.group(1)
                h = spec_match.group(2)
                n = spec_match.group(3)  # 可能的每极排数
                
                if n:
                    spec_key = f"{w}×{h}*{n}"
                else:
                    spec_key = f"{w}×{h}"
                
                if spec_key in capacity_table:
                    copper_capacity = capacity_table[spec_key]
                    copper_info = f"{item.name}({spec_key}): {copper_capacity}A"
        
        # 如果无法确定任一方，给出警告
        if breaker_current == 0:
            return ValidationResult(
                rule_id=rule["id"],
                rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.WARN,
                message=f"⚠ 无法确定断路器额定电流，请人工确认。（{[f'{i.name}({i.model})' for i in source_items]}）",
                severity=rule.get("severity", "error"),
                details={"source_items": [i.to_dict() for i in source_items]}
            )
        
        if copper_capacity == 0:
            return ValidationResult(
                rule_id=rule["id"],
                rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.WARN,
                message=f"⚠ 无法确定铜排载流量，请人工确认。断路器额定电流: {breaker_current}A",
                severity=rule.get("severity", "error"),
                details={
                    "breaker_current": breaker_current,
                    "target_items": [i.to_dict() for i in target_items]
                }
            )
        
        # 比较
        if copper_capacity >= breaker_current:
            return ValidationResult(
                rule_id=rule["id"],
                rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.PASS,
                message=f"✓ 铜排载流量({copper_capacity}A) ≥ 断路器额定电流({breaker_current}A)",
                severity=rule.get("severity", "error"),
                details={
                    "breaker_current": breaker_current,
                    "copper_capacity": copper_capacity,
                    "breaker_info": breaker_info,
                    "copper_info": copper_info
                }
            )
        else:
            return ValidationResult(
                rule_id=rule["id"],
                rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id,
                cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.FAIL,
                message=f"✗ 铜排载流量({copper_capacity}A) < 断路器额定电流({breaker_current}A)，载流量不足！",
                severity=rule.get("severity", "error"),
                details={
                    "breaker_current": breaker_current,
                    "copper_capacity": copper_capacity,
                    "shortfall": breaker_current - copper_capacity,
                    "breaker_info": breaker_info,
                    "copper_info": copper_info
                }
            )
    
    # ===== Layer 1 新增：存在性检查 =====
    
    def _check_existence(self, cabinet: Cabinet, rule: Dict) -> ValidationResult:
        """
        存在性检查
        如：真空断路器应配置弹簧操作机构
        """
        trigger_cfg = rule.get("trigger", {})
        trigger_kw = trigger_cfg.get("keywords", [])
        check_kw = rule.get("check_keywords", [])
        check_desc = rule.get("check_description", "")
        
        trigger_qty, trigger_items = cabinet.get_total_quantity(trigger_kw)
        
        if trigger_qty == 0:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.SKIP,
                message=f"柜内未找到触发元件，跳过检查",
                severity=rule.get("severity", "info")
            )
        
        found_qty, found_items = cabinet.get_total_quantity(check_kw)
        
        # 也检查API参数中是否包含
        skip_if_api = rule.get("skip_if_api_has", "")
        if skip_if_api:
            for item in trigger_items:
                full_name = item.api_params.get("full_name", "")
                if skip_if_api in full_name:
                    return ValidationResult(
                        rule_id=rule["id"], rule_name=rule["name"],
                        cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                        status=ValidationStatus.PASS,
                        message=f"✓ {check_desc}（从API识别到包含在设备型号中）",
                        severity=rule.get("severity", "info")
                    )
        
        trigger_item_names = [item.name for item in trigger_items]
        
        if found_qty > 0:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.PASS,
                message=f"✓ {check_desc}（找到{found_qty}只）",
                severity=rule.get("severity", "info"),
                details={"found_items": [f"{i.name}({i.model})" for i in found_items],
                         "affected_item_names": trigger_item_names}
            )
        else:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.WARN,
                message=f"⚠ 未找到{check_desc}",
                severity=rule.get("severity", "info"),
                details={"affected_item_names": trigger_item_names}
            )
    
    # ===== Layer 2：参数比较 =====
    
    def _check_param_comparison(self, cabinet: Cabinet, rule: Dict) -> ValidationResult:
        """
        参数阈值比较检查
        如：断路器额定电压 ≥ 12kV
        """
        from backend.utils.element_api import ElementSemanticAPI
        
        source_cfg = rule.get("source", {})
        source_kw = source_cfg.get("keywords", [])
        source_api_types = source_cfg.get("api_types", [])
        extract_param = source_cfg.get("extract_param", "")
        api_prop_keys = source_cfg.get("api_prop_keys", [])
        param_unit = source_cfg.get("param_unit", "")
        
        check_mode = rule.get("check_mode", "min_threshold")
        min_value = rule.get("min_value", 0)
        max_value = rule.get("max_value", float('inf'))
        check_desc = rule.get("check_description", "")
        
        source_items = cabinet.find_items(source_kw, api_types=source_api_types)
        
        if not source_items:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.SKIP,
                message=f"柜内未找到检查对象，跳过",
                severity=rule.get("severity", "error")
            )
        
        # 提取参数值
        all_pass = True
        check_results = []
        
        for item in source_items:
            value = ElementSemanticAPI.get_param_value(
                item.api_params, extract_param, api_prop_keys
            )
            
            item_desc = f"{item.name}({item.model})"
            
            if value is None:
                check_results.append({
                    "item": item_desc, "value": None,
                    "passed": None, "message": f"无法提取{extract_param}参数"
                })
                continue
            
            if check_mode == "min_threshold":
                passed = value >= min_value
                msg = f"{item_desc}: {extract_param}={value}{param_unit} {'≥' if passed else '<'} {min_value}{param_unit}"
            elif check_mode == "max_threshold":
                passed = value <= max_value
                msg = f"{item_desc}: {extract_param}={value}{param_unit} {'≤' if passed else '>'} {max_value}{param_unit}"
            elif check_mode == "range":
                passed = min_value <= value <= max_value
                msg = f"{item_desc}: {extract_param}={value}{param_unit} {'在' if passed else '不在'} [{min_value}, {max_value}]{param_unit}范围内"
            else:
                passed = True
                msg = f"{item_desc}: {extract_param}={value}{param_unit}"
            
            if not passed:
                all_pass = False
            
            check_results.append({
                "item": item_desc, "value": value, "passed": passed, "message": msg
            })
        
        # 过滤掉没有提取到参数的结果
        valid_results = [r for r in check_results if r["passed"] is not None]
        
        source_item_names = [item.name for item in source_items]
        
        if not valid_results:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.WARN,
                message=f"⚠ 无法从API获取参数({extract_param})，请人工确认。{check_desc}",
                severity=rule.get("severity", "error"),
                details={"items": [f"{i.name}({i.model})" for i in source_items],
                         "affected_item_names": source_item_names}
            )
        
        if all_pass:
            summary = "; ".join(r["message"] for r in valid_results if r["passed"])
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.PASS,
                message=f"✓ {check_desc} [{summary}]",
                severity=rule.get("severity", "error"),
                details={"checks": check_results, "affected_item_names": source_item_names}
            )
        else:
            failed_msgs = [r["message"] for r in valid_results if not r["passed"]]
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.FAIL,
                message=f"✗ {check_desc} [{'; '.join(failed_msgs)}]",
                severity=rule.get("severity", "error"),
                details={"checks": check_results, "affected_item_names": source_item_names}
            )
    
    def _check_cross_item_param(self, cabinet: Cabinet, rule: Dict) -> ValidationResult:
        """
        跨元件参数对比检查
        如：CT一次侧额定电流 ≥ 断路器额定电流
        如：铜排载流量 ≥ 断路器额定电流
        """
        from backend.utils.element_api import ElementSemanticAPI
        
        source_cfg = rule.get("source_item", {})
        target_cfg = rule.get("target_item", {})
        comparison = rule.get("comparison", "target_gte_source")
        comp_desc = rule.get("comparison_description", "")
        
        # 查找源元件（如断路器）
        source_kw = source_cfg.get("keywords", [])
        source_exclude = source_cfg.get("exclude_keywords", [])
        source_items = cabinet.find_items(source_kw, source_exclude)
        
        # 查找目标元件（如CT/铜排）
        target_kw = target_cfg.get("keywords", [])
        target_exclude = target_cfg.get("exclude_keywords", [])
        target_api_types = target_cfg.get("api_types", [])
        target_items = cabinet.find_items(target_kw, target_exclude, target_api_types)
        
        if not source_items:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.SKIP,
                message=f"柜内未找到源元件({source_cfg.get('param_label', '')})", 
                severity=rule.get("severity", "error")
            )
        
        if not target_items:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.WARN,
                message=f"⚠ 未找到目标元件({target_cfg.get('param_label', '')}), 请确认BOM",
                severity=rule.get("severity", "error")
            )
        
        # 提取源元件参数值(取最大值)
        source_param = source_cfg.get("extract_param", "")
        source_api_keys = source_cfg.get("api_prop_keys", [])
        source_value = None
        source_info = ""
        
        for item in source_items:
            val = ElementSemanticAPI.get_param_value(item.api_params, source_param, source_api_keys)
            if val is not None and (source_value is None or val > source_value):
                source_value = val
                source_info = f"{item.name}({item.model}): {source_param}={val}"
        
        # 如果API没拿到源参数，尝试型号解析
        if source_value is None and source_param == "rated_current":
            for item in source_items:
                model_text = f"{item.model} {item.full_text}"
                match = re.search(r'(\d{3,4})\s*[Aa]', model_text)
                if match:
                    source_value = float(match.group(1))
                    source_info = f"{item.name}({item.model}): 型号推算{source_value}A"
                    break
                mt_match = re.search(r'MT(\d{2})', item.model, re.IGNORECASE)
                if mt_match:
                    source_value = float(mt_match.group(1)) * 100
                    source_info = f"{item.name}({item.model}): 型号推算{source_value}A"
                    break
        
        if source_value is None:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.WARN,
                message=f"⚠ 无法确定{source_cfg.get('param_label', '源参数')}，请人工确认",
                severity=rule.get("severity", "error"),
                details={"source_items": [f"{i.name}({i.model})" for i in source_items]}
            )
        
        # 提取目标元件参数值
        target_param = target_cfg.get("extract_param", "")
        target_api_keys = target_cfg.get("api_prop_keys", [])
        use_lookup = target_cfg.get("use_lookup_table", False)
        target_value = None
        target_info = ""
        
        if use_lookup:
            # 铜排载流量查表
            lookup_key = target_cfg.get("lookup_table_key", "")
            capacity_table = rule.get(lookup_key, rule.get("copper_carrying_capacity_table", {})).get("specs", {})
            
            for item in target_items:
                copper_text = f"{item.name} {item.model} {item.full_text}"
                spec_match = re.search(r'(\d+)\s*[×xX*]\s*(\d+)(?:\s*[×xX*]\s*(\d+))?', copper_text)
                if spec_match:
                    w, h = spec_match.group(1), spec_match.group(2)
                    n = spec_match.group(3)
                    spec_key = f"{w}×{h}*{n}" if n else f"{w}×{h}"
                    if spec_key in capacity_table:
                        cap = capacity_table[spec_key]
                        if target_value is None or cap > target_value:
                            target_value = float(cap)
                            target_info = f"{item.name}({spec_key}): {cap}A"
        else:
            for item in target_items:
                val = ElementSemanticAPI.get_param_value(item.api_params, target_param, target_api_keys)
                if val is not None and (target_value is None or val > target_value):
                    target_value = val
                    target_info = f"{item.name}({item.model}): {target_param}={val}"
        
        if target_value is None:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.WARN,
                message=f"⚠ 无法确定{target_cfg.get('param_label', '目标参数')}，请人工确认。{source_cfg.get('param_label', '')}={source_value}",
                severity=rule.get("severity", "error"),
                details={"source_value": source_value, "target_items": [f"{i.name}({i.model})" for i in target_items]}
            )
        
        # 执行比较
        if comparison == "target_gte_source":
            passed = target_value >= source_value
            comp_symbol = "≥" if passed else "<"
        elif comparison == "source_gte_target":
            passed = source_value >= target_value
            comp_symbol = "≥" if passed else "<"
        elif comparison == "equal":
            passed = abs(target_value - source_value) < 0.01
            comp_symbol = "=" if passed else "≠"
        else:
            passed = target_value >= source_value
            comp_symbol = "≥" if passed else "<"
        
        if passed:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.PASS,
                message=f"✓ {comp_desc}: {target_cfg.get('param_label', '')}({target_value}) {comp_symbol} {source_cfg.get('param_label', '')}({source_value})",
                severity=rule.get("severity", "error"),
                details={
                    "source_value": source_value, "target_value": target_value,
                    "source_info": source_info, "target_info": target_info
                }
            )
        else:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.FAIL,
                message=f"✗ {comp_desc}: {target_cfg.get('param_label', '')}({target_value}) {comp_symbol} {source_cfg.get('param_label', '')}({source_value})，不满足要求！",
                severity=rule.get("severity", "error"),
                details={
                    "source_value": source_value, "target_value": target_value,
                    "source_info": source_info, "target_info": target_info
                }
            )
    
    # ===== Layer 3：AI 经验规则 =====
    
    def _check_ai_inference(self, cabinet: Cabinet, rule: Dict) -> ValidationResult:
        """
        AI推理检查
        如：根据保护装置型号判断是否覆盖所有保护功能
        如：根据断路器规格推荐铜排规格
        """
        trigger_cfg = rule.get("trigger", {})
        trigger_kw = trigger_cfg.get("keywords", [])
        trigger_api_types = trigger_cfg.get("api_types", [])
        prompt_template = rule.get("ai_prompt", "")
        
        trigger_items = cabinet.find_items(trigger_kw, api_types=trigger_api_types)
        
        if not trigger_items:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.SKIP,
                message=f"柜内未找到AI审查对象，跳过",
                severity=rule.get("severity", "info")
            )
        
        if not self.llm_provider:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.SKIP,
                message=f"LLM服务未配置，跳过AI审查",
                severity=rule.get("severity", "info"),
                details={"reason": "llm_not_available"}
            )
        
        # 构建prompt
        items_info = "\n".join(
            f"  - {item.name} | 型号: {item.model} | API类型: {item.api_params.get('type', '未知')} | "
            f"参数: {json.dumps(item.api_params.get('properties', {}), ensure_ascii=False)}"
            for item in trigger_items
        )
        
        # 查找关联的断路器信息
        breaker_current = ""
        breakers = cabinet.find_items(["断路器", "真空断路器", "VCB", "VS1", "ACB", "框架断路器"])
        for b in breakers:
            rc = b.api_params.get("rated_current", "")
            if rc:
                breaker_current = str(rc)
                break
        
        # 收集铜排等相关元件信息
        related_items = ""
        related = cabinet.find_items(["铜排", "母排", "TMY"])
        if related:
            related_items = "\n".join(f"  - {i.name} | 型号: {i.model}" for i in related)
        
        # 填充prompt模板
        first_trigger = trigger_items[0]
        prompt = prompt_template.format(
            model=first_trigger.model,
            name=first_trigger.name,
            api_params=json.dumps(first_trigger.api_params.get("properties", {}), ensure_ascii=False),
            items_info=items_info,
            breaker_current=breaker_current or "未知",
            trigger_info=items_info,
            related_items=related_items or "无",
            cabinet_id=cabinet.cabinet_id,
            cabinet_name=cabinet.cabinet_name,
            cabinet_model=cabinet.cabinet_model,
        )
        
        try:
            ai_response = self.llm_provider.chat(prompt)
            
            # 尝试解析JSON响应
            ai_result = self._parse_ai_response(ai_response)
            
            # 根据AI结论生成结果
            assessment = ai_result.get("assessment", ai_result.get("overall_assessment", ""))
            confidence = ai_result.get("confidence", 0.5)
            suggestion = ai_result.get("suggestion", ai_response[:200])
            issues = ai_result.get("issues", ai_result.get("missing_functions", []))
            
            if assessment in ["合理", "信息不足"] and not issues:
                status = ValidationStatus.PASS
                icon = "✓"
            elif issues:
                status = ValidationStatus.WARN
                icon = "⚠"
            else:
                status = ValidationStatus.WARN if confidence < 0.6 else ValidationStatus.PASS
                icon = "⚠" if status == ValidationStatus.WARN else "✓"
            
            issue_str = ""
            if issues:
                if isinstance(issues[0], dict):
                    issue_str = "; ".join(str(i.get("problem", i)) for i in issues[:3])
                else:
                    issue_str = "; ".join(str(i) for i in issues[:3])
            
            message = f"{icon} [AI] {rule['name']}: {suggestion[:100]}"
            if issue_str:
                message += f" | 问题: {issue_str}"
            
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=status,
                message=message,
                severity=rule.get("severity", "info"),
                details={
                    "ai_response": ai_result,
                    "confidence": confidence,
                    "raw_response": ai_response[:500]
                }
            )
            
        except Exception as e:
            logger.warning(f"[AI审查] 规则{rule['id']}调用LLM失败: {e}")
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.SKIP,
                message=f"AI审查失败: {str(e)[:100]}",
                severity=rule.get("severity", "info"),
                details={"error": str(e)}
            )
    
    def _check_ai_review(self, cabinet: Cabinet, rule: Dict) -> ValidationResult:
        """
        AI整体BOM审查
        对整柜BOM进行全面的合理性审查
        """
        prompt_template = rule.get("ai_prompt", "")
        
        if not cabinet.items:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.SKIP,
                message=f"柜内无BOM元件，跳过AI审查",
                severity=rule.get("severity", "info")
            )
        
        if not self.llm_provider:
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.SKIP,
                message=f"LLM服务未配置，跳过AI审查",
                severity=rule.get("severity", "info"),
                details={"reason": "llm_not_available"}
            )
        
        # 构建BOM清单文本
        bom_lines = []
        for i, item in enumerate(cabinet.items, 1):
            api_type = item.api_params.get("type", "")
            props = item.api_params.get("properties", {})
            props_str = ", ".join(f"{k}:{v}" for k, v in list(props.items())[:4])
            bom_lines.append(
                f"  {i}. {item.name} | 型号: {item.model} | 数量: {item.quantity} | "
                f"API类型: {api_type} | 参数: {props_str}"
            )
        
        bom_list = "\n".join(bom_lines)
        
        prompt = prompt_template.format(
            cabinet_id=cabinet.cabinet_id,
            cabinet_name=cabinet.cabinet_name,
            cabinet_model=cabinet.cabinet_model,
            bom_list=bom_list,
        )
        
        try:
            ai_response = self.llm_provider.chat(prompt)
            ai_result = self._parse_ai_response(ai_response)
            
            overall = ai_result.get("overall_assessment", "需确认")
            issues = ai_result.get("issues", [])
            missing = ai_result.get("missing_items", [])
            confidence = ai_result.get("confidence", 0.5)
            
            if overall == "合理" and not issues and not missing:
                status = ValidationStatus.PASS
                icon = "✓"
            elif overall == "有问题" or issues or missing:
                status = ValidationStatus.WARN
                icon = "⚠"
            else:
                status = ValidationStatus.WARN
                icon = "ℹ"
            
            message_parts = [f"{icon} [AI整体审查] {overall}"]
            if issues:
                issue_strs = []
                for iss in issues[:3]:
                    if isinstance(iss, dict):
                        issue_strs.append(f"{iss.get('item', '')}:{iss.get('problem', '')}")
                    else:
                        issue_strs.append(str(iss))
                message_parts.append(f"问题: {'; '.join(issue_strs)}")
            if missing:
                message_parts.append(f"可能缺失: {', '.join(str(m) for m in missing[:5])}")
            
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=status,
                message=" | ".join(message_parts),
                severity=rule.get("severity", "info"),
                details={
                    "ai_response": ai_result,
                    "confidence": confidence,
                    "raw_response": ai_response[:500]
                }
            )
            
        except Exception as e:
            logger.warning(f"[AI审查] 规则{rule['id']}调用LLM失败: {e}")
            return ValidationResult(
                rule_id=rule["id"], rule_name=rule["name"],
                cabinet_id=cabinet.cabinet_id, cabinet_name=cabinet.cabinet_name,
                status=ValidationStatus.SKIP,
                message=f"AI整体审查失败: {str(e)[:100]}",
                severity=rule.get("severity", "info"),
                details={"error": str(e)}
            )
    
    def _parse_ai_response(self, response: str) -> Dict:
        """解析AI返回的JSON响应"""
        if not response:
            return {}
        
        # 尝试从响应中提取JSON
        try:
            # 先尝试直接解析
            return json.loads(response)
        except json.JSONDecodeError:
            pass
        
        # 尝试从markdown代码块中提取
        json_match = re.search(r'```(?:json)?\s*\n?(.*?)\n?```', response, re.DOTALL)
        if json_match:
            try:
                return json.loads(json_match.group(1))
            except json.JSONDecodeError:
                pass
        
        # 尝试找到第一个 { 和最后一个 } 之间的内容
        first_brace = response.find('{')
        last_brace = response.rfind('}')
        if first_brace >= 0 and last_brace > first_brace:
            try:
                return json.loads(response[first_brace:last_brace + 1])
            except json.JSONDecodeError:
                pass
        
        # 无法解析，返回原始文本
        return {"raw_text": response, "assessment": "需确认", "confidence": 0.3}


# ============================================
# 报告生成器
# ============================================

class ValidationReportGenerator:
    """校验报告生成器"""
    
    def __init__(self):
        self.header_fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
        self.header_font = Font(bold=True, color="FFFFFF", size=11)
        self.pass_fill = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        self.fail_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
        self.warn_fill = PatternFill(start_color="FFEB9C", end_color="FFEB9C", fill_type="solid")
        self.skip_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
        self.title_font = Font(bold=True, size=16, color="1F4E79")
        self.thin_border = Border(
            left=Side(style='thin'), right=Side(style='thin'),
            top=Side(style='thin'), bottom=Side(style='thin')
        )
    
    def generate(self, cabinets: List[Cabinet], results: List[ValidationResult], 
                 project_name: str = "") -> io.BytesIO:
        """生成Excel报告"""
        wb = Workbook()
        ws_summary = wb.active
        ws_summary.title = "校验汇总"
        self._write_summary(ws_summary, cabinets, results, project_name)
        
        ws_detail = wb.create_sheet("校验明细")
        self._write_detail(ws_detail, results)
        
        ws_cabinet = wb.create_sheet("柜子BOM")
        self._write_cabinet_bom(ws_cabinet, cabinets)
        
        output = io.BytesIO()
        wb.save(output)
        output.seek(0)
        return output
    
    def _write_summary(self, ws, cabinets, results, project_name):
        ws.merge_cells('A1:G1')
        ws['A1'] = "报价BOM校验报告"
        ws['A1'].font = self.title_font
        ws['A1'].alignment = Alignment(horizontal='center')
        
        ws['A3'] = "项目名称:"
        ws['B3'] = project_name
        ws['A4'] = "柜子总数:"
        ws['B4'] = len(cabinets)
        
        total = len(results)
        passed = sum(1 for r in results if r.status == ValidationStatus.PASS)
        failed = sum(1 for r in results if r.status == ValidationStatus.FAIL)
        warned = sum(1 for r in results if r.status == ValidationStatus.WARN)
        skipped = sum(1 for r in results if r.status == ValidationStatus.SKIP)
        
        ws['D3'] = "检查项总数:"
        ws['E3'] = total
        ws['D4'] = "通过:"
        ws['E4'] = passed
        ws['E4'].fill = self.pass_fill
        ws['D5'] = "失败:"
        ws['E5'] = failed
        ws['E5'].fill = self.fail_fill
        ws['D6'] = "警告:"
        ws['E6'] = warned
        ws['E6'].fill = self.warn_fill
        ws['D7'] = "跳过:"
        ws['E7'] = skipped
        
        ws['G3'] = "通过率:"
        active_total = passed + failed + warned
        ws['G4'] = f"{passed/active_total*100:.1f}%" if active_total > 0 else "N/A"
        
        # 按柜汇总
        row = 9
        ws.cell(row=row, column=1, value="柜号").font = Font(bold=True)
        ws.cell(row=row, column=2, value="柜名").font = Font(bold=True)
        ws.cell(row=row, column=3, value="通过").font = Font(bold=True)
        ws.cell(row=row, column=4, value="失败").font = Font(bold=True)
        ws.cell(row=row, column=5, value="警告").font = Font(bold=True)
        ws.cell(row=row, column=6, value="元件数").font = Font(bold=True)
        
        for cab in cabinets:
            row += 1
            cab_results = [r for r in results if r.cabinet_id == cab.cabinet_id]
            ws.cell(row=row, column=1, value=cab.cabinet_id)
            ws.cell(row=row, column=2, value=cab.cabinet_name)
            ws.cell(row=row, column=3, value=sum(1 for r in cab_results if r.status == ValidationStatus.PASS))
            ws.cell(row=row, column=4, value=sum(1 for r in cab_results if r.status == ValidationStatus.FAIL))
            ws.cell(row=row, column=5, value=sum(1 for r in cab_results if r.status == ValidationStatus.WARN))
            ws.cell(row=row, column=6, value=len(cab.items))
        
        for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G']:
            ws.column_dimensions[col].width = 15
    
    def _write_detail(self, ws, results):
        headers = ["序号", "规则ID", "层级", "规则名称", "柜号", "柜名", "状态", "严重程度", "检查结果"]
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=h)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.border = self.thin_border
        
        # 按层级排序
        sorted_results = sorted(results, key=lambda r: (
            r.details.get("layer", 0),
            r.cabinet_id,
            0 if r.status == ValidationStatus.FAIL else 1 if r.status == ValidationStatus.WARN else 2
        ))
        
        for i, r in enumerate(sorted_results, 2):
            ws.cell(row=i, column=1, value=i - 1).border = self.thin_border
            ws.cell(row=i, column=2, value=r.rule_id).border = self.thin_border
            
            # 层级显示
            layer = r.details.get("layer", 0)
            layer_name = r.details.get("layer_name", "")
            layer_text = f"L{layer}-{layer_name}" if layer else ""
            ws.cell(row=i, column=3, value=layer_text).border = self.thin_border
            
            ws.cell(row=i, column=4, value=r.rule_name).border = self.thin_border
            ws.cell(row=i, column=5, value=r.cabinet_id).border = self.thin_border
            ws.cell(row=i, column=6, value=r.cabinet_name).border = self.thin_border
            
            status_cell = ws.cell(row=i, column=7)
            status_cell.border = self.thin_border
            if r.status == ValidationStatus.PASS:
                status_cell.value = "✓ 通过"
                status_cell.fill = self.pass_fill
            elif r.status == ValidationStatus.FAIL:
                status_cell.value = "✗ 失败"
                status_cell.fill = self.fail_fill
            elif r.status == ValidationStatus.WARN:
                status_cell.value = "⚠ 警告"
                status_cell.fill = self.warn_fill
            else:
                status_cell.value = "- 跳过"
                status_cell.fill = self.skip_fill
            
            # 严重程度
            severity_cell = ws.cell(row=i, column=8, value=r.severity)
            severity_cell.border = self.thin_border
            if r.severity == "error":
                severity_cell.font = Font(color="FF0000")
            elif r.severity == "warning":
                severity_cell.font = Font(color="FF8C00")
            else:
                severity_cell.font = Font(color="4472C4")
            
            ws.cell(row=i, column=9, value=r.message).border = self.thin_border
        
        ws.column_dimensions['A'].width = 8
        ws.column_dimensions['B'].width = 12
        ws.column_dimensions['C'].width = 14
        ws.column_dimensions['D'].width = 30
        ws.column_dimensions['E'].width = 12
        ws.column_dimensions['F'].width = 15
        ws.column_dimensions['G'].width = 10
        ws.column_dimensions['H'].width = 10
        ws.column_dimensions['I'].width = 70
    
    def _write_cabinet_bom(self, ws, cabinets):
        headers = ["柜号", "柜名", "序号", "元件名称", "型号规格", "数量", "API识别类型", "API参数"]
        for col, h in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col, value=h)
            cell.fill = self.header_fill
            cell.font = self.header_font
            cell.border = self.thin_border
        
        row = 2
        for cab in cabinets:
            for i, item in enumerate(cab.items, 1):
                ws.cell(row=row, column=1, value=cab.cabinet_id).border = self.thin_border
                ws.cell(row=row, column=2, value=cab.cabinet_name).border = self.thin_border
                ws.cell(row=row, column=3, value=i).border = self.thin_border
                ws.cell(row=row, column=4, value=item.name).border = self.thin_border
                ws.cell(row=row, column=5, value=item.model).border = self.thin_border
                ws.cell(row=row, column=6, value=item.quantity).border = self.thin_border
                ws.cell(row=row, column=7, value=item.api_params.get("type", "")).border = self.thin_border
                
                # 显示关键API参数
                props = item.api_params.get("properties", {})
                if props:
                    param_str = "; ".join(f"{k}:{v}" for k, v in list(props.items())[:5])
                    ws.cell(row=row, column=8, value=param_str).border = self.thin_border
                
                row += 1
        
        ws.column_dimensions['A'].width = 12
        ws.column_dimensions['B'].width = 15
        ws.column_dimensions['C'].width = 8
        ws.column_dimensions['D'].width = 20
        ws.column_dimensions['E'].width = 25
        ws.column_dimensions['F'].width = 8
        ws.column_dimensions['G'].width = 15
        ws.column_dimensions['H'].width = 40


# ============================================
# 主函数
# ============================================

def validate_quotation(
    excel_data: io.BytesIO,
    sheet_names: List[str] = None,
    use_api: bool = True,
    rules_config: Dict = None,
    api_delay: float = 0.1,
    brand_price_spec: Dict = None,
    selected_layers: List[int] = None,
    selected_rule_ids: List[str] = None,
    use_llm_brand_match: bool = False,
) -> Tuple[io.BytesIO, Dict]:
    """
    报价BOM校验主函数
    
    Args:
        excel_data: 报价Excel文件
        sheet_names: 要校验的工作表名称列表
        use_api: 是否调用元件语义API解析型号
        rules_config: 自定义校验规则，None使用默认规则
        api_delay: API调用间隔（秒）
        brand_price_spec: 品牌价格规格字典（从解析品牌规格文本获得），归入L2工程规则
        selected_layers: 可选，指定要执行的校验层级列表（如[1,2]表示只校验L1和L2）
        selected_rule_ids: 可选，指定要执行的规则ID列表（如['HV-001','LV-003']表示只校验这些规则）
        use_llm_brand_match: 是否使用LLM大模型进行品牌智能匹配
    
    Returns:
        (报告Excel, 结果摘要字典)
    """
    # 1. 解析报价文件 → 拆分为柜子
    logger.info("[QuotationValidator] 开始解析报价文件...")
    parser = QuotationParser()
    cabinets = parser.parse_quotation(excel_data, sheet_names)
    logger.info(f"[QuotationValidator] 共解析出 {len(cabinets)} 个柜子")
    
    # 2. 调用元件API解析参数（带智能过滤和跨柜去重缓存）
    if use_api and cabinets:
        logger.info("[QuotationValidator] 调用元件语义API解析参数...")
        from backend.utils.element_api import get_element_api, ElementSemanticAPI
        api = get_element_api()
        
        total_items = sum(len(c.items) for c in cabinets)
        parsed_count = 0
        skipped_count = 0
        cache_hit_count = 0
        
        # 不需要调用API的元件名称关键词（铜排、箱体、辅材、母线等无型号规格的物料）
        SKIP_API_KEYWORDS = [
            "铜排", "箱体", "辅材", "辅助材料", "母线", "母排", "线槽",
            "螺栓", "螺母", "垫片", "标牌", "铭牌", "标签",
            "走线架", "接地", "绝缘板", "隔板", "底板", "面板",
            "门锁", "铰链", "把手", "拉手",
            "线缆", "电缆", "导线", "电线", "扎带", "线鼻子",
            "绝缘套管", "热缩管", "号码管", "线号",
            "外壳", "柜体", "箱壳", "壳体",
        ]
        
        # 跨柜去重缓存: key=name+model -> api_params
        cross_cabinet_cache = {}
        
        def should_skip_api(item_name: str, item_model: str) -> bool:
            """判断是否应跳过API调用"""
            # 没有型号规格的不调用
            if not item_model or not item_model.strip():
                return True
            # 型号过短（通常不是有效型号）
            if len(item_model.strip()) < 2:
                return True
            # 命中跳过关键词
            name_upper = item_name.upper()
            for kw in SKIP_API_KEYWORDS:
                if kw.upper() in name_upper:
                    return True
            return False
        
        for cabinet in cabinets:
            for item in cabinet.items:
                if should_skip_api(item.name, item.model):
                    skipped_count += 1
                    continue
                
                # 跨柜去重: 相同name+model只调用一次
                cache_key = f"{item.name.strip()}|{item.model.strip()}"
                if cache_key in cross_cabinet_cache:
                    item.api_params = cross_cabinet_cache[cache_key].copy()
                    if item.api_params:
                        parsed_count += 1
                        cache_hit_count += 1
                    continue
                
                # 调用API
                api_result = api.parse_model(item.model, item.name)
                if api_result:
                    item.api_params = ElementSemanticAPI.extract_params(api_result)
                    parsed_count += 1
                else:
                    item.api_params = {}
                
                # 存入跨柜缓存
                cross_cabinet_cache[cache_key] = item.api_params.copy()
                
                # API调用间隔（仅非缓存命中时）
                if api_delay > 0:
                    import time
                    time.sleep(api_delay)
        
        logger.info(
            f"[QuotationValidator] API解析完成: 成功={parsed_count}/{total_items}, "
            f"跳过={skipped_count}(无型号/辅材), 跨柜缓存命中={cache_hit_count}"
        )
    
    # 3. 执行校验规则（支持层级和规则ID筛选）
    logger.info("[QuotationValidator] 开始执行校验规则...")
    engine = ValidationEngine(rules_config)
    
    # 构建筛选后的规则列表
    filtered_rules = None
    if selected_layers is not None or selected_rule_ids is not None:
        filtered_rules = []
        for rule in engine.rules:
            # 按层级筛选
            if selected_layers is not None:
                rule_layer = rule.get("layer", 0)
                if rule_layer not in selected_layers:
                    continue
            # 按规则ID筛选
            if selected_rule_ids is not None:
                rule_id = rule.get("id", "")
                if rule_id not in selected_rule_ids:
                    continue
            filtered_rules.append(rule)
        
        logger.info(f"[QuotationValidator] 筛选后规则: {len(filtered_rules)}/{len(engine.rules)}  "
                     f"层级={selected_layers or 'all'}, 规则ID={selected_rule_ids or 'all'}")
    
    all_results = engine.validate_all(cabinets, filtered_rules)
    logger.info(f"[QuotationValidator] 校验完成，共 {len(all_results)} 条结果")
    
    # 3.5 执行自定义工程规则-品牌价格校验（归入L2，当选择了L2层或未指定层级筛选时）
    bp_results = []
    run_brand_price = brand_price_spec and cabinets
    if selected_layers is not None and 2 not in selected_layers:
        run_brand_price = False
    if selected_rule_ids is not None:
        # 如果指定了具体规则ID且不包含品牌价格规则，则不执行
        has_bp_rule = any(rid.startswith("BP-") for rid in selected_rule_ids)
        if not has_bp_rule:
            run_brand_price = False
    
    if run_brand_price:
        logger.info("[QuotationValidator] 开始执行自定义工程规则（品牌价格校验）...")
        bp_results = engine.validate_brand_price(
            cabinets, brand_price_spec, 
            use_llm_brand_match=use_llm_brand_match
        )
        all_results.extend(bp_results)
        logger.info(f"[QuotationValidator] 自定义工程规则校验完成，共 {len(bp_results)} 条结果")
    
    # 4. 提取项目名称
    project_name = ""
    if cabinets:
        # 从第一个sheet的前几行找项目名称
        pass  # 由前端传入或从文件中提取
    
    # 5. 生成报告
    reporter = ValidationReportGenerator()
    report = reporter.generate(cabinets, all_results, project_name)
    
    # 6. 构建摘要
    total = len(all_results)
    passed = sum(1 for r in all_results if r.status == ValidationStatus.PASS)
    failed = sum(1 for r in all_results if r.status == ValidationStatus.FAIL)
    warned = sum(1 for r in all_results if r.status == ValidationStatus.WARN)
    skipped = sum(1 for r in all_results if r.status == ValidationStatus.SKIP)
    
    summary = {
        "total": total,
        "passed": passed,
        "failed": failed,
        "warned": warned,
        "skipped": skipped,
        "cabinets": [c.to_dict() for c in cabinets],
        "results": [r.to_dict() for r in all_results],
        "api_enabled": use_api,
        "layer_stats": _compute_layer_stats(all_results),
        "custom_rules_enabled": bool(brand_price_spec),
        "custom_rules_count": len(bp_results),
        "selected_layers": selected_layers,
        "selected_rule_ids": selected_rule_ids,
        "llm_brand_match": use_llm_brand_match,
    }
    
    return report, summary


def _compute_layer_stats(results: List[ValidationResult]) -> Dict:
    """计算各层级的校验统计"""
    layer_stats = {}
    for r in results:
        layer = r.details.get("layer", 0)
        layer_name = r.details.get("layer_name", f"Layer{layer}")
        key = f"L{layer}"
        
        if key not in layer_stats:
            layer_stats[key] = {
                "layer": layer, "name": layer_name,
                "total": 0, "passed": 0, "failed": 0, "warned": 0, "skipped": 0
            }
        
        layer_stats[key]["total"] += 1
        if r.status == ValidationStatus.PASS:
            layer_stats[key]["passed"] += 1
        elif r.status == ValidationStatus.FAIL:
            layer_stats[key]["failed"] += 1
        elif r.status == ValidationStatus.WARN:
            layer_stats[key]["warned"] += 1
        elif r.status == ValidationStatus.SKIP:
            layer_stats[key]["skipped"] += 1
    
    return layer_stats
