"""
自然语言校验规则解析器
将用户输入的中文校验描述转换为结构化的校验规则配置

支持两种模式：
1. LLM模式：调用大模型精确解析复杂语义
2. 本地模式：基于模式匹配和关键词提取（无需LLM）
"""
import re
import json
import logging
from typing import Dict, List, Any, Optional

logger = logging.getLogger("uvicorn.error")


# ============================================
# 电气元件知识库 - 用于关键词扩展
# ============================================
COMPONENT_SYNONYMS = {
    "断路器": ["断路器", "空气开关", "空开"],
    "框架断路器": ["框架断路器", "万能断路器", "ACB", "万能式断路器"],
    "塑壳断路器": ["塑壳断路器", "塑壳开关", "MCCB", "塑壳式断路器"],
    "小型断路器": ["小型断路器", "微型断路器", "MCB", "微断"],
    "真空断路器": ["真空断路器", "VCB", "VS1", "ZN63", "ZN73"],
    "互感器": ["互感器", "CT", "电流互感器"],
    "电压互感器": ["电压互感器", "PT", "VT"],
    "多功能仪表": ["多功能仪表", "多功能电力仪表", "多功能表", "网络仪表", "智能仪表"],
    "指示灯": ["指示灯", "信号灯", "LED指示灯"],
    "按钮": ["按钮", "按钮开关", "控制按钮"],
    "浪涌保护器": ["浪涌保护器", "SPD", "电涌保护", "防雷器", "浪涌"],
    "熔断器": ["熔断器", "保险丝", "熔丝", "熔芯"],
    "接触器": ["接触器", "交流接触器", "直流接触器"],
    "继电器": ["继电器", "中间继电器", "热继电器", "时间继电器"],
    "微机保护装置": ["微机保护", "继电保护", "保护装置", "保护测控", "微机保护装置"],
    "铜排": ["铜排", "母排", "TMY", "铜母排", "母线"],
    "插入式套件": ["插入式套件", "插入式", "抽出式套件"],
    "后备保护器": ["后备保护器", "后备保护", "SCB"],
    "电容器": ["电容器", "电力电容器", "补偿电容"],
    "电抗器": ["电抗器", "串联电抗器", "限流电抗器"],
    "隔离开关": ["隔离开关", "隔离刀闸", "负荷开关"],
    "避雷器": ["避雷器", "氧化锌避雷器"],
    "漏电保护器": ["漏电保护器", "漏电开关", "RCD", "RCCB", "漏电断路器"],
    "电度表": ["电度表", "电表", "电能表", "计量表"],
    "转换开关": ["转换开关", "万能转换开关", "LW"],
    "电流表": ["电流表", "安培表"],
    "电压表": ["电压表", "伏特表"],
    "温控器": ["温控器", "温度控制器", "温湿度控制器"],
    "加热器": ["加热器", "电加热器", "除湿加热器"],
}

# 柜型关键词
CABINET_TYPE_KEYWORDS = {
    "高压柜": ["高压柜", "高压配电柜", "KYN28", "KYN61", "XGN"],
    "低压柜": ["低压柜", "低压配电柜", "GCS", "GCK", "GGD", "MNS"],
    "固定分隔柜": ["固定分隔柜", "GCS", "GCK"],
    "抽屉柜": ["抽屉柜", "抽出式", "MNS"],
    "箱变": ["箱变", "箱式变电站", "美变", "美式箱变", "欧变"],
    "配电箱": ["配电箱", "动力箱", "照明箱", "控制箱"],
}


# ============================================
# 规则类型推断模式
# ============================================

# 数量比例模式: "X与Y数量匹配为 1:N" / "每台X配N个Y"
RATIO_PATTERNS = [
    # "A与B数量匹配，一般为1:3"
    r'(?P<source>.+?)与(?P<target>.+?)数量匹配[，,].*?(?:为|=)\s*1\s*[:：]\s*(?P<ratio>\d+)',
    # "每台A配N个B" / "每个A需要N只B"  
    r'每[台个只](?P<source>.+?)配[置]?\s*(?P<ratio>\d+)\s*[台个只套](?P<target>.+)',
    r'每[台个只](?P<source>.+?)需[要]?\s*(?P<ratio>\d+)\s*[台个只套](?P<target>.+)',
    # "A:B = 1:3"
    r'(?P<source>.+?)[:：](?P<target>.+?)\s*[=＝]\s*1\s*[:：]\s*(?P<ratio>\d+)',
    # "1台A配N台B"
    r'1\s*[台个只](?P<source>.+?)配[置]?\s*(?P<ratio>\d+)\s*[台个只套](?P<target>.+)',
]

# 配件检查模式: "X需配N个Y和M个Z"
ACCESSORY_PATTERNS = [
    # "A配置3个B和2个C"
    r'(?P<trigger>.+?)配[置]?\s*(?P<accessories>.+)',
    # "A需配N个B"
    r'(?P<trigger>.+?)需[要]?配[置]?\s*(?P<accessories>.+)',
    # "每台A需要B" 
    r'每[台个只](?P<trigger>.+?)需[要]?\s*(?P<accessories>.+)',
]

# 配件数量提取
ACCESSORY_QTY_PATTERN = r'(\d+)\s*[台个只套件]\s*(.+?)(?:[和与,，;；]|$)'

# 规格比较模式: "X规格/载流量不小于Y额定电流"
SPEC_COMPARE_PATTERNS = [
    r'(?P<target>.+?)(?:规格|载流量|容量).{0,5}(?:不小于|≥|>=|大于等于).{0,5}(?P<source>.+?)(?:额定电流|额定容量|额定功率)',
    r'(?P<target>.+?)(?:规格|载流量).{0,5}(?:≥|>=).*?(?P<source>.+?)(?:额定)',
]

# 条件配件模式: "X柜内Y需配Z"
CONDITIONAL_PATTERNS = [
    r'(?P<condition>.+?柜)[内中里](?:的)?(?P<rest>.+)',
    r'(?P<condition>固定分隔柜|抽屉柜|高压柜|低压柜)[内中里]?(?:的)?(?P<rest>.+)',
]


class RuleParser:
    """
    自然语言规则解析器
    将用户输入的中文描述转为校验规则JSON
    """

    def __init__(self, use_llm: bool = False, llm_provider=None):
        self.use_llm = use_llm
        self.llm_provider = llm_provider

    def parse(self, description: str) -> Dict[str, Any]:
        """
        解析单条校验规则描述

        Args:
            description: 中文校验描述，如 "断路器与互感器数量匹配一般为1:3"

        Returns:
            结构化的规则配置字典
        """
        description = description.strip()
        if not description:
            return {"error": "描述不能为空"}

        # 优先尝试LLM解析
        if self.use_llm and self.llm_provider:
            try:
                result = self._parse_with_llm(description)
                if result and not result.get("error"):
                    return result
            except Exception as e:
                logger.warning(f"LLM解析失败，回退本地解析: {e}")

        # 本地模式解析
        return self._parse_local(description)

    def _parse_local(self, desc: str) -> Dict[str, Any]:
        """本地模式：基于模式匹配解析规则"""

        # 1. 先检测是否有柜型条件
        condition_info = None
        working_desc = desc
        for pattern in CONDITIONAL_PATTERNS:
            m = re.search(pattern, desc)
            if m:
                cond_text = m.group("condition")
                rest_text = m.group("rest")
                condition_info = self._resolve_cabinet_condition(cond_text)
                if condition_info:
                    working_desc = rest_text
                break

        # 2. 尝试匹配数量比例模式
        for pattern in RATIO_PATTERNS:
            m = re.search(pattern, working_desc)
            if m:
                rule = self._build_ratio_rule(
                    m.group("source").strip(),
                    m.group("target").strip(),
                    int(m.group("ratio")),
                    desc
                )
                if condition_info:
                    rule["type"] = "conditional_accessory"
                    rule["condition"] = condition_info
                return rule

        # 3. 尝试匹配规格比较模式
        for pattern in SPEC_COMPARE_PATTERNS:
            m = re.search(pattern, working_desc)
            if m:
                return self._build_spec_rule(
                    m.group("source").strip(),
                    m.group("target").strip(),
                    desc
                )

        # 4. 尝试匹配配件检查模式
        for pattern in ACCESSORY_PATTERNS:
            m = re.search(pattern, working_desc)
            if m:
                trigger = m.group("trigger").strip()
                acc_text = m.group("accessories").strip()
                rule = self._build_accessory_rule(trigger, acc_text, desc)
                if condition_info:
                    rule["type"] = "conditional_accessory"
                    rule["condition"] = condition_info
                return rule

        # 5. 通用配件关联："A配B" / "A需要B"
        generic = self._try_generic_parse(working_desc, desc)
        if generic:
            if condition_info:
                generic["type"] = "conditional_accessory"
                generic["condition"] = condition_info
            return generic

        # 6. 无法解析
        return {
            "error": "无法自动识别规则语义，请补充描述或手动配置",
            "original_description": desc,
            "suggestion": "建议格式: '每台X配N个Y' 或 'X与Y数量匹配为1:N'",
        }

    def _resolve_component(self, text: str) -> Dict[str, Any]:
        """解析元件名称，返回关键词列表"""
        text = text.strip().rstrip("的").rstrip("每台").rstrip("每个")
        # 去除量词修饰
        text = re.sub(r'^\d+[台个只套件]*', '', text).strip()
        text = re.sub(r'[或或者/、]+.*$', '', text).strip()  # "A或B" 取A

        best_match = None
        best_score = 0

        for comp_name, synonyms in COMPONENT_SYNONYMS.items():
            for syn in synonyms:
                if syn in text or text in syn:
                    score = len(syn)
                    if score > best_score:
                        best_score = score
                        best_match = comp_name

        if best_match:
            return {
                "name": best_match,
                "keywords": COMPONENT_SYNONYMS[best_match],
            }

        # 未匹配到标准元件，使用原始文本作为关键词
        return {
            "name": text,
            "keywords": [text],
        }

    def _resolve_cabinet_condition(self, text: str) -> Optional[Dict]:
        """解析柜型条件"""
        for cab_type, keywords in CABINET_TYPE_KEYWORDS.items():
            for kw in keywords:
                if kw in text:
                    return {
                        "cabinet_type_keywords": keywords,
                        "cabinet_type_field": "箱柜型号",
                    }
        return None

    def _build_ratio_rule(self, source_text: str, target_text: str,
                          ratio: int, original: str) -> Dict:
        """构建数量比例规则"""
        source = self._resolve_component(source_text)
        target = self._resolve_component(target_text)

        return {
            "name": f"{source['name']}与{target['name']}数量匹配",
            "description": original,
            "type": "quantity_ratio",
            "enabled": True,
            "severity": "error",
            "source": {
                "keywords": source["keywords"],
                "exclude_keywords": [],
            },
            "target": {
                "keywords": target["keywords"],
            },
            "ratio": ratio,
            "ratio_description": f"1:{ratio}",
            "tolerance": 0,
            "check_scope": "per_cabinet",
        }

    def _build_accessory_rule(self, trigger_text: str, accessories_text: str,
                              original: str) -> Dict:
        """构建配件检查规则"""
        trigger = self._resolve_component(trigger_text)

        # 提取配件及数量
        required = []
        # 模式: "3个指示灯和2个按钮" / "1台微机保护装置"
        parts = re.findall(r'(\d+)\s*[台个只套件]*\s*(.+?)(?:[和与,，;；、]|$)',
                           accessories_text)

        if parts:
            for qty_str, acc_name in parts:
                acc_name = acc_name.strip().rstrip("的")
                if not acc_name:
                    continue
                acc = self._resolve_component(acc_name)
                required.append({
                    "name": acc["name"],
                    "keywords": acc["keywords"],
                    "quantity": int(qty_str),
                    "per_trigger": True,
                })
        else:
            # 无法提取数量，当作1:1
            acc = self._resolve_component(accessories_text)
            required.append({
                "name": acc["name"],
                "keywords": acc["keywords"],
                "quantity": 1,
                "per_trigger": True,
            })

        acc_names = [a["name"] for a in required]
        acc_desc = "、".join(f'{a["quantity"]}个{a["name"]}' for a in required)

        return {
            "name": f"{trigger['name']}配置{acc_desc}",
            "description": original,
            "type": "accessory_check",
            "enabled": True,
            "severity": "error",
            "trigger": {
                "keywords": trigger["keywords"],
            },
            "required_accessories": required,
            "check_scope": "per_cabinet",
        }

    def _build_spec_rule(self, source_text: str, target_text: str,
                         original: str) -> Dict:
        """构建规格比较规则"""
        source = self._resolve_component(source_text)
        target = self._resolve_component(target_text)

        return {
            "name": f"{target['name']}规格校验",
            "description": original,
            "type": "spec_comparison",
            "enabled": True,
            "severity": "error",
            "source": {
                "keywords": source["keywords"],
                "extract_param": "rated_current",
            },
            "target": {
                "keywords": target["keywords"],
                "extract_param": "carrying_capacity",
            },
            "comparison": "target_gte_source",
            "comparison_description": f"{target['name']}载流量 ≥ {source['name']}额定电流",
            "use_api": True,
            "check_scope": "per_cabinet",
        }

    def _try_generic_parse(self, desc: str, original: str) -> Optional[Dict]:
        """
        通用解析：尝试从描述中提取 A配B 关系
        支持:
         - "A配1台B"
         - "A需要B"
         - "1台A配1台B或1台C或1只D"
        """
        # "A配B" / "A需要B" / "A配置B"
        m = re.search(r'(?:每[台个只])?(.+?)(?:配[置]?|需[要]?配[置]?|需要)\s*(.+)', desc)
        if not m:
            return None

        trigger_text = m.group(1).strip()
        rest = m.group(2).strip()

        trigger = self._resolve_component(trigger_text)

        # 检查是否有"或"分隔的替代选项
        # 如 "1台后备保护器或1台4P断路器或4P熔断器或1只1P熔断器"
        has_or = bool(re.search(r'[或/]', rest))

        if has_or:
            # 解析替代配件组
            alternatives = re.split(r'[或/]', rest)
            alt_groups = []
            for alt in alternatives:
                alt = alt.strip()
                if not alt:
                    continue
                # 提取数量
                qty_m = re.match(r'(\d+)\s*[台个只套件]*\s*(.+)', alt)
                if qty_m:
                    comp = self._resolve_component(qty_m.group(2))
                else:
                    comp = self._resolve_component(alt)
                alt_groups.append(comp["keywords"])

            return {
                "name": f"{trigger['name']}{'配件'}配置",
                "description": original,
                "type": "accessory_check",
                "enabled": True,
                "severity": "warning",
                "trigger": {
                    "keywords": trigger["keywords"],
                },
                "required_accessories": [{
                    "name": "配套配件",
                    "keywords": alt_groups[0] if alt_groups else [],
                    "alternative_keywords_groups": alt_groups,
                    "quantity": 1,
                    "per_trigger": True,
                    "match_mode": "any_group",
                }],
                "check_scope": "per_cabinet",
            }

        # 无"或"，普通配件
        parts = re.findall(r'(\d+)\s*[台个只套件]*\s*(.+?)(?:[和与,，;；、]|$)', rest)
        if parts:
            required = []
            for qty_str, acc_name in parts:
                acc_name = acc_name.strip()
                if not acc_name:
                    continue
                acc = self._resolve_component(acc_name)
                required.append({
                    "name": acc["name"],
                    "keywords": acc["keywords"],
                    "quantity": int(qty_str),
                    "per_trigger": True,
                })
            if required:
                acc_desc = "、".join(f'{a["quantity"]}个{a["name"]}' for a in required)
                return {
                    "name": f"{trigger['name']}配置{acc_desc}",
                    "description": original,
                    "type": "accessory_check",
                    "enabled": True,
                    "severity": "error",
                    "trigger": {"keywords": trigger["keywords"]},
                    "required_accessories": required,
                    "check_scope": "per_cabinet",
                }

        # 最简单情况: "A配B"
        acc = self._resolve_component(rest)
        return {
            "name": f"{trigger['name']}配置{acc['name']}",
            "description": original,
            "type": "accessory_check",
            "enabled": True,
            "severity": "warning",
            "trigger": {"keywords": trigger["keywords"]},
            "required_accessories": [{
                "name": acc["name"],
                "keywords": acc["keywords"],
                "quantity": 1,
                "per_trigger": True,
            }],
            "check_scope": "per_cabinet",
        }

    # ========== LLM 解析 ==========

    def _parse_with_llm(self, desc: str) -> Optional[Dict]:
        """使用LLM解析规则描述"""
        prompt = RULE_PARSE_PROMPT.format(description=desc)
        response = self.llm_provider._call_api(prompt)
        if not response:
            return None

        result = self.llm_provider._parse_json_response(response)
        if not result:
            return None

        # 验证LLM返回的结构
        rule_type = result.get("type")
        if rule_type not in ("quantity_ratio", "accessory_check",
                             "conditional_accessory", "spec_comparison"):
            return None

        # 补充enabled和severity
        result.setdefault("enabled", True)
        result.setdefault("severity", "error")
        result.setdefault("check_scope", "per_cabinet")

        return result


# ============================================
# LLM专用 Prompt
# ============================================
RULE_PARSE_PROMPT = '''你是一个电气成套设备BOM校验规则配置专家。请将以下自然语言校验规则转化为结构化的JSON格式规则配置。

校验规则描述: {description}

支持以下4种规则类型(type):
1. "quantity_ratio" — 数量比例匹配（如断路器:互感器 = 1:3）
2. "accessory_check" — 配件/附件检查（如框架断路器需配3个指示灯）
3. "conditional_accessory" — 带条件的配件检查（如固定分隔柜内塑壳断路器需配插入式套件）
4. "spec_comparison" — 规格参数对比（如铜排载流量≥断路器额定电流）

请严格按以下JSON格式返回（不要有其他文字），根据规则类型选择对应结构：

对于 "quantity_ratio" 类型:
{{
  "name": "规则名称（简短）",
  "description": "原始描述",
  "type": "quantity_ratio",
  "severity": "error或warning",
  "source": {{
    "keywords": ["源元件关键词列表"],
    "exclude_keywords": ["排除关键词，可为空数组"]
  }},
  "target": {{
    "keywords": ["目标元件关键词列表"]
  }},
  "ratio": 3,
  "ratio_description": "1:3",
  "tolerance": 0
}}

对于 "accessory_check" 类型:
{{
  "name": "规则名称",
  "description": "原始描述",
  "type": "accessory_check",
  "severity": "error或warning",
  "trigger": {{
    "keywords": ["触发元件关键词"]
  }},
  "required_accessories": [
    {{
      "name": "配件名",
      "keywords": ["配件关键词"],
      "quantity": 1,
      "per_trigger": true
    }}
  ]
}}

对于 "conditional_accessory" 类型（带柜型条件）:
{{
  "name": "规则名称",
  "description": "原始描述",
  "type": "conditional_accessory",
  "severity": "warning",
  "condition": {{
    "cabinet_type_keywords": ["柜型关键词"]
  }},
  "trigger": {{
    "keywords": ["触发元件关键词"]
  }},
  "required_accessories": [...]
}}

对于 "spec_comparison" 类型:
{{
  "name": "规则名称",
  "description": "原始描述",
  "type": "spec_comparison",
  "severity": "error",
  "source": {{
    "keywords": ["源元件关键词"],
    "extract_param": "rated_current"
  }},
  "target": {{
    "keywords": ["目标元件关键词"],
    "extract_param": "carrying_capacity"
  }},
  "comparison": "target_gte_source",
  "use_api": true
}}

注意：
- keywords 尽量列举完整的同义词（如断路器→["断路器","空气断路器","ACB"]）
- 关键词须为电气行业专业术语
- 请只返回JSON，不要有其他说明文字'''


def parse_rule_description(description: str, use_llm: bool = False) -> Dict[str, Any]:
    """
    便捷函数：解析规则描述

    Args:
        description: 中文校验规则描述
        use_llm: 是否使用LLM

    Returns:
        结构化的规则配置
    """
    llm = None
    if use_llm:
        try:
            from backend.utils.llm_provider import get_llm_provider
            llm = get_llm_provider()
        except:
            pass

    parser = RuleParser(use_llm=use_llm, llm_provider=llm)
    return parser.parse(description)
