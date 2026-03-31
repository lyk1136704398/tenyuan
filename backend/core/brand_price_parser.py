"""
品牌价格规格解析器
解析用户粘贴的品牌价格规格文本或Excel，提取结构化的品牌价格规则
支持规则解析和LLM大模型语义识别两种模式
"""
import re
import io
import json
import logging
from typing import List, Dict, Any, Optional
from dataclasses import dataclass, field, asdict

logger = logging.getLogger("uvicorn.error")


# ============================================
# LLM品牌价格解析Prompt模板
# ============================================
BRAND_PRICE_LLM_PROMPT = '''你是一个电气工程报价专家。请分析以下客户提供的品牌价格要求文本，提取结构化的品牌价格规则。

客户原文:
{text}

请严格按以下JSON格式返回（不要有其他文字）:
{{
  "main_brand": "主要元器件品牌名称，如德力西、正泰、施耐德等，没有则留空",
  "cabinet_type": "柜型，如高低压柜/高压柜/低压柜，没有则留空",
  "rules": [
    {{
      "component_category": "元器件类别，如真空断路器、框架断路器、塑壳断路器、电容电抗、多功能表等",
      "brand": "该类别指定的品牌名称",
      "price_mode": "价格模式: multiplier(面价乘数) / inquiry(询价) / list_price(先列面价) / fixed(固定价) / none(无价格要求)",
      "price_multiplier": 0.0,
      "series": "系列要求，如新6系列，没有则留空",
      "brand_note": "品牌备注，如国优、一线品牌，没有则留空",
      "special_note": "特殊说明，如可先列面价出清单后再询价，没有则留空",
      "match_keywords": ["该元器件的常见叫法和型号关键词列表"],
      "raw_text": "该规则对应的原始文本行"
    }}
  ]
}}

注意事项:
1. price_multiplier 是面价乘数，如 "面价X0.266" 则 price_multiplier=0.266
2. 如果文本说"可先列面价，出清单后再询价"，price_mode 应为 "inquiry"
3. "面价×0.37" 或 "面价X0.37" 表示 multiplier 模式，乘数为0.37
4. match_keywords 应包含该类元器件的各种叫法，如真空断路器的关键词包括 VCB、VS1、ZN63 等
5. 如果没有指定品牌但有主品牌，则该规则的 brand 应填主品牌
6. "国优" 是品牌备注，表示该品牌为国内优质品牌
7. 一行文本可能包含多个信息，如 "框架、塑壳 用新6系列，面价X0.266" 应解析为一条规则
8. "XX非断路器产品" 表示除断路器外的其他XX品牌产品'''

# ============================================
# 增强版 LLM 工程规则提取 Prompt（覆盖全类型规则）
# ============================================
ENGINEERING_RULES_LLM_PROMPT = '''你是电气工程报价专家。从项目答疑文本提取L2工程规则，返回JSON格式。

客户原文:
{text}

规则类型: brand_price(品牌价格), model_spec(型号规格), scope(报价范围), selection(选型方式), general(其他)

返回格式（仅JSON，无其他文字）:
{{
  "main_brand": "主品牌或留空",
  "cabinet_type": "柜型或留空",
  "rules": [
    {{
      "rule_type": "brand_price/model_spec/scope/selection/general",
      "component_category": "元器件类别",
      "brand": "品牌或留空",
      "model_spec": "型号规格或留空",
      "price_mode": "multiplier/inquiry/list_price/fixed/none",
      "price_multiplier": 0.0,
      "series": "系列或留空",
      "brand_note": "如国优/一线，或留空",
      "special_note": "完整规则说明",
      "scope_action": "include(需报价)/exclude(不报价)或留空",
      "selection_basis": "drawing(按图)/spec_book(按规格书)/fixed(固定)或留空",
      "parameter_requirements": {{"breaking_capacity":"分段能力","poles":"极数","voltage":"电压","current":"电流","other":"其他"}},
      "match_keywords": ["关键词"],
      "raw_text": "原文"
    }}
  ],
  "summary": "规则要点总结(中文2-3句)"
}}

提取规则: 多条细分规则优于一条综合规则。"不用报价"→scope+exclude，"按图纸"→selection+drawing，具体型号→model_spec，国优→brand_note。'''


@dataclass
class BrandPriceRule:
    """品牌价格规则（已扩展为通用工程规则）"""
    component_category: str = ""        # 元件类别 (真空断路器, 框架、塑壳, 电容电抗等)
    brand: str = ""                     # 品牌 (德力西, 锦能, 恒通)
    price_mode: str = "none"            # 价格模式: multiplier(面价乘数) / fixed(固定价) / inquiry(询价) / markup(加价) / none
    price_multiplier: float = 0.0       # 面价乘数 (如 0.266, 0.37)
    price_fixed: float = 0.0            # 固定/加价金额
    series: str = ""                    # 系列要求 (如 新6系列)
    brand_note: str = ""                # 品牌备注 (如 国优)
    special_note: str = ""              # 特别说明 (如 可先列面价，出清单后我司再询价)
    match_keywords: List[str] = field(default_factory=list)  # 匹配关键词
    raw_text: str = ""                  # 原始文本
    # ===== 扩展字段（LLM全类型规则） =====
    rule_type: str = "brand_price"      # 规则类型: brand_price / model_spec / scope / selection / general
    model_spec: str = ""                # 选型型号规格要求 (如 NSX100F TMD 50 3P3D F)
    scope_action: str = ""              # 报价范围: include(需报价) / exclude(不报价)
    selection_basis: str = ""           # 选型依据: drawing(按图纸) / spec_book(按技术规格书) / fixed(固定式)
    parameter_requirements: Dict = field(default_factory=dict)  # 参数要求 {breaking_capacity, poles, voltage, ...}
    
    def to_dict(self):
        return asdict(self)


@dataclass
class BrandPriceSpec:
    """完整的品牌价格规格"""
    main_brand: str = ""                # 主要元器件品牌
    cabinet_type: str = ""              # 柜型 (高低压柜, 高压柜, 低压柜)
    rules: List[BrandPriceRule] = field(default_factory=list)
    raw_text: str = ""                  # 原始完整文本
    summary: str = ""                   # LLM提取规则的要点概括
    llm_raw_response: str = ""          # LLM原始返回内容（用于调试展示）
    
    def to_dict(self):
        return {
            "main_brand": self.main_brand,
            "cabinet_type": self.cabinet_type,
            "rules": [r.to_dict() for r in self.rules],
            "raw_text": self.raw_text,
            "summary": self.summary,
            "llm_raw_response": self.llm_raw_response,
        }


class BrandPriceParser:
    """品牌价格规格解析器"""
    
    # 已知品牌列表（可扩展）
    KNOWN_BRANDS = [
        "德力西", "正泰", "施耐德", "ABB", "西门子", "常熟", "上海人民",
        "锦能", "恒通", "许继", "南瑞", "国电南自", "北京四方", "长园深瑞",
        "安科瑞", "威胜", "科陆", "三星", "比亚迪", "宁德时代",
        "良信", "天正", "环宇", "柏安", "大全", "华通",
    ]
    
    # 元器件类别关键词映射
    COMPONENT_CATEGORIES = {
        "真空断路器": ["真空断路器", "VCB", "VS1", "ZN63", "ZN73", "ZN85"],
        "框架断路器": ["框架断路器", "框架", "ACB", "万能断路器", "万能式"],
        "塑壳断路器": ["塑壳断路器", "塑壳", "MCCB", "塑料外壳"],
        "框架、塑壳": ["框架、塑壳", "框架塑壳", "框架/塑壳", "断路器"],
        "微型断路器": ["微型断路器", "小型断路器", "MCB", "微断"],
        "接触器": ["接触器", "交流接触器"],
        "热继电器": ["热继电器", "热过载"],
        "电容电抗": ["电容", "电抗", "电容器", "电抗器", "电容电抗", "无功补偿"],
        "多功能表": ["多功能表", "多功能电力仪表", "电力仪表", "智能仪表"],
        "电流互感器": ["电流互感器", "互感器", "CT"],
        "电压互感器": ["电压互感器", "PT", "VT"],
        "保护装置": ["保护装置", "微机保护", "继电保护", "综合保护"],
        "指示灯": ["指示灯", "信号灯"],
        "按钮": ["按钮", "按钮开关"],
        "转换开关": ["转换开关", "万能转换开关"],
        "浪涌保护器": ["浪涌保护器", "SPD", "防雷器", "避雷器"],
        "双电源": ["双电源", "双电源转换", "ATSE", "ATS"],
        "变频器": ["变频器", "VFD"],
        "软启动": ["软启动", "软启动器", "软起"],
    }
    
    # 价格模式正则
    PRICE_PATTERNS = [
        # 面价X0.266 / 面价×0.37 / 面价*0.53
        (r'面价\s*[X×x*]\s*([\d.]+)', 'multiplier'),
        # 价格X1.25 / 价格×1.25
        (r'价格\s*[X×x*]\s*([\d.]+)', 'multiplier'),
        # 折扣0.3 / 折扣30%
        (r'折扣\s*([\d.]+)\s*%?', 'multiplier'),
        # 打3折 / 3折
        (r'打?\s*([\d.]+)\s*折', 'multiplier_zhe'),
        # 询价
        (r'询价|再询价|另询|单独询价', 'inquiry'),
        # 面价
        (r'可?先?列?面价', 'list_price'),
    ]
    
    # 品牌备注正则
    BRAND_NOTE_PATTERNS = [
        r'品牌备注\s*[:：]?\s*(\S+)',
        r'备注\s*[:：]?\s*(国优|优质|一线|国产优质)',
    ]
    
    # 系列正则
    SERIES_PATTERNS = [
        r'用?\s*(新?\d+系列)',
        r'系列\s*[:：]?\s*(\S+)',
    ]
    
    def parse_text(self, text: str) -> BrandPriceSpec:
        """
        解析品牌价格规格文本
        
        Args:
            text: 用户粘贴的品牌价格规格文本
            
        Returns:
            BrandPriceSpec 结构化的品牌价格规格
        """
        spec = BrandPriceSpec(raw_text=text)
        
        # 标准化文本
        text = text.strip()
        lines = [l.strip() for l in text.split('\n') if l.strip()]
        
        if not lines:
            return spec
        
        # 1. 提取柜型信息
        spec.cabinet_type = self._extract_cabinet_type(text)
        
        # 2. 提取主要品牌
        spec.main_brand = self._extract_main_brand(lines)
        
        # 3. 逐行解析规则
        for line in lines:
            rule = self._parse_line(line, spec.main_brand)
            if rule:
                spec.rules.append(rule)
        
        # 4. 如果有主品牌但没有明确的品牌规则，创建一个通用的非断路器品牌规则
        if spec.main_brand and not any(r.component_category == "通用" for r in spec.rules):
            # 检查是否已有"非断路器产品"的规则
            has_non_breaker = any("非断路器" in r.raw_text for r in spec.rules)
            if not has_non_breaker:
                pass  # 已经在逐行解析中处理
        
        logger.info(f"[BrandPriceParser] 解析完成: 主品牌={spec.main_brand}, 柜型={spec.cabinet_type}, 规则数={len(spec.rules)}")
        return spec
    
    def parse_excel(self, excel_data: io.BytesIO) -> BrandPriceSpec:
        """
        解析品牌价格规格Excel
        
        Args:
            excel_data: Excel文件数据
            
        Returns:
            BrandPriceSpec
        """
        import pandas as pd
        
        spec = BrandPriceSpec()
        
        try:
            excel_data.seek(0)
            df = pd.read_excel(excel_data, header=None, engine='openpyxl')
            
            # 将Excel内容转为文本行
            text_lines = []
            for _, row in df.iterrows():
                row_vals = [str(v).strip() for v in row if pd.notna(v) and str(v).strip()]
                if row_vals:
                    text_lines.append(' '.join(row_vals))
            
            if text_lines:
                full_text = '\n'.join(text_lines)
                spec = self.parse_text(full_text)
            
        except Exception as e:
            logger.error(f"[BrandPriceParser] 解析Excel失败: {e}")
        
        return spec
    
    def _extract_cabinet_type(self, text: str) -> str:
        """提取柜型信息"""
        if "高低压" in text or ("高压" in text and "低压" in text):
            return "高低压柜"
        elif "高压" in text:
            return "高压柜"
        elif "低压" in text:
            return "低压柜"
        return ""
    
    def _extract_main_brand(self, lines: List[str]) -> str:
        """提取主要品牌"""
        for line in lines:
            # "主要元器件品牌 德力西" 或 "元器件品牌：德力西"
            m = re.search(r'(?:主要)?元器件品牌\s*[:：]?\s*(\S+)', line)
            if m:
                brand = m.group(1).strip()
                # 验证是否为已知品牌或至少看起来像品牌名
                return brand
            
            # "品牌 德力西" (简写)
            m = re.search(r'^品牌\s*[:：]?\s*(\S+)', line)
            if m:
                return m.group(1).strip()
        
        return ""
    
    def _parse_line(self, line: str, main_brand: str) -> Optional[BrandPriceRule]:
        """
        解析单行文本为品牌价格规则
        
        Args:
            line: 单行文本
            main_brand: 主品牌
            
        Returns:
            BrandPriceRule or None
        """
        # 跳过标题行
        if re.match(r'^(?:主要)?元器件品牌', line):
            return None
        if re.match(r'^(?:高低压|高压|低压)', line) and '品牌' not in line and '价格' not in line and '面价' not in line:
            return None
        
        rule = BrandPriceRule(raw_text=line)
        
        # 1. 识别元件类别
        category, keywords = self._identify_component_category(line)
        if not category:
            # 尝试识别"XX品牌非断路器产品"这种模式
            non_breaker_match = re.search(r'(\S+?)(?:品牌)?非断路器产品', line)
            if non_breaker_match:
                category = f"{non_breaker_match.group(1)}非断路器产品"
                rule.brand = non_breaker_match.group(1) if non_breaker_match.group(1) != main_brand else main_brand
                keywords = []  # 通配
            else:
                # 可能是"XX非断路器产品"格式
                non_breaker_match2 = re.search(r'非断路器(?:产品|类)', line)
                if non_breaker_match2:
                    category = "非断路器产品"
                    keywords = []
                else:
                    return None
        
        rule.component_category = category
        rule.match_keywords = keywords
        
        # 2. 提取品牌
        brand = self._extract_line_brand(line, main_brand)
        if brand:
            rule.brand = brand
        elif not rule.brand:
            rule.brand = main_brand
        
        # 3. 提取价格模式
        price_mode, price_value = self._extract_price_info(line)
        rule.price_mode = price_mode
        if price_mode == 'multiplier':
            rule.price_multiplier = price_value
        elif price_mode == 'fixed':
            rule.price_fixed = price_value
        elif price_mode == 'markup':
            rule.price_fixed = price_value
        
        # 4. 提取系列要求
        rule.series = self._extract_series(line)
        
        # 5. 提取品牌备注
        rule.brand_note = self._extract_brand_note(line)
        
        # 6. 提取特殊说明
        rule.special_note = self._extract_special_note(line)
        
        # 只有当至少有品牌或价格信息时才返回
        if rule.brand or rule.price_mode != 'none' or rule.special_note:
            return rule
        
        return None
    
    def _identify_component_category(self, line: str) -> tuple:
        """识别元件类别"""
        best_match = ""
        best_keywords = []
        best_pos = len(line)  # 尽量取最早出现的
        
        for category, keywords in self.COMPONENT_CATEGORIES.items():
            for kw in keywords:
                pos = line.find(kw)
                if pos >= 0 and (pos < best_pos or (pos == best_pos and len(category) > len(best_match))):
                    best_match = category
                    best_keywords = keywords
                    best_pos = pos
        
        return best_match, best_keywords
    
    # 非品牌前缀词 - 这些字开头的词通常是动作/指令，不是品牌名
    ACTION_PREFIXES = ['可', '用', '先', '需', '请', '按', '参', '另', '待', '再', '暂', '建议']
    # 非品牌词 - 完整匹配排除
    NON_BRAND_WORDS = ['用', '可', '先', '列', '面价', '价格', '询价', '折扣', '打折',
                       '可先列', '用新', '参考', '另询', '再询', '暂定']
    
    def _extract_line_brand(self, line: str, main_brand: str) -> str:
        """从单行中提取品牌"""
        # 检查已知品牌
        for brand in self.KNOWN_BRANDS:
            if brand in line:
                # 确保不是"XX品牌非断路器产品"中的主品牌被当作独立品牌
                if brand == main_brand:
                    # 检查是否在"非断路器产品"前面
                    pos = line.find(brand)
                    after = line[pos + len(brand):]
                    if after.startswith("非断路器") or after.startswith("品牌非断路器"):
                        continue
                return brand
        
        # 尝试提取未知品牌: "元件类别 品牌名"
        # 模式: 元件类别后面跟着品牌名
        for category, keywords in self.COMPONENT_CATEGORIES.items():
            for kw in keywords:
                m = re.search(rf'{re.escape(kw)}\s+(\S+?)(?:\s|$|面价|价格|折)', line)
                if m:
                    potential_brand = m.group(1).rstrip('，,、。')
                    # 排除价格相关词和纯数字
                    if re.match(r'^[X×x*\d.]+$', potential_brand):
                        continue
                    # 排除已知非品牌词（完整匹配）
                    if potential_brand in self.NON_BRAND_WORDS:
                        continue
                    # 排除以动作/指令前缀开头的词（如 "可先列", "用新6系列"）
                    if any(potential_brand.startswith(p) for p in self.ACTION_PREFIXES):
                        continue
                    # 排除过短的单字词（品牌通常>=2字）
                    if len(potential_brand) < 2:
                        continue
                    return potential_brand
        
        return ""
    
    def _extract_price_info(self, line: str) -> tuple:
        """提取价格信息"""
        for pattern, mode in self.PRICE_PATTERNS:
            m = re.search(pattern, line)
            if m:
                if mode == 'multiplier':
                    return ('multiplier', float(m.group(1)))
                elif mode == 'multiplier_zhe':
                    # "3折" = 0.3
                    val = float(m.group(1))
                    if val > 1:
                        val = val / 10.0
                    return ('multiplier', val)
                elif mode == 'inquiry':
                    return ('inquiry', 0)
                elif mode == 'list_price':
                    # 先列面价
                    return ('list_price', 0)
        
        return ('none', 0)
    
    def _extract_series(self, line: str) -> str:
        """提取系列要求"""
        for pattern in self.SERIES_PATTERNS:
            m = re.search(pattern, line)
            if m:
                return m.group(1)
        return ""
    
    def _extract_brand_note(self, line: str) -> str:
        """提取品牌备注"""
        for pattern in self.BRAND_NOTE_PATTERNS:
            m = re.search(pattern, line)
            if m:
                return m.group(1)
        return ""
    
    def _extract_special_note(self, line: str) -> str:
        """提取特殊说明"""
        special_patterns = [
            r'(可先列面价[^，。]*)',
            r'(出清单后[^，。]*)',
            r'(需?另外?询价[^，。]*)',
        ]
        notes = []
        for pattern in special_patterns:
            m = re.search(pattern, line)
            if m:
                notes.append(m.group(1))
        return '，'.join(notes)

    def parse_text_with_llm(self, text: str) -> BrandPriceSpec:
        """
        使用LLM大模型语义解析工程规则文本
        支持提取品牌价格、选型参数、报价范围等全类型L2工程规则
        
        Args:
            text: 用户粘贴的规格/答疑文本
            
        Returns:
            BrandPriceSpec 结构化的工程规则规格
        """
        spec = BrandPriceSpec(raw_text=text)
        
        try:
            from backend.utils.llm_provider import get_llm_provider
            from backend.config.config import get_llm_config
            
            llm_config = get_llm_config()
            provider_type = llm_config.pop("provider_type", "qwen")
            
            logger.info(f"[LLM工程规则解析] 开始调用LLM，provider={provider_type}")
            logger.info(f"[LLM工程规则解析] 输入文本长度={len(text)}字符")
            
            llm = get_llm_provider(provider_type, **llm_config)
            
            # 使用增强版全类型工程规则Prompt
            prompt = ENGINEERING_RULES_LLM_PROMPT.format(text=text)
            logger.info(f"[LLM工程规则解析] Prompt长度={len(prompt)}字符，正在调用LLM API...")
            
            response = llm.chat(prompt, use_cache=True)
            
            # ===== 打印LLM原始返回 =====
            if response:
                logger.info(f"[LLM工程规则解析] ✅ LLM调用成功，返回内容长度={len(response)}字符")
                logger.info(f"[LLM工程规则解析] LLM原始返回内容:\n{'='*60}\n{response}\n{'='*60}")
                spec.llm_raw_response = response
            else:
                logger.warning("[LLM工程规则解析] ⚠ LLM返回为空，回退到正则解析")
                spec.llm_raw_response = "[LLM返回为空]"
                fallback = self.parse_text(text)
                fallback.llm_raw_response = spec.llm_raw_response
                return fallback
            
            result = llm._parse_json_response(response)
            
            if not result or not isinstance(result, dict):
                logger.warning(f"[LLM工程规则解析] ⚠ JSON解析失败，原始返回: {response[:500]}")
                spec.llm_raw_response = f"[JSON解析失败] {response}"
                fallback = self.parse_text(text)
                fallback.llm_raw_response = spec.llm_raw_response
                return fallback
            
            logger.info(f"[LLM工程规则解析] JSON解析成功，提取到 {len(result.get('rules', []))} 条规则")
            
            # 从LLM结果构建BrandPriceSpec
            spec.main_brand = result.get("main_brand", "")
            spec.cabinet_type = result.get("cabinet_type", "")
            spec.summary = result.get("summary", "")
            
            for i, rule_dict in enumerate(result.get("rules", [])):
                # 兼容参数要求字段
                param_req = rule_dict.get("parameter_requirements", {})
                if isinstance(param_req, str):
                    param_req = {"other": param_req}
                elif not isinstance(param_req, dict):
                    param_req = {}
                
                rule = BrandPriceRule(
                    component_category=rule_dict.get("component_category", ""),
                    brand=rule_dict.get("brand", ""),
                    price_mode=rule_dict.get("price_mode", "none"),
                    price_multiplier=float(rule_dict.get("price_multiplier", 0) or 0),
                    price_fixed=float(rule_dict.get("price_fixed", 0) or 0),
                    series=rule_dict.get("series", ""),
                    brand_note=rule_dict.get("brand_note", ""),
                    special_note=rule_dict.get("special_note", ""),
                    match_keywords=rule_dict.get("match_keywords", []),
                    raw_text=rule_dict.get("raw_text", ""),
                    # 扩展字段
                    rule_type=rule_dict.get("rule_type", "brand_price"),
                    model_spec=rule_dict.get("model_spec", ""),
                    scope_action=rule_dict.get("scope_action", ""),
                    selection_basis=rule_dict.get("selection_basis", ""),
                    parameter_requirements=param_req,
                )
                if rule.component_category:  # 至少要有元件类别
                    spec.rules.append(rule)
                    logger.info(
                        f"[LLM工程规则解析]   规则{i+1}: [{rule.rule_type}] {rule.component_category}"
                        f" | 品牌={rule.brand or '-'} | 型号={rule.model_spec or '-'}"
                        f" | 范围={rule.scope_action or '-'} | 选型={rule.selection_basis or '-'}"
                        f" | 说明={rule.special_note or '-'}"
                    )
            
            logger.info(
                f"[LLM工程规则解析] ✅ 解析完成: 主品牌={spec.main_brand}, "
                f"柜型={spec.cabinet_type}, 规则数={len(spec.rules)}, "
                f"摘要={spec.summary[:100] if spec.summary else '无'}"
            )
            
        except ImportError as e:
            logger.warning(f"[LLM工程规则解析] ⚠ LLM模块不可用({e})，回退到正则解析")
            spec.llm_raw_response = f"[LLM模块不可用: {e}]"
            fallback = self.parse_text(text)
            fallback.llm_raw_response = spec.llm_raw_response
            return fallback
        except Exception as e:
            logger.exception(f"[LLM工程规则解析] ❌ LLM解析异常: {e}，回退到正则解析")
            spec.llm_raw_response = f"[LLM解析异常: {e}]"
            fallback = self.parse_text(text)
            fallback.llm_raw_response = spec.llm_raw_response
            return fallback
        
        return spec


class BrandPriceValidator:
    """品牌价格校验器 - 对BOM元件执行品牌和价格校验"""
    
    # 品牌名称常见后缀 - 用于提取核心品牌名
    BRAND_SUFFIXES = [
        "电气", "电器", "集团", "科技", "有限公司", "股份", "实业",
        "自动化", "控制", "仪表", "仪器", "开关", "电力", "能源",
        "技术", "工业", "制造", "系统", "设备", "元器件",
    ]
    
    # 品牌名称常见英文后缀
    BRAND_EN_SUFFIXES = [
        "electric", "electronics", "automation", "power", "energy",
        "group", "co", "ltd", "inc", "corp",
    ]
    
    # 已知品牌家族映射（核心品牌 → 变体列表）
    BRAND_FAMILIES = {
        "伊顿": ["伊顿电气", "伊顿", "EATON", "穆勒", "Moeller", "库柏", "Cooper"],
        "施耐德": ["施耐德电气", "施耐德", "Schneider", "SE", "梅兰日兰", "Merlin Gerin", "TE"],
        "ABB": ["ABB", "ABB电气"],
        "西门子": ["西门子", "Siemens", "SIEMENS"],
        "德力西": ["德力西", "德力西电气", "CDQ", "DELIXI"],
        "正泰": ["正泰", "正泰电器", "CHINT", "CHNT"],
        "常熟": ["常熟开关", "常熟", "CG", "常熟电器"],
        "良信": ["良信", "良信电器", "MAXGE", "LXEC"],
        "天正": ["天正", "天正电气", "TENGEN"],
        "上海人民": ["上海人民", "人民电器", "上人", "RME"],
        "锦能": ["锦能", "JINNENG"],
        "恒通": ["恒通", "HENGTONG"],
        "许继": ["许继", "许继电气", "XUJI"],
        "南瑞": ["南瑞", "南瑞继保", "NARI"],
        "国电南自": ["国电南自", "南自"],
        "安科瑞": ["安科瑞", "ACREL"],
        "威胜": ["威胜", "WASION"],
        "科陆": ["科陆", "CLOU"],
        "华通": ["华通", "华通机电"],
        "大全": ["大全", "大全电气"],
        "柏安": ["柏安"],
    }
    
    def __init__(self, spec: BrandPriceSpec, use_llm_brand_match: bool = False):
        self.spec = spec
        self.use_llm_brand_match = use_llm_brand_match
        self._llm_provider = None  # 延迟加载
    
    def validate_item(self, item_name: str, item_model: str, item_manufacturer: str,
                      item_unit_price: float = 0, item_remark: str = "",
                      api_params: Dict = None) -> List[Dict]:
        """
        校验单个BOM元件的品牌和价格
        
        Args:
            item_name: 元件名称
            item_model: 型号规格
            item_manufacturer: 厂家/品牌
            item_unit_price: 单价
            item_remark: 备注
            api_params: API解析的参数
            
        Returns:
            校验结果列表 [{status, message, rule, ...}]
        """
        results = []
        api_params = api_params or {}
        api_type = api_params.get("type", "")
        
        search_text = f"{item_name} {item_model} {item_remark} {api_type}".upper()
        
        matched_rule = self._find_matching_rule(search_text, item_name, api_type, item_manufacturer)
        
        if not matched_rule:
            return results
        
        # ---- 品牌校验 ----
        if matched_rule.brand:
            brand_result = self._check_brand(item_manufacturer, matched_rule, item_name)
            if brand_result:
                results.append(brand_result)
        
        # ---- 系列校验 ----
        if matched_rule.series:
            series_result = self._check_series(item_model, matched_rule, item_name)
            if series_result:
                results.append(series_result)
        
        # ---- 价格校验 ----
        if matched_rule.price_mode not in ('none', ''):
            price_result = self._check_price(item_unit_price, matched_rule, item_name)
            if price_result:
                results.append(price_result)
        
        return results
    
    def _find_matching_rule(self, search_text: str, item_name: str, api_type: str,
                            item_manufacturer: str = "") -> Optional[BrandPriceRule]:
        """找到匹配的品牌价格规则"""
        # 先尝试精确匹配（有特定元件类别的规则优先）
        best_match = None
        best_score = 0
        
        for rule in self.spec.rules:
            score = 0
            
            if rule.match_keywords:
                for kw in rule.match_keywords:
                    if kw.upper() in search_text:
                        score += 10
                        break
            
            # "非断路器产品" 兜底规则：仅当元件确实是该品牌产品时才匹配
            # 防止对「本厂配置」「计量手车」等与品牌无关的元件误报品牌不符
            if "非断路器" in rule.component_category and score == 0:
                is_breaker = any(kw.upper() in search_text for kw in [
                    "断路器", "VCB", "VS1", "ZN63", "ACB", "MCCB", "MCB",
                    "框架", "塑壳", "真空断路器", "万能式"
                ])
                if not is_breaker:
                    if not rule.brand:
                        # 无品牌限制的非断路器规则（纯价格规则），直接匹配用于价格提示
                        score = 5
                    elif item_manufacturer:
                        # 有品牌要求时，必须元件厂家已明确且与规则品牌一致
                        is_mfr_match, _, _ = self._smart_brand_match(item_manufacturer, rule.brand)
                        if is_mfr_match:
                            score = 5
                    # else: 元件厂家未填写且有品牌要求 → 不适用此兜底规则，避免误报
            
            if score > best_score:
                best_score = score
                best_match = rule
        
        return best_match
    
    @property
    def llm_provider(self):
        """延迟加载LLM Provider"""
        if self._llm_provider is None and self.use_llm_brand_match:
            try:
                from backend.utils.llm_provider import get_llm_provider
                from backend.config.config import get_llm_config
                llm_config = get_llm_config()
                provider_type = llm_config.pop("provider_type", "qwen")
                self._llm_provider = get_llm_provider(provider_type, **llm_config)
            except Exception as e:
                logger.warning(f"[BrandPriceValidator] LLM Provider初始化失败: {e}")
        return self._llm_provider
    
    def _normalize_brand(self, brand_text: str) -> str:
        """
        提取品牌核心名称，去掉后缀和附加信息
        例如: "伊顿电气" → "伊顿"
              "伊顿框架IZM、塑壳PDC系列" → "伊顿"
              "施耐德电气" → "施耐德"
        """
        if not brand_text:
            return ""
        
        text = brand_text.strip()
        
        # 去掉型号/系列信息（中文品牌名后面的英文字母数字部分）
        # 如 "伊顿框架IZM、塑壳PDC系列" → 提取前面的中文品牌部分
        m = re.match(r'^([^\x00-\x7F]+)', text)
        if m:
            cn_part = m.group(1)
        else:
            # 纯英文品牌
            cn_part = text
        
        # 去掉中文后缀
        for suffix in self.BRAND_SUFFIXES:
            if cn_part.endswith(suffix) and len(cn_part) > len(suffix):
                cn_part = cn_part[:-len(suffix)]
                break
        
        # 如果是纯英文，去英文后缀
        if re.match(r'^[a-zA-Z\s]+$', cn_part):
            lower = cn_part.lower().strip()
            for suffix in self.BRAND_EN_SUFFIXES:
                if lower.endswith(suffix) and len(lower) > len(suffix):
                    cn_part = cn_part[:len(cn_part)-len(suffix)].strip()
                    break
        
        return cn_part.strip()
    
    def _smart_brand_match(self, manufacturer: str, expected_brand: str) -> tuple:
        """
        智能品牌匹配 - 多层级匹配策略
        
        Returns:
            (is_match: bool, confidence: str, detail: str)
            confidence: 'exact' | 'core' | 'family' | 'llm' | 'none'
        """
        mfr_upper = manufacturer.upper().strip()
        expected_upper = expected_brand.upper().strip()
        
        # Level 1: 直接包含匹配
        if expected_upper in mfr_upper or mfr_upper in expected_upper:
            return True, 'exact', '直接匹配'
        
        # Level 2: 核心品牌名匹配
        core_mfr = self._normalize_brand(manufacturer)
        core_expected = self._normalize_brand(expected_brand)
        
        if core_mfr and core_expected:
            if core_mfr.upper() == core_expected.upper():
                return True, 'core', f'核心品牌匹配(「{core_mfr}」)'
            # 核心品牌互相包含
            if core_mfr.upper() in core_expected.upper() or core_expected.upper() in core_mfr.upper():
                return True, 'core', f'核心品牌包含匹配(「{core_mfr}」≈「{core_expected}」)'
        
        # Level 3: 品牌家族匹配
        for family_core, variants in self.BRAND_FAMILIES.items():
            variants_upper = [v.upper() for v in variants]
            mfr_in_family = any(v in mfr_upper or mfr_upper in v for v in variants_upper)
            expected_in_family = any(v in expected_upper or expected_upper in v for v in variants_upper)
            if mfr_in_family and expected_in_family:
                return True, 'family', f'同一品牌家族(「{family_core}」)'
        
        # Level 4: LLM智能匹配 (可选)
        if self.use_llm_brand_match and self.llm_provider:
            try:
                llm_result = self._llm_brand_compare(manufacturer, expected_brand)
                if llm_result is not None:
                    return llm_result, 'llm', 'AI语义匹配'
            except Exception as e:
                logger.warning(f"[BrandPriceValidator] LLM品牌匹配失败: {e}")
        
        return False, 'none', '不匹配'
    
    def _llm_brand_compare(self, brand_a: str, brand_b: str) -> Optional[bool]:
        """
        使用LLM比较两个品牌名是否指同一品牌
        """
        prompt = f"""判断以下两个品牌名称是否指代同一家电气设备制造商/品牌：
品牌A: {brand_a}
品牌B: {brand_b}

只需回答一个JSON: {{"match": true}} 或 {{"match": false}}
注意：
- "伊顿电气"和"伊顿框架IZM"都是伊顿(Eaton)品牌，应匹配
- "施耐德"和"Schneider Electric"是同一品牌，应匹配
- 品牌名可能包含系列型号信息(如"IZM"、"PDC"等)，这不影响品牌判断
- 只判断品牌是否相同，不判断系列/型号是否相同"""
        
        try:
            response = self.llm_provider.chat(prompt, use_cache=True)
            if response:
                result = self.llm_provider._parse_json_response(response)
                if isinstance(result, dict):
                    return result.get("match", None)
        except Exception as e:
            logger.warning(f"[BrandPriceValidator] LLM品牌比较异常: {e}")
        
        return None
    
    def _check_brand(self, manufacturer: str, rule: BrandPriceRule, item_name: str) -> Optional[Dict]:
        """校验品牌 - 使用智能匹配"""
        if not manufacturer or not manufacturer.strip():
            return {
                "check_type": "brand",
                "status": "warn",
                "message": f"⚠ {item_name}: 未填写品牌/厂家，要求为「{rule.brand}」",
                "expected": rule.brand,
                "actual": "",
                "brand_note": rule.brand_note,
            }
        
        # 使用智能品牌匹配
        is_match, confidence, detail = self._smart_brand_match(manufacturer, rule.brand)
        
        if is_match:
            msg = f"✓ {item_name}: 品牌「{manufacturer}」匹配要求「{rule.brand}」"
            if confidence != 'exact':
                msg += f"（{detail}）"
            if rule.brand_note:
                msg += f"（{rule.brand_note}）"
            return {
                "check_type": "brand",
                "status": "pass",
                "message": msg,
                "expected": rule.brand,
                "actual": manufacturer,
                "brand_note": rule.brand_note,
                "match_confidence": confidence,
            }
        else:
            return {
                "check_type": "brand",
                "status": "fail",
                "message": f"✗ {item_name}: 品牌「{manufacturer}」不符，要求为「{rule.brand}」",
                "expected": rule.brand,
                "actual": manufacturer,
                "brand_note": rule.brand_note,
                "match_confidence": confidence,
            }
    
    def _check_series(self, model: str, rule: BrandPriceRule, item_name: str) -> Optional[Dict]:
        """校验系列"""
        if not model or not model.strip():
            return {
                "check_type": "series",
                "status": "warn",
                "message": f"⚠ {item_name}: 未填写型号，无法校验系列要求「{rule.series}」",
                "expected": rule.series,
                "actual": "",
            }
        
        # 简单检查系列关键词是否在型号中
        series_kw = re.sub(r'[新旧]', '', rule.series).strip()
        if series_kw in model:
            return {
                "check_type": "series",
                "status": "pass",
                "message": f"✓ {item_name}: 型号「{model}」符合系列要求「{rule.series}」",
                "expected": rule.series,
                "actual": model,
            }
        else:
            return {
                "check_type": "series",
                "status": "warn",
                "message": f"⚠ {item_name}: 型号「{model}」是否符合系列要求「{rule.series}」需确认",
                "expected": rule.series,
                "actual": model,
            }
    
    def _check_price(self, unit_price: float, rule: BrandPriceRule, item_name: str) -> Optional[Dict]:
        """校验价格"""
        if rule.price_mode == 'inquiry':
            return {
                "check_type": "price",
                "status": "info",
                "message": f"ℹ {item_name}: 需单独询价，{rule.special_note or '出清单后再询价'}",
                "price_mode": "inquiry",
            }
        
        if rule.price_mode == 'list_price':
            return {
                "check_type": "price",
                "status": "info",
                "message": f"ℹ {item_name}: 先列面价，{rule.special_note or '后续再确认'}",
                "price_mode": "list_price",
            }
        
        if rule.price_mode == 'multiplier' and rule.price_multiplier > 0:
            if unit_price > 0:
                return {
                    "check_type": "price",
                    "status": "info",
                    "message": f"ℹ {item_name}: 面价{unit_price}元，折扣系数{rule.price_multiplier}，计算价={unit_price * rule.price_multiplier:.2f}元",
                    "price_mode": "multiplier",
                    "multiplier": rule.price_multiplier,
                    "list_price": unit_price,
                    "calculated_price": round(unit_price * rule.price_multiplier, 2),
                }
            else:
                return {
                    "check_type": "price",
                    "status": "info",
                    "message": f"ℹ {item_name}: 适用折扣系数 面价×{rule.price_multiplier}",
                    "price_mode": "multiplier",
                    "multiplier": rule.price_multiplier,
                }
        
        return None
    
    def validate_cabinet_items(self, items: list) -> Dict:
        """
        校验整个柜子的BOM元件列表
        
        Args:
            items: BOMItem列表
            
        Returns:
            {
                "total_checked": int,
                "brand_pass": int,
                "brand_fail": int,
                "brand_warn": int,
                "price_info": int,
                "results": [...]
            }
        """
        all_results = []
        brand_pass = 0
        brand_fail = 0
        brand_warn = 0
        price_info = 0
        checked = 0
        
        for item in items:
            # 从item获取属性（支持 BOMItem dataclass 和 dict 两种）
            if hasattr(item, 'name'):
                name = item.name
                model = item.model
                manufacturer = item.manufacturer
                remark = item.remark
                api_params = item.api_params
                unit_price = getattr(item, 'unit_price', 0) or 0
                quantity = item.quantity
            else:
                name = item.get('name', '')
                model = item.get('model', '')
                manufacturer = item.get('manufacturer', '')
                remark = item.get('remark', '')
                api_params = item.get('api_params', {})
                unit_price = item.get('unit_price', 0) or 0
                quantity = item.get('quantity', 0)
            
            results = self.validate_item(
                item_name=name,
                item_model=model,
                item_manufacturer=manufacturer,
                item_unit_price=unit_price,
                item_remark=remark,
                api_params=api_params,
            )
            
            if results:
                checked += 1
                for r in results:
                    r['item_name'] = name
                    r['item_model'] = model
                    r['item_manufacturer'] = manufacturer
                    r['item_quantity'] = quantity
                    
                    if r.get('check_type') == 'brand':
                        if r['status'] == 'pass':
                            brand_pass += 1
                        elif r['status'] == 'fail':
                            brand_fail += 1
                        elif r['status'] == 'warn':
                            brand_warn += 1
                    elif r.get('check_type') == 'price':
                        price_info += 1
                    
                    all_results.append(r)
        
        return {
            "total_checked": checked,
            "brand_pass": brand_pass,
            "brand_fail": brand_fail,
            "brand_warn": brand_warn,
            "price_info": price_info,
            "results": all_results,
        }


def parse_brand_price_text(text: str, use_llm: bool = False) -> Dict:
    """
    解析品牌价格规格文本 - 便捷函数
    
    Args:
        text: 用户粘贴的品牌价格规格文本
        use_llm: 是否使用LLM大模型语义识别
        
    Returns:
        结构化的品牌价格规格字典
    """
    parser = BrandPriceParser()
    if use_llm:
        spec = parser.parse_text_with_llm(text)
    else:
        spec = parser.parse_text(text)
    return spec.to_dict()


def parse_brand_price_excel(excel_data: io.BytesIO, use_llm: bool = False) -> Dict:
    """
    解析品牌价格规格Excel - 便捷函数
    """
    parser = BrandPriceParser()
    spec = parser.parse_excel(excel_data)
    # 如果启用LLM且正则解析结果不理想，尝试用LLM重新解析原始文本
    if use_llm and spec.raw_text and len(spec.rules) == 0:
        spec = parser.parse_text_with_llm(spec.raw_text)
    return spec.to_dict()
