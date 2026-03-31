"""
LLM提供者模块 - 支持通义千问等大模型
用于检点系统的语义理解和属性提取
"""
import os
import json
import hashlib
import logging
from abc import ABC, abstractmethod
from typing import Dict, List, Any, Optional
from dataclasses import dataclass
import time

logger = logging.getLogger("uvicorn.error")

# ============================================
# 缓存管理器 - 减少重复调用
# ============================================
class LLMCache:
    """LLM调用结果缓存"""
    
    def __init__(self, cache_file: str = "llm_cache.json"):
        self.cache_file = cache_file
        self.cache = self._load_cache()
        self.max_entries = 500
        self.ttl_seconds = 86400
        self._prune_cache()
    
    def _load_cache(self) -> Dict:
        try:
            from backend.config.format_config import load_user_llm_cache  # noqa: PLC0415
            cached = load_user_llm_cache()
            if isinstance(cached, dict):
                return cached
        except Exception as e:
            logger.info(f"用户OSS LLM缓存不可用，回退本地文件缓存: {e}")

        if os.path.exists(self.cache_file):
            try:
                with open(self.cache_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                return {}
        return {}

    def _prune_cache(self):
        now = time.time()
        valid_items = []
        for key, value in self.cache.items():
            if not isinstance(value, dict):
                continue
            timestamp = value.get("timestamp", 0)
            if now - timestamp < self.ttl_seconds:
                valid_items.append((key, value))

        valid_items.sort(key=lambda item: item[1].get("timestamp", 0), reverse=True)
        self.cache = dict(valid_items[:self.max_entries])
    
    def _save_cache(self):
        self._prune_cache()
        try:
            from backend.config.format_config import save_user_llm_cache  # noqa: PLC0415
            save_user_llm_cache(self.cache)
            return
        except Exception as e:
            logger.info(f"用户OSS LLM缓存保存失败，回退本地文件缓存: {e}")

        try:
            with open(self.cache_file, 'w', encoding='utf-8') as f:
                json.dump(self.cache, f, ensure_ascii=False, indent=2)
        except Exception as e:
            logger.warning(f"缓存保存失败: {e}")
    
    def get_key(self, prompt_type: str, content: str) -> str:
        """生成缓存key"""
        return hashlib.md5(f"{prompt_type}:{content}".encode()).hexdigest()
    
    def get(self, prompt_type: str, content: str) -> Optional[Dict]:
        """获取缓存"""
        key = self.get_key(prompt_type, content)
        cached = self.cache.get(key)
        if cached:
            # 检查是否过期 (24小时)
            if time.time() - cached.get("timestamp", 0) < self.ttl_seconds:
                logger.info(f"[LLM缓存命中] {prompt_type}")
                return cached.get("result")
        return None
    
    def set(self, prompt_type: str, content: str, result: Dict):
        """设置缓存"""
        key = self.get_key(prompt_type, content)
        self.cache[key] = {
            "result": result,
            "timestamp": time.time()
        }
        self._save_cache()


# ============================================
# Prompt模板
# ============================================
SEMANTIC_PARSE_PROMPT = '''你是一个电气工程检点专家。请分析以下检点内容，提取结构化检查信息。

检点内容: {content}

请严格按JSON格式返回（不要有其他文字）:
{{
  "target_product": "目标产品名称，如框架断路器、真空断路器等",
  "target_keywords": ["产品的其他叫法或关键词"],
  "checks": [
    {{
      "attribute": "检查的属性名，如极数、欠压、电压等级",
      "expected_values": ["期望值1", "期望值2"],
      "check_type": "enum(枚举选择)|boolean(是否)|range(范围)|existence(存在性)",
      "description": "简短说明"
    }}
  ],
  "need_manual": false,
  "manual_reason": "如果需要人工确认，说明原因"
}}

示例输入: "框架断路器4P/3P, 是否带欠压（瞬时或延时）"
示例输出: {{
  "target_product": "框架断路器",
  "target_keywords": ["框架断路器", "ACB", "万能断路器"],
  "checks": [
    {{"attribute": "极数", "expected_values": ["3P", "4P"], "check_type": "enum", "description": "检查极数配置"}},
    {{"attribute": "欠压", "expected_values": ["瞬时", "延时"], "check_type": "boolean", "description": "是否带欠压脱扣"}}
  ],
  "need_manual": false
}}'''

EXTRACT_ATTRS_PROMPT = '''你是一个电气产品属性提取专家。请从以下BOM产品信息中提取结构化属性。

产品名称: {name}
规格型号: {spec}
备注: {remark}

请严格按JSON格式返回（不要有其他文字）:
{{
  "product_type": "产品类型，如框架断路器、塑壳断路器",
  "model": "型号，如DW45、NSX",
  "voltage": "电压等级，如380V、10KV",
  "current": "电流等级，如630A、2000A",
  "poles": "极数，如3P、4P",
  "breaking_capacity": "分断能力，如50KA",
  "features": ["特性列表，如欠压、分励、瞬时等"],
  "raw_text": "原始文本"
}}

如果某个属性无法识别，值设为null。'''

BATCH_SEMANTIC_PROMPT = '''你是一个电气工程检点专家。请分析以下多个检点内容，提取结构化检查信息。

检点内容列表:
{contents}

请严格按JSON数组格式返回（不要有其他文字），每个检点项返回一个对象:
[
  {{
    "index": 0,
    "target_product": "目标产品",
    "target_keywords": ["关键词"],
    "checks": [
      {{"attribute": "属性", "expected_values": ["值"], "check_type": "类型", "description": "说明"}}
    ],
    "need_manual": false
  }},
  ...
]'''

BATCH_EXTRACT_PROMPT = '''你是一个电气产品属性提取专家。请从以下多个BOM产品信息中提取属性。

产品列表:
{products}

请严格按JSON数组格式返回（不要有其他文字）:
[
  {{
    "index": 0,
    "product_type": "产品类型",
    "model": "型号",
    "voltage": "电压",
    "current": "电流",
    "poles": "极数",
    "features": ["特性"]
  }},
  ...
]'''


# ============================================
# 向导AI分析Prompt（Excel BOM结构识别）
# ============================================
WIZARD_ANALYZE_PROMPT = '''你是一个电气工程表格结构分析专家。请分析以下Excel表格的行内容，识别表格结构。

表格内容（每行格式为"第N行: 单元格1 | 单元格2 | ..."）:
{rows}

请严格按以下JSON格式返回（不要有其他文字）:
{{
  "category_row": null,
  "cabinet_rows": [],
  "bom_header_row": null,
  "skip_keywords": [],
  "cabinet_end_keywords": [],
  "column_hints": {{
    "序号": null,
    "元件名称": null,
    "型号规格": null,
    "品牌": null,
    "单位": null,
    "数量": null
  }},
  "analysis": "分析说明"
}}

字段说明:
- category_row: 分类行的行号（整数，如2），该行包含"分类名称"、"分类："等关键词；如果没有则null
- cabinet_rows: 柜信息行的行号列表（如[3,4]），这些行包含柜号、柜名、型号等字段标签；如果没有则[]
- bom_header_row: BOM表头行的行号（整数），该行包含"元件名称"、"型号"、"数量"等列标题；如果没有则null
- skip_keywords: 应被跳过/过滤的行关键词（如"小计"、"合计"等汇总行）
- cabinet_end_keywords: 标志柜子结束的关键词（如某柜的最后一行特征内容）
- column_hints: BOM表头列名与标准字段的对应关系，值为该列的实际列名（字符串），如"元件名": "元件名称"；如果无法识别则null
- analysis: 简要说明识别依据

注意:
1. 行号从1开始
2. 分类行通常在靠前的位置，包含"分类："或"分类名称："字样
3. 柜信息行包含"柜号："、"柜名："、"型号："等字段标注
4. BOM表头行是数据表格的列标题行，含有"序号"、"元件名称"、"型号规格"等
5. 如果某类行不存在，category_row和bom_header_row填null，cabinet_rows填[]'''


# ============================================
# LLM提供者抽象接口
# ============================================
class LLMProvider(ABC):
    """LLM提供者抽象基类"""
    
    def __init__(self):
        self.cache = LLMCache()
    
    @abstractmethod
    def _call_api(self, prompt: str) -> str:
        """调用LLM API"""
        pass
    
    def chat(self, prompt: str, use_cache: bool = False) -> str:
        """通用对话接口 - 用于自由格式的对话/推理任务
        
        Args:
            prompt: 提示词
            use_cache: 是否使用缓存（默认L3规则不缓存，避免过时）
        
        Returns:
            LLM响应的文本
        """
        if use_cache:
            cached = self.cache.get("chat", prompt)
            if cached:
                return cached
        
        response = self._call_api(prompt)
        
        if use_cache and response:
            self.cache.set("chat", prompt, response)
        
        return response
    
    def parse_semantic(self, content: str) -> Dict:
        """语义解析检点内容"""
        # 检查缓存
        cached = self.cache.get("semantic", content)
        if cached:
            return cached
        
        prompt = SEMANTIC_PARSE_PROMPT.format(content=content)
        response = self._call_api(prompt)
        result = self._parse_json_response(response)
        
        # 保存缓存
        if result:
            self.cache.set("semantic", content, result)
        
        return result
    
    def parse_semantic_batch(self, contents: List[str]) -> List[Dict]:
        """批量语义解析（节省API调用）"""
        # 检查哪些已缓存
        results = [None] * len(contents)
        uncached_indices = []
        uncached_contents = []
        
        for i, content in enumerate(contents):
            cached = self.cache.get("semantic", content)
            if cached:
                results[i] = cached
            else:
                uncached_indices.append(i)
                uncached_contents.append(f"{len(uncached_contents)}. {content}")
        
        # 如果全部命中缓存
        if not uncached_contents:
            return results
        
        # 批量调用
        prompt = BATCH_SEMANTIC_PROMPT.format(contents="\n".join(uncached_contents))
        response = self._call_api(prompt)
        batch_results = self._parse_json_response(response)
        
        # 填充结果
        if isinstance(batch_results, list):
            for item in batch_results:
                idx = item.get("index", 0)
                if idx < len(uncached_indices):
                    original_idx = uncached_indices[idx]
                    results[original_idx] = item
                    # 缓存
                    self.cache.set("semantic", contents[original_idx], item)
        
        # 对于解析失败的，返回默认值
        for i, r in enumerate(results):
            if r is None:
                results[i] = {"need_manual": True, "manual_reason": "解析失败"}
        
        return results
    
    def extract_attributes(self, name: str, spec: str, remark: str = "") -> Dict:
        """提取产品属性"""
        cache_key = f"{name}|{spec}|{remark}"
        cached = self.cache.get("extract", cache_key)
        if cached:
            return cached
        
        prompt = EXTRACT_ATTRS_PROMPT.format(name=name, spec=spec, remark=remark)
        response = self._call_api(prompt)
        result = self._parse_json_response(response)
        
        if result:
            self.cache.set("extract", cache_key, result)
        
        return result or {}
    
    def extract_attributes_batch(self, products: List[Dict]) -> List[Dict]:
        """批量提取属性"""
        results = [None] * len(products)
        uncached_indices = []
        uncached_products = []
        
        for i, p in enumerate(products):
            cache_key = f"{p.get('name','')}|{p.get('spec','')}|{p.get('remark','')}"
            cached = self.cache.get("extract", cache_key)
            if cached:
                results[i] = cached
            else:
                uncached_indices.append(i)
                uncached_products.append(f"{len(uncached_products)}. 名称:{p.get('name','')} 规格:{p.get('spec','')} 备注:{p.get('remark','')}")
        
        if not uncached_products:
            return results
        
        prompt = BATCH_EXTRACT_PROMPT.format(products="\n".join(uncached_products))
        response = self._call_api(prompt)
        batch_results = self._parse_json_response(response)
        
        if isinstance(batch_results, list):
            for item in batch_results:
                idx = item.get("index", 0)
                if idx < len(uncached_indices):
                    original_idx = uncached_indices[idx]
                    results[original_idx] = item
                    p = products[original_idx]
                    cache_key = f"{p.get('name','')}|{p.get('spec','')}|{p.get('remark','')}"
                    self.cache.set("extract", cache_key, item)
        
        for i, r in enumerate(results):
            if r is None:
                results[i] = {}
        
        return results
    
    def _parse_json_response(self, response: str) -> Any:
        """解析JSON响应（增强版：支持修复不完整JSON）"""
        if not response:
            return None
        
        # 尝试直接解析
        try:
            return json.loads(response)
        except json.JSONDecodeError:
            pass
        
        # 尝试提取JSON部分
        try:
            # 找到第一个 { 或 [
            start = -1
            for i, c in enumerate(response):
                if c in '{[':
                    start = i
                    break
            
            if start >= 0:
                # 找到匹配的结束符
                bracket_count = 0
                end = start
                open_char = response[start]
                close_char = '}' if open_char == '{' else ']'
                
                for i in range(start, len(response)):
                    if response[i] == open_char:
                        bracket_count += 1
                    elif response[i] == close_char:
                        bracket_count -= 1
                        if bracket_count == 0:
                            end = i + 1
                            break
                
                json_str = response[start:end]
                return json.loads(json_str)
        except json.JSONDecodeError as e:
            # JSON可能被截断了，尝试修复
            logger.warning(f"JSON解析失败（可能被截断）: {e}")
            try:
                # 对于被截断的JSON，尝试补全最外层的结构
                if start >= 0 and open_char == '{':
                    # 找到最后一个完整的字段
                    json_str = response[start:].rstrip()
                    # 如果以逗号结尾，移除它
                    if json_str.endswith(','):
                        json_str = json_str[:-1]
                    # 补全所有未闭合的括号
                    opening_count = json_str.count('{') + json_str.count('[')
                    closing_count = json_str.count('}') + json_str.count(']')
                    if opening_count > closing_count:
                        # 简单补全：先闭合数组，再闭合对象
                        array_count = json_str.count('[')
                        obj_count = json_str.count('{')
                        array_closed = json_str.count(']')
                        obj_closed = json_str.count('}')
                        json_str += ']' * (array_count - array_closed)
                        json_str += '}' * (obj_count - obj_closed)
                    return json.loads(json_str)
            except Exception as fix_error:
                logger.warning(f"尝试修复JSON失败: {fix_error}")
        except Exception as e:
            logger.warning(f"JSON解析失败: {e}")
        
        return None


# ============================================
# 通义千问实现
# ============================================
class QwenProvider(LLMProvider):
    """通义千问LLM提供者（使用OpenAI兼容模式）"""
    
    def __init__(self, api_key: str = None, model: str = "qwen-turbo", api_url: str = None):
        super().__init__()
        self.api_key = api_key or os.environ.get("DASHSCOPE_API_KEY", "")
        self.model = model  # qwen-turbo 最便宜, qwen-plus 更强
        self.api_url = api_url or os.environ.get(
            "DASHSCOPE_API_URL",
            "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions"
        )
    
    def _call_api(self, prompt: str) -> str:
        """调用通义千问API（OpenAI兼容格式，带重试）"""
        if not self.api_key:
            logger.error("未配置通义千问API Key")
            return ""
        
        import requests
        from requests.adapters import HTTPAdapter
        from urllib3.util.retry import Retry
        
        headers = {
            "Authorization": f"Bearer {self.api_key}",
            "Content-Type": "application/json"
        }
        
        # 使用OpenAI兼容格式
        data = {
            "model": self.model,
            "messages": [
                {"role": "system", "content": "你是一个专业的电气工程检点助手，请严格按要求的JSON格式返回结果。"},
                {"role": "user", "content": prompt}
            ],
            "temperature": 0.0,  # 使用0温度，尽量保证结果稳定可复现
            "max_tokens": 4000  # 增加到4000以支持更长的规则列表
        }
        
        # 配置重试策略
        retry_strategy = Retry(
            total=5,  # 总共重试5次
            backoff_factor=2,  # 指数退避：2s, 4s, 8s...
            status_forcelist=[429, 500, 502, 503, 504],  # 需要重试的HTTP状态码
            allowed_methods=["POST"]
        )
        
        session = requests.Session()
        adapter = HTTPAdapter(max_retries=retry_strategy, pool_connections=10, pool_maxsize=10)
        session.mount("https://", adapter)
        session.mount("http://", adapter)
        
        max_attempts = 3  # 对于SSL错误，手动重试3次
        for attempt in range(max_attempts):
            try:
                response = session.post(
                    self.api_url, 
                    headers=headers, 
                    json=data, 
                    timeout=90,  # 增加超时到90秒
                    verify=True  # 启用SSL验证
                )
                response.raise_for_status()
                
                result = response.json()
                
                # OpenAI兼容格式的返回
                if "choices" in result and len(result["choices"]) > 0:
                    choice = result["choices"][0]
                    content = choice.get("message", {}).get("content", "")
                    finish_reason = choice.get("finish_reason", "unknown")
                    
                    # 记录完成原因
                    logger.info(f"LLM响应完成，原因: {finish_reason}, 长度: {len(content)} 字符")
                    
                    # 检查是否因为长度限制被截断
                    if finish_reason == "length":
                        logger.warning(f"⚠️ LLM响应因达到token限制被截断！建议增加max_tokens或简化输入")
                    
                    return content
                
                logger.warning(f"通义千问返回格式异常: {result}")
                return ""
                
            except (requests.exceptions.SSLError, requests.exceptions.ConnectionError) as e:
                # SSL错误或连接错误，尝试重试
                if attempt < max_attempts - 1:
                    wait_time = (attempt + 1) * 2  # 递增等待时间：2秒、4秒
                    logger.warning(f"通义千问API调用遇到网络问题 (尝试 {attempt + 1}/{max_attempts})，{wait_time}秒后重试: {str(e)[:100]}")
                    import time
                    time.sleep(wait_time)
                    # 重新创建session，避免连接池问题
                    session = requests.Session()
                    adapter = HTTPAdapter(max_retries=retry_strategy, pool_connections=10, pool_maxsize=10)
                    session.mount("https://", adapter)
                    session.mount("http://", adapter)
                    continue
                else:
                    logger.error(f"通义千问API调用失败（已重试{max_attempts}次）: {str(e)[:200]}")
                    logger.info("建议检查网络连接或尝试稍后再试")
                    return ""
                    
            except requests.exceptions.Timeout as e:
                logger.error(f"通义千问API调用超时: {e}")
                return ""
                
            except requests.exceptions.HTTPError as e:
                # HTTP错误（4xx, 5xx）
                logger.exception(f"通义千问API返回错误: {e}")
                try:
                    if hasattr(e, 'response') and e.response is not None:
                        logger.error(f"响应状态码: {e.response.status_code}")
                        logger.error(f"响应内容: {e.response.text[:500]}")
                except:
                    pass
                return ""
                
            except Exception as e:
                logger.exception(f"通义千问API调用失败: {e}")
                return ""
        
        return ""


# ============================================
# OpenAI兼容实现（备用）
# ============================================
class OpenAIProvider(LLMProvider):
    """OpenAI兼容的LLM提供者"""
    
    def __init__(self, api_key: str = None, model: str = "gpt-4o-mini", base_url: str = None):
        super().__init__()
        self.api_key = api_key or os.environ.get("OPENAI_API_KEY", "")
        self.model = model
        self.base_url = base_url or "https://api.openai.com/v1"
    
    def _call_api(self, prompt: str) -> str:
        if not self.api_key:
            logger.error("未配置OpenAI API Key")
            return ""
        
        try:
            import requests
            
            headers = {
                "Authorization": f"Bearer {self.api_key}",
                "Content-Type": "application/json"
            }
            
            data = {
                "model": self.model,
                "messages": [
                    {"role": "system", "content": "你是一个专业的电气工程检点助手，请严格按要求的JSON格式返回结果。"},
                    {"role": "user", "content": prompt}
                ],
                "temperature": 0.0,
                "max_tokens": 2000
            }
            
            response = requests.post(
                f"{self.base_url}/chat/completions",
                headers=headers,
                json=data,
                timeout=30
            )
            response.raise_for_status()
            
            result = response.json()
            return result.get("choices", [{}])[0].get("message", {}).get("content", "")
            
        except Exception as e:
            logger.exception(f"OpenAI API调用失败: {e}")
            return ""


# ============================================
# 本地回退实现（无LLM时使用）
# ============================================
class LocalFallbackProvider(LLMProvider):
    """本地回退实现，不调用API"""
    
    def _call_api(self, prompt: str) -> str:
        return ""
    
    def parse_semantic(self, content: str) -> Dict:
        """基于规则的简单解析"""
        from backend.core.checklist_engine import PRODUCT_KEYWORDS, ATTR_PATTERNS
        
        result = {
            "target_product": None,
            "target_keywords": [],
            "checks": [],
            "need_manual": True,
            "manual_reason": "使用本地规则解析"
        }
        
        # 识别产品
        for product, keywords in PRODUCT_KEYWORDS.items():
            for kw in keywords:
                if kw in content:
                    result["target_product"] = product
                    result["target_keywords"] = keywords
                    result["need_manual"] = False
                    break
            if result["target_product"]:
                break
        
        # 识别属性
        for attr_name, attr_config in ATTR_PATTERNS.items():
            keywords = attr_config.get("keywords", [])
            for kw in keywords:
                if kw.upper() in content.upper():
                    result["checks"].append({
                        "attribute": attr_name,
                        "expected_values": [kw],
                        "check_type": "enum",
                        "description": ""
                    })
                    break
        
        return result
    
    def extract_attributes(self, name: str, spec: str, remark: str = "") -> Dict:
        """基于规则的属性提取"""
        import re
        
        full_text = f"{name} {spec} {remark}"
        result = {
            "product_type": None,
            "model": None,
            "voltage": None,
            "current": None,
            "poles": None,
            "features": []
        }
        
        # 极数
        poles_match = re.search(r'(\d)[Pp极]', full_text)
        if poles_match:
            result["poles"] = f"{poles_match.group(1)}P"
        
        # 电流
        current_match = re.search(r'(\d+)\s*[Aa]', full_text)
        if current_match:
            result["current"] = f"{current_match.group(1)}A"
        
        # 电压
        voltage_match = re.search(r'(\d+(?:\.\d+)?)\s*[Kk]?[Vv]', full_text)
        if voltage_match:
            result["voltage"] = voltage_match.group(0)
        
        # 特性
        features_keywords = ["欠压", "分励", "瞬时", "延时", "漏电", "过载"]
        for kw in features_keywords:
            if kw in full_text:
                result["features"].append(kw)
        
        return result


# ============================================
# 工厂函数
# ============================================
def get_llm_provider(provider_type: str = "qwen", **kwargs) -> LLMProvider:
    """获取LLM提供者实例"""
    providers = {
        "qwen": QwenProvider,
        "openai": OpenAIProvider,
        "local": LocalFallbackProvider
    }
    
    provider_class = providers.get(provider_type, LocalFallbackProvider)
    return provider_class(**kwargs)
