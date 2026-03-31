"""
元件语义解析API客户端
调用 ElementSemanticFC 接口，根据型号规格获取元件详细参数
"""
import re
import requests
import hashlib
import json
import os
import logging
import time
from typing import Dict, Any, Optional, List, Union
from urllib.parse import quote

logger = logging.getLogger("uvicorn.error")

# ============================================
# 缓存管理器 - 减少重复API调用
# ============================================
class ElementAPICache:
    """元件API调用结果缓存"""
    
    def __init__(self, cache_file: str = "element_api_cache.json"):
        self.cache_file = cache_file
        self.cache = self._load_cache()
    
    def _load_cache(self) -> Dict:
        if os.path.exists(self.cache_file):
            try:
                with open(self.cache_file, 'r', encoding='utf-8') as f:
                    return json.load(f)
            except:
                return {}
        return {}
    
    def _save_cache(self):
        try:
            with open(self.cache_file, 'w', encoding='utf-8') as f:
                json.dump(self.cache, f, ensure_ascii=False, indent=2)
        except Exception as e:
            logger.warning(f"缓存保存失败: {e}")
    
    def get_key(self, model: str) -> str:
        return hashlib.md5(model.strip().encode()).hexdigest()
    
    def get(self, model: str) -> Optional[Dict]:
        key = self.get_key(model)
        cached = self.cache.get(key)
        if cached:
            # 30天过期
            if time.time() - cached.get("_ts", 0) < 30 * 86400:
                return cached.get("data")
        return None
    
    def set(self, model: str, data: Dict):
        key = self.get_key(model)
        self.cache[key] = {"data": data, "_ts": time.time()}
        self._save_cache()


class ElementSemanticAPI:
    """
    元件语义解析API客户端
    调用外部接口解析型号规格，获取元件详细参数
    """
    
    BASE_URL = "http://function4test.dhub.com.cn/ElementSemanticFC/ElementSemanticEx"
    
    def __init__(self, use_cache: bool = True, timeout: int = 10):
        self.timeout = timeout
        self.cache = ElementAPICache() if use_cache else None
    
    def parse_model(self, model: str, name: str = "") -> Optional[Dict]:
        """
        解析单个型号规格
        
        Args:
            model: 型号规格字符串，如 "MT32 H1 4P F"
            name: 元件名称，可拼接到型号中增强识别
            
        Returns:
            解析结果字典，包含 type, Items (属性列表) 等
            失败返回 None
        """
        if not model or not model.strip():
            return None
        
        # 拼接名称和型号（增强识别率）
        query = f"{model.strip()}"
        if name and name.strip():
            query = f"{model.strip()} {name.strip()}"
        
        # 检查缓存
        if self.cache:
            cached = self.cache.get(query)
            if cached is not None:
                logger.debug(f"[ElementAPI] 缓存命中: {query}")
                return cached
        
        try:
            params = {"model": query}
            response = requests.get(
                self.BASE_URL,
                params=params,
                timeout=self.timeout
            )
            
            if response.status_code == 200:
                data = response.json()
                logger.info(f"[ElementAPI] 请求成功: {data}")
                # 缓存结果
                if self.cache and data:
                    self.cache.set(query, data)
                return data
            else:
                logger.warning(f"[ElementAPI] 请求失败 status={response.status_code}: {query}")
                return None
                
        except requests.exceptions.Timeout:
            logger.info(f"[ElementAPI] 请求超时: {query}")
            logger.warning(f"[ElementAPI] 请求超时: {query}")
            return None
        except Exception as e:
            logger.warning(f"[ElementAPI] 请求异常: {query}, error={e}")
            return None
    
    def parse_models_batch(self, items: List[Dict[str, str]], delay: float = 0.1) -> List[Optional[Dict]]:
        """
        批量解析型号规格
        
        Args:
            items: [{"name": "框架断路器", "model": "MT32 H1 4P F"}, ...]
            delay: 每次请求间隔（秒），避免请求过快
            
        Returns:
            对应的解析结果列表
        """
        results = []
        for i, item in enumerate(items):
            name = item.get("name", "")
            model = item.get("model", "")
            result = self.parse_model(model, name)
            results.append(result)
            
            # 避免请求过快（仅对非缓存命中的请求）
            if delay > 0 and i < len(items) - 1:
                time.sleep(delay)
        
        return results
    
    @staticmethod
    def _parse_numeric(value: str) -> Optional[float]:
        """
        从属性值字符串中提取数值，支持单位后缀
        
        Examples:
            "630A" -> 630.0
            "12kV" -> 12.0
            "25kA" -> 25.0
            "200/5" -> 200.0 (取第一个数字)
            "1250" -> 1250.0
            "0.5S级" -> 0.5
        """
        if not value:
            return None
        value = str(value).strip()
        # 尝试直接数字
        match = re.search(r'([\d.]+)', value)
        if match:
            try:
                return float(match.group(1))
            except ValueError:
                return None
        return None
    
    @staticmethod
    def _parse_ratio(value: str) -> Optional[tuple]:
        """
        解析变比类字符串，如 "200/5" -> (200.0, 5.0), "10/0.1" -> (10.0, 0.1)
        """
        if not value:
            return None
        value = str(value).strip()
        match = re.search(r'([\d.]+)\s*/\s*([\d.]+)', value)
        if match:
            try:
                return (float(match.group(1)), float(match.group(2)))
            except ValueError:
                return None
        return None
    
    @staticmethod
    def extract_params(api_result: Dict) -> Dict[str, Any]:
        """
        从API返回结果中提取关键参数
        
        支持的设备类型:
        - 断路器(框架/塑壳/真空): rated_current, rated_voltage, breaking_capacity, poles
        - 电流互感器(CT): ct_primary_current, ct_secondary_current, ct_ratio
        - 电压互感器(PT): pt_rated_voltage, pt_ratio, pt_primary_voltage, pt_secondary_voltage
        - 避雷器: arrester_rated_voltage, arrester_residual_voltage
        - 保护装置: protection_type
        - 接触器/接地开关: rated_current, rated_voltage
        
        Args:
            api_result: API返回的完整结果
            
        Returns:
            标准化的参数字典
        """
        if not api_result:
            return {}
        
        params = {
            "type": api_result.get("type", ""),           # 元件类型
            "type2": api_result.get("type2", ""),          # 二级类型
            "factory": api_result.get("factoryName", ""),  # 厂家
            "full_name": api_result.get("SFullName", ""),  # 全名
            "model": api_result.get("model", ""),          # 原始型号
            "real_model": api_result.get("RealModel", ""), # 实际匹配型号
            "is_ai": api_result.get("isAI", False),        # 是否AI识别
            "properties": {},                              # 属性字典
            "raw_items": [],                               # 原始属性列表
        }
        
        # 提取Items中的属性
        items = api_result.get("Items", [])
        for item in items:
            prop_name = item.get("propName", "")
            prop_value = item.get("oName", "")
            if prop_name and prop_value:
                params["properties"][prop_name] = prop_value
                params["raw_items"].append({"name": prop_name, "value": prop_value})
        
        # 提取关键电气参数（标准化）
        props = params["properties"]
        device_type = params["type"]
        
        # ===== 通用参数 =====
        # 额定电流
        for key in ["额定电流", "额定持续电流", "壳架电流"]:
            if key in props:
                params["rated_current"] = props[key]
                # 提取数值
                num = ElementSemanticAPI._parse_numeric(props[key])
                if num is not None:
                    params["rated_current_value"] = num
                break
        
        # 额定电压
        for key in ["额定电压", "额定绝缘电压"]:
            if key in props:
                params["rated_voltage"] = props[key]
                num = ElementSemanticAPI._parse_numeric(props[key])
                if num is not None:
                    params["rated_voltage_value"] = num
                break
        
        # 极数
        for key in ["极数", "级数"]:
            if key in props:
                params["poles"] = props[key]
                break
        
        # 分断能力
        for key in ["额定极限短路分断能力", "分断能力", "短路分断能力"]:
            if key in props:
                params["breaking_capacity"] = props[key]
                num = ElementSemanticAPI._parse_numeric(props[key])
                if num is not None:
                    params["breaking_capacity_value"] = num
                break
        
        # ===== 电流互感器(CT)专用参数 =====
        if device_type == "电流互感器" or "互感器" in device_type:
            # 一次电流
            for key in ["一次电流", "额定一次电流"]:
                if key in props:
                    params["ct_primary_current"] = props[key]
                    num = ElementSemanticAPI._parse_numeric(props[key])
                    if num is not None:
                        params["ct_primary_current_value"] = num
                    break
            
            # 二次电流
            for key in ["二次电流", "额定二次电流"]:
                if key in props:
                    params["ct_secondary_current"] = props[key]
                    num = ElementSemanticAPI._parse_numeric(props[key])
                    if num is not None:
                        params["ct_secondary_current_value"] = num
                    break
            
            # 计算CT变比
            if "ct_primary_current_value" in params and "ct_secondary_current_value" in params:
                if params["ct_secondary_current_value"] > 0:
                    params["ct_ratio"] = params["ct_primary_current_value"] / params["ct_secondary_current_value"]
                    params["ct_ratio_str"] = f"{int(params['ct_primary_current_value'])}/{int(params['ct_secondary_current_value'])}"
            
            # 精度等级
            for key in ["精度等级", "准确级", "准确度等级"]:
                if key in props:
                    params["accuracy_class"] = props[key]
                    break
        
        # ===== 电压互感器(PT)专用参数 =====
        if device_type == "电压互感器":
            # PT额定电压 (一次侧)
            if "额定电压" in props:
                params["pt_rated_voltage"] = props["额定电压"]
                num = ElementSemanticAPI._parse_numeric(props["额定电压"])
                if num is not None:
                    params["pt_rated_voltage_value"] = num
            
            # PT变比/规格 (如 10/0.1)
            for key in ["规格", "变比", "额定变比"]:
                if key in props:
                    params["pt_ratio_str"] = props[key]
                    ratio = ElementSemanticAPI._parse_ratio(props[key])
                    if ratio:
                        params["pt_primary_voltage"] = ratio[0]
                        params["pt_secondary_voltage"] = ratio[1]
                        if ratio[1] > 0:
                            params["pt_ratio"] = ratio[0] / ratio[1]
                    break
            
            # 精度等级
            for key in ["精度等级", "准确级"]:
                if key in props:
                    params["accuracy_class"] = props[key]
                    break
        
        # ===== 避雷器专用参数 =====
        if device_type == "避雷器" or "避雷" in device_type:
            for key in ["避雷器额定电压", "额定电压"]:
                if key in props:
                    params["arrester_rated_voltage"] = props[key]
                    num = ElementSemanticAPI._parse_numeric(props[key])
                    if num is not None:
                        params["arrester_rated_voltage_value"] = num
                    break
            
            for key in ["雷电冲击电流下残压", "残压"]:
                if key in props:
                    params["arrester_residual_voltage"] = props[key]
                    num = ElementSemanticAPI._parse_numeric(props[key])
                    if num is not None:
                        params["arrester_residual_voltage_value"] = num
                    break
        
        # ===== 保护装置专用参数 =====
        if device_type in ["保护装置与其他", "保护装置", "继电保护"]:
            params["protection_device"] = True
            # 产品型号
            for key in ["产品型号", "型号"]:
                if key in props:
                    params["protection_model"] = props[key]
                    break
        
        return params

    @staticmethod
    def get_param_value(api_params: Dict, param_name: str, api_prop_keys: List[str] = None) -> Optional[float]:
        """
        从已解析的api_params中获取指定参数的数值
        
        Args:
            api_params: extract_params()返回的字典
            param_name: 标准参数名，如 rated_current, ct_primary_current
            api_prop_keys: 备用API属性键列表，从properties中查找
            
        Returns:
            数值，未找到返回None
        """
        if not api_params:
            return None
        
        # 1. 先尝试直接获取 xxx_value 形式的已提取数值
        value_key = f"{param_name}_value"
        if value_key in api_params:
            return api_params[value_key]
        
        # 2. 尝试直接获取字符串值并提取数字
        if param_name in api_params:
            val = api_params[param_name]
            if isinstance(val, (int, float)):
                return float(val)
            num = ElementSemanticAPI._parse_numeric(str(val))
            if num is not None:
                return num
        
        # 3. 如果提供了api_prop_keys，从properties中查找
        if api_prop_keys and "properties" in api_params:
            props = api_params["properties"]
            for key in api_prop_keys:
                if key in props:
                    num = ElementSemanticAPI._parse_numeric(props[key])
                    if num is not None:
                        return num
        
        return None


# 模块级实例
_element_api = None

def get_element_api() -> ElementSemanticAPI:
    """获取全局元件API实例"""
    global _element_api
    if _element_api is None:
        _element_api = ElementSemanticAPI()
    return _element_api
