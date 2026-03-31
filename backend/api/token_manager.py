"""
Token 管理模块
- 许可证验证（License）
- 动态获取 clientKey / clientSecret
- 从 OAuth2 服务器获取 token
- 自动缓存、自动续期
- 提供 FastAPI 依赖项用于接口鉴权
"""

import os
import time
import json
import logging
import threading
import base64
import requests
from fastapi import Request, HTTPException
from backend.config.runtime_config import get_app_env, get_runtime_config

# 禁用 SSL 警告（仅在测试环境）
import urllib3
urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

logger = logging.getLogger("uvicorn.error")

# ==================== 环境配置 ====================
# 通过环境变量 APP_ENV 切换环境，默认 test
# APP_ENV=test | production
APP_ENV = get_app_env()

# SSL 验证开关：测试环境默认关闭，生产环境默认开启
# 可通过环境变量 VERIFY_SSL=true|false 覆盖
if "VERIFY_SSL" not in os.environ:
    VERIFY_SSL = APP_ENV == "production"
else:
    VERIFY_SSL = os.environ.get("VERIFY_SSL", "true").lower() == "true"

# 代理配置：从环境变量或系统设置读取
HTTP_PROXY = os.environ.get("HTTP_PROXY") or os.environ.get("http_proxy")
HTTPS_PROXY = os.environ.get("HTTPS_PROXY") or os.environ.get("https_proxy")

def _get_session() -> requests.Session:
    """
    创建并配置 requests Session（重用连接，提高性能）
    """
    session = requests.Session()
    
    # 配置代理
    if HTTP_PROXY or HTTPS_PROXY:
        proxies = {}
        if HTTP_PROXY:
            proxies["http"] = HTTP_PROXY
        if HTTPS_PROXY:
            proxies["https"] = HTTPS_PROXY
        session.proxies.update(proxies)
        logger.info(f"使用代理: {proxies}")
    
    # SSL 配置
    session.verify = VERIFY_SSL
    
    # 连接池配置（重用连接）
    adapter = requests.adapters.HTTPAdapter(
        pool_connections=10,
        pool_maxsize=10,
        max_retries=3,
    )
    session.mount("http://", adapter)
    session.mount("https://", adapter)
    
    return session

# 全局 session（重用 TCP 连接）
_session = _get_session()

def _load_env_config() -> dict:
    """加载当前运行时的环境配置"""
    try:
        return get_runtime_config()
    except Exception as e:
        logger.error("加载环境配置失败: %s", e)
        raise RuntimeError(f"加载环境配置失败: {e}") from e

_env_cfg = _load_env_config()
LICENSE_URL = _env_cfg["license_url"]
CLIENT_SECRET_URL = _env_cfg["client_secret_url"]
TOKEN_URL = _env_cfg["token_url"]

# 鉴权开关：true=启用鉴权校验，false=跳过所有鉴权（许可证+Token）
# 可通过环境变量 AUTH_ENABLED 覆盖，优先级：环境变量 > 运行时配置文件
if "AUTH_ENABLED" in os.environ:
    AUTH_ENABLED = os.environ.get("AUTH_ENABLED", "true").lower() == "true"
else:
    AUTH_ENABLED = _env_cfg.get("auth_enabled", True)

logger.info("当前运行环境: %s", APP_ENV)
logger.info("鉴权校验开关: %s", "启用" if AUTH_ENABLED else "关闭")
logger.info("许可证验证地址: %s", LICENSE_URL)
logger.info("客户端密钥获取地址: %s", CLIENT_SECRET_URL)
logger.info("Token 生成地址: %s", TOKEN_URL)

# token 提前刷新的缓冲时间（秒），避免在临界点使用过期 token
REFRESH_BUFFER_SECONDS = 300  # 5 分钟


class TokenManager:
    """单例 Token 管理器，线程安全"""

    _instance = None
    _lock = threading.Lock()

    def __new__(cls):
        if cls._instance is None:
            with cls._lock:
                if cls._instance is None:
                    cls._instance = super().__new__(cls)
                    cls._instance._initialized = False
        return cls._instance

    def __init__(self):
        if self._initialized:
            return
        self._token: str | None = None
        self._expires_at: float = 0  # Unix 时间戳
        self._token_lock = threading.Lock()
        self._client_key: str | None = None
        self._client_secret: str | None = None
        self._client_credentials_time: float = 0  # clientKey 获取时间
        self._license_verified: bool = False
        self._license_error: str | None = None  # 许可证校验失败的错误信息
        self._license_json_str: str | None = None  # 缓存前端传来的许可证 JSON
        self._initialized = True

    # ==================== 许可证验证 ====================

    def verify_license(self, license_json_str: str) -> bool:
        """
        验证软件许可证（接收前端传来的许可证 JSON）。
        1. 解析 license_json_str, 加上 apiName 字段
        2. POST 到许可证验证接口
        3. 返回 True 表示通过，False 表示失败（同时记录错误信息）
        :param license_json_str: 前端传来的许可证 JSON 字符串
        """
        try:
            # 缓存许可证 JSON（用于后续获取 ticket）
            self._license_json_str = license_json_str
            
            license_data = json.loads(license_json_str)
            license_data["apiName"] = "getReplaceModelV6"

            logger.info("正在验证软件许可证... (SSL验证: %s)", VERIFY_SSL)
            resp = _session.post(
                LICENSE_URL,
                json=license_data,
                headers={"Content-Type": "application/json"},
                timeout=30,
            )
            resp.raise_for_status()
            body = resp.json()

            msg = body.get("msg", "")
            if msg:
                # msg 不为空 → 校验失败
                self._license_verified = False
                self._license_error = f"许可证验证失败: {msg}"
                logger.error(self._license_error)
                return False

            self._license_verified = True
            self._license_error = None
            logger.info("许可证验证通过")
            return True

        except requests.RequestException as e:
            self._license_verified = False
            self._license_error = f"许可证验证请求失败: {e}"
            logger.error(self._license_error)
            return False
        except Exception as e:
            self._license_verified = False
            self._license_error = f"许可证验证异常: {e}"
            logger.error(self._license_error)
            return False

    # ==================== 动态获取 clientKey / clientSecret ====================

    def _fetch_client_credentials(self) -> tuple[str, str]:
        """
        用 ticket 调用 generateClientSecret 接口获取 clientKey 和 clientSecret。
        返回 (clientKey, clientSecret)
        """
        if not self._license_json_str:
            raise RuntimeError("许可证 JSON 未设置，请先验证许可证")
        
        license_data = json.loads(self._license_json_str)
        ticket = license_data["ticket"]

        logger.info("正在获取客户端凭证 (clientKey/clientSecret)...")
        logger.info(f"Ticket 长度: {len(ticket)} 字符")
        logger.info(f"Ticket (前50位): {ticket[:50]}...")
        
        request_body = {"type": "2", "ticket": ticket}
        
        resp = _session.post(
            CLIENT_SECRET_URL,
            json=request_body,
            headers={"Content-Type": "application/json"},
            timeout=30,
        )
        resp.raise_for_status()
        body = resp.json()
        
        logger.info(f"获取客户端凭证响应: code={body.get('code')}, msg={body.get('msg')}")

        if body.get("code") != 200:
            raise RuntimeError(f"获取客户端凭证失败: {body.get('msg', '未知错误')}")

        data = body.get("data", {})
        client_key = data.get("clientKey")
        client_secret = data.get("clientSecret")

        if not client_key or not client_secret:
            raise RuntimeError(f"获取客户端凭证返回数据不完整: {data}")

        self._client_key = client_key
        self._client_secret = client_secret
        logger.info("客户端凭证获取成功, clientKey: %s", client_key)
        return client_key, client_secret

    def _ensure_client_credentials(self) -> tuple[str, str]:
        """确保已获取 clientKey / clientSecret（懒加载 + 缓存）"""
        if self._client_key and self._client_secret:
            return self._client_key, self._client_secret
        return self._fetch_client_credentials()

    # ==================== JWT 解码 ====================

    @staticmethod
    def _decode_jwt_payload(token: str) -> dict:
        """解码 JWT payload（不验证签名，仅提取过期时间等信息）"""
        try:
            parts = token.split(".")
            if len(parts) != 3:
                return {}
            payload_b64 = parts[1]
            # 补齐 base64 padding
            padding = 4 - len(payload_b64) % 4
            if padding != 4:
                payload_b64 += "=" * padding
            payload_bytes = base64.urlsafe_b64decode(payload_b64)
            return json.loads(payload_bytes)
        except Exception:
            return {}

    # ==================== Token 获取 ====================

    def _fetch_token(self) -> str:
        """从 OAuth2 服务器获取新 token"""
        # 前置检查：许可证必须已通过
        if not self._license_verified:
            if not self.verify_license():
                raise RuntimeError(self._license_error or "许可证验证未通过，无法获取 Token")

        # 获取/确保 clientKey 和 clientSecret
        client_key, client_secret = self._ensure_client_credentials()
        
        # 从许可证 JSON 中提取 ticket
        if not self._license_json_str:
            raise RuntimeError("许可证 JSON 未设置，无法获取 ticket")
        
        license_data = json.loads(self._license_json_str)
        ticket = license_data["ticket"]

        try:
            request_body = {
                "clientKey": client_key,
                "clientSecret": client_secret,
                "ticket": ticket,
            }
            logger.info(f"正在请求 Token...")
            logger.info(f"Request URL: {TOKEN_URL}")
            logger.info(f"Request clientKey: {client_key}")
            logger.info(f"Request clientSecret: {client_secret[:20]}...") # 只显示前20个字符
            logger.info(f"Request ticket: {ticket[:50]}...") # 只显示前50个字符
            
            resp = _session.post(
                TOKEN_URL,
                json=request_body,
                headers={"Content-Type": "application/json"},
                timeout=30,
            )
            resp.raise_for_status()
            body = resp.json()
            
            logger.info(f"Token 响应: code={body.get('code')}, msg={body.get('msg')}")

            if body.get("code") != 200:
                error_msg = body.get('msg', '未知错误')
                logger.error(f"Token 获取失败：{error_msg}")
                logger.error(f"响应详情: {body}")
                
                # 如果是 ticket 相关错误，清空 clientKey/clientSecret 缓存
                if "ticket" in error_msg.lower() or "invalid" in error_msg.lower():
                    logger.warning("检测到凭证失效，清空缓存")
                    self._client_key = None
                    self._client_secret = None
                
                raise RuntimeError(f"获取 token 失败: {error_msg}")

            token = body["data"]
            # 从 JWT 中提取过期时间
            payload = self._decode_jwt_payload(token)
            exp = payload.get("exp", 0)
            if exp:
                self._expires_at = exp
            else:
                # 如果无法解析 exp，默认 2 小时后过期
                self._expires_at = time.time() + 7200

            logger.info("Token 获取成功，过期时间: %s", time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(self._expires_at)))
            return token

        except requests.RequestException as e:
            logger.error("请求 token 服务器失败: %s", e)
            raise RuntimeError(f"请求 token 服务器失败: {e}") from e

    def get_token(self, force_refresh: bool = False) -> str:
        """
        获取有效 token（自动刷新）
        :param force_refresh: 强制刷新
        :return: token 字符串
        """
        with self._token_lock:
            now = time.time()
            if (
                force_refresh
                or self._token is None
                or now >= self._expires_at - REFRESH_BUFFER_SECONDS
            ):
                self._token = self._fetch_token()
            return self._token

    def is_valid_token(self, token: str) -> bool:
        """
        验证传入的 token 是否有效
        - 必须与服务器缓存的token完全一致（防止伪造）
        - 检查是否过期
        """
        if not token:
            return False

        # 许可证未通过时，所有 token 均无效
        if not self._license_verified:
            logger.warning("许可证未验证通过，拒绝所有请求")
            return False

        # 关键安全检查：token必须与我们从OAuth2服务器获取并缓存的token完全一致
        if token != self._token:
            logger.warning("收到与缓存不匹配的token，可能是伪造的")
            return False

        # 再次检查过期时间（双重保险）
        payload = self._decode_jwt_payload(token)
        exp = payload.get("exp", 0)
        if exp and time.time() >= exp:
            logger.warning("Token已过期")
            return False

        # 验证clientKey（三重保险）
        payload_sub = payload.get("sub", "")
        if payload_sub != self._client_key:
            logger.warning(f"Token的clientKey不匹配: {payload_sub} != {self._client_key}")
            return False

        return True

    @property
    def tenant_id(self) -> "str | None":
        """从许可证JSON中提取tenantID（小写），兼容 tenantID/tenantId。"""
        if not self._license_json_str:
            return None
        try:
            license_data = json.loads(self._license_json_str)
            tid = (
                license_data.get("tenantID")
                or license_data.get("tenantId")
                or license_data.get("tenant_id")
                or ""
            )
            return tid.lower() if tid else None
        except Exception:
            return None

    @property
    def member_id(self) -> "str | None":
        """从许可证JSON中提取memberID（小写），兼容 memberID/memberId。"""
        if not self._license_json_str:
            return None
        try:
            license_data = json.loads(self._license_json_str)
            mid = (
                license_data.get("memberID")
                or license_data.get("memberId")
                or license_data.get("member_id")
                or ""
            )
            return mid.lower() if mid else None
        except Exception:
            return None

    @property
    def license_ok(self) -> bool:
        """许可证是否校验通过"""
        return self._license_verified

    @property
    def license_error_msg(self) -> str | None:
        """许可证校验失败的错误信息"""
        return self._license_error

    @property
    def token(self) -> str:
        return self.get_token()


# 全局单例
token_manager = TokenManager()


# ==================== FastAPI 鉴权依赖 ====================

# 不需要鉴权的路径白名单（前缀匹配）
# ⚠️ 注意：使用前缀匹配，不要添加会匹配过多路径的前缀如 "/easydata/"
AUTH_WHITELIST = [
    "/easydata/api/token",       # 获取 token 的接口本身不需要鉴权
    "/easydata/api/license",     # 许可证验证接口不需要鉴权
    "/easydata/static",          # 静态资源
    "/docs",                     # FastAPI 文档
    "/openapi.json",             # OpenAPI schema
]


def is_path_whitelisted(path: str) -> bool:
    """检查请求路径是否在白名单中"""
    # 首页精确匹配
    if path == "/easydata/" or path == "/easydata" or path == "/":
        return True
    # 检点页面
    if path == "/easydata/checklist":
        return True
    # 报价BOM校验页面及API
    if path == "/easydata/quotation-check":
        return True
    if path.startswith("/easydata/api/quotation/"):
        return True
    # Token演示页面
    if path == "/easydata/token-demo":
        return True
    for prefix in AUTH_WHITELIST:
        if path.startswith(prefix):
            return True
    return False


async def verify_token(request: Request):
    """
    FastAPI 中间件：验证请求携带的 Bearer Token
    用法：在需要鉴权的路由上添加 Depends(verify_token)
    """
    auth_header = request.headers.get("Authorization", "")
    if not auth_header.startswith("Bearer "):
        raise HTTPException(status_code=401, detail="缺少有效的 Authorization 头，格式: Bearer <token>")

    token = auth_header[7:]  # 去掉 "Bearer " 前缀
    if not token_manager.is_valid_token(token):
        raise HTTPException(status_code=401, detail="Token 无效或已过期，请重新获取")
