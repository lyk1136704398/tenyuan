from fastapi import FastAPI, APIRouter, UploadFile, File, Form, Depends, Request
from fastapi.responses import HTMLResponse, StreamingResponse, JSONResponse
from fastapi.staticfiles import StaticFiles
import os
import importlib.util
import io
import re
import json
import logging
import math  # 添加math模块用于检查NaN和无穷大
import base64
import pandas as pd
import zipfile
from urllib.parse import quote
from backend.core.excel_processor import process_excel, process_excel_with_config
from backend.config.format_config import save_format_config, load_format_config, list_format_configs, delete_format_config
from backend.utils.oss_config_storage import oss_upload_bom_file
from backend.config.config import DEFAULT_SKIP_KEYWORDS
from backend.core.checklist_engine import auto_checklist
from backend.core.quotation_validator import validate_quotation
from .token_manager import token_manager, verify_token, is_path_whitelisted, AUTH_ENABLED

# BASE_PATH 指向项目根目录
BASE_PATH = os.path.abspath(os.path.join(os.path.dirname(__file__), '../..'))

# =============================
# FastAPI App
# =============================
app = FastAPI()

# =============================
# 静态文件：挂载到 /easydata/static
# =============================
app.mount("/easydata/static", StaticFiles(directory=os.path.join(BASE_PATH, "static")), name="static")

# =============================
# 日志配置
# =============================
LOG_DIR = "logs"
os.makedirs(LOG_DIR, exist_ok=True)
file_handler = logging.FileHandler(os.path.join(LOG_DIR, "error.log"), encoding="utf-8")
file_handler.setLevel(logging.ERROR)
file_handler.setFormatter(logging.Formatter("%(asctime)s [%(levelname)s] %(name)s - %(message)s"))
logger = logging.getLogger("uvicorn.error")
logger.addHandler(file_handler)

STANDARD_TEMPLATE = os.path.join(BASE_PATH, "standard_templates/输出结构.xlsx")

SUPPORTED_EXCEL_SUFFIXES = (".xlsx", ".xls")

def _validate_excel_upload(filename: str, file_content: bytes = None) -> str:
    if not filename:
        raise ValueError("未检测到上传的文件")

    filename_lower = filename.lower()
    if not filename_lower.endswith(SUPPORTED_EXCEL_SUFFIXES):
        raise ValueError(f"不支持的文件格式: {filename}，仅支持 .xlsx 或 .xls 文件")

    if file_content is not None and len(file_content) == 0:
        raise ValueError("上传的文件为空")

    if filename_lower.endswith(".xls") and importlib.util.find_spec("xlrd") is None:
        # 部分文件扩展名为 .xls，但实际内容是 xlsx(zip)；这种情况可用 openpyxl 解析
        is_zip_excel = bool(file_content and len(file_content) >= 4 and file_content[:4] == b"PK\x03\x04")
        if not is_zip_excel:
            raise RuntimeError("当前环境缺少 .xls 解析依赖 xlrd，请安装 xlrd 后重试")

    if file_content is not None and filename_lower.endswith(".xlsx"):
        try:
            with zipfile.ZipFile(io.BytesIO(file_content)):
                pass
        except zipfile.BadZipFile as exc:
            raise ValueError(f"文件 '{filename}' 不是有效的 Excel 文件 (.xlsx)，可能已损坏或格式错误") from exc

    return filename_lower

def _open_excel_file(file_content: bytes, filename: str) -> pd.ExcelFile:
    filename_lower = _validate_excel_upload(filename, file_content)
    is_zip_excel = bool(file_content and len(file_content) >= 4 and file_content[:4] == b"PK\x03\x04")
    engine = "openpyxl" if is_zip_excel else ("openpyxl" if filename_lower.endswith(".xlsx") else "xlrd")

    try:
        return pd.ExcelFile(io.BytesIO(file_content), engine=engine)
    except (ValueError, RuntimeError):
        raise
    except Exception as exc:
        raise ValueError(f"无法读取 Excel 文件 '{filename}'，请确认文件未损坏且为有效的 Excel 文件。内部错误: {str(exc)}") from exc

# =============================
# 全局鉴权中间件
# =============================
@app.middleware("http")
async def auth_middleware(request: Request, call_next):
    """全局鉴权中间件：许可证验证 + Bearer Token验证"""
    # 鉴权开关关闭时，跳过所有鉴权校验
    if not AUTH_ENABLED:
        return await call_next(request)

    path = request.url.path
    
    # OPTIONS请求直接放行
    if request.method == "OPTIONS":
        return await call_next(request)

    # 许可证校验白名单：这些路径在许可证未验证时也可以访问（用于加载前端页面和资源）
    LICENSE_WHITELIST = [
        "/easydata/api/license/verify",    # 许可证验证接口
        "/easydata/api/license/status",    # 许可证状态查询
        "/easydata/static/",               # 静态资源（JS/CSS）
        "/easydata/",                      # 首页
        "/easydata",                       # 首页（无尾部斜杠）
        "/docs",                           # API文档
        "/openapi.json",                   # OpenAPI schema
    ]
    
    # 检查是否在许可证白名单中
    def is_license_whitelisted(p: str) -> bool:
        # 精确匹配
        if p in ["/easydata/", "/easydata", "/", "/docs", "/openapi.json"]:
            return True
        # 前缀匹配
        for prefix in ["/easydata/api/license", "/easydata/static"]:
            if p.startswith(prefix):
                return True
        return False
    
    # ========== 第一步：许可证校验（所有非白名单路径都需要验证） ==========
    if not is_license_whitelisted(path):
        # 检查许可证是否已验证（不再自动验证，由前端控制）
        if not token_manager.license_ok:
            return JSONResponse(
                status_code=403,
                content={"detail": token_manager.license_error_msg or "软件许可证验证未通过，无法访问"},
            )

    # ========== 第二步：Token鉴权（对非白名单路径） ==========
    if not is_path_whitelisted(path):
        auth_header = request.headers.get("Authorization", "")
        if not auth_header.startswith("Bearer "):
            return JSONResponse(
                status_code=401,
                content={"detail": "缺少有效的 Authorization 头，格式: Bearer <token>"},
            )
        token = auth_header[7:]
        if not token_manager.is_valid_token(token):
            return JSONResponse(
                status_code=401,
                content={"detail": "Token 无效或已过期，请重新获取"},
            )
    
    return await call_next(request)


# =============================
# 创建带前缀的 APIRouter
# 所有路由自动加上 /easydata 前缀
# =============================
easydata_router = APIRouter(prefix="/easydata")


# --- 许可证验证接口（无需鉴权） ---
@easydata_router.post("/api/license/verify")
async def verify_license(request: Request):
    """验证软件许可证（接收前端传来的 license JSON）"""
    # 鉴权关闭时跳过许可证服务器验证，但仍缓存 licenseData 以提取 tenantID/memberID
    if not AUTH_ENABLED:
        try:
            body = await request.json()
            license_json_str = body.get("licenseData")
            if license_json_str:
                token_manager._license_json_str = license_json_str
        except Exception:
            pass
        token_manager._license_verified = True
        token_manager._license_error = None
        return {"code": 200, "msg": "", "data": True}

    try:
        # 从请求体中获取 license JSON 字符串
        body = await request.json()
        license_json_str = body.get("licenseData")
        
        if not license_json_str:
            return JSONResponse(
                status_code=400,
                content={"code": 400, "msg": "缺少 licenseData 字段", "data": False},
            )
        
        # 调用 token_manager 验证
        ok = token_manager.verify_license(license_json_str)
        if ok:
            return {"code": 200, "msg": "", "data": True}
        else:
            return JSONResponse(
                status_code=403,
                content={"code": 403, "msg": token_manager.license_error_msg or "许可证验证失败", "data": False},
            )
    except Exception as e:
        logger.exception("许可证验证异常")
        return JSONResponse(status_code=500, content={"detail": f"许可证验证异常: {str(e)}"})


@easydata_router.get("/api/license/status")
async def license_status():
    """查询许可证状态"""
    return {
        "code": 200,
        "data": {
            "verified": token_manager.license_ok,
            "error": token_manager.license_error_msg,
        },
    }


# --- Token 接口（无需鉴权） ---
@easydata_router.post("/api/token")
async def get_token(force_refresh: bool = False):
    """获取访问令牌（从 OAuth2 服务器获取并缓存）"""
    # 鉴权关闭时返回 bypass 占位 token，前端可正常缓存
    if not AUTH_ENABLED:
        return {"code": 200, "msg": "操作成功", "data": "bypass"}

    try:
        token = token_manager.get_token(force_refresh=force_refresh)
        return {"code": 200, "msg": "操作成功", "data": token}
    except Exception as e:
        logger.exception("获取 Token 失败")
        return JSONResponse(status_code=500, content={"detail": f"获取 Token 失败: {str(e)}"})


@easydata_router.get("/api/token/refresh")
async def refresh_token():
    """强制刷新令牌"""
    try:
        token = token_manager.get_token(force_refresh=True)
        return {"code": 200, "msg": "刷新成功", "data": token}
    except Exception as e:
        logger.exception("刷新 Token 失败")
        return JSONResponse(status_code=500, content={"detail": f"刷新 Token 失败: {str(e)}"})

# --- 首页 ---
@easydata_router.get("/", response_class=HTMLResponse)
def index():
    """首页：等待前端传递许可证后再进行验证"""
    # 不再在服务器端预热，让前端负责许可证验证和 Token 获取
    template_path = os.path.join(BASE_PATH, "templates/index.html")
    with open(template_path, encoding="utf-8") as f:
        html_content = f.read()
    # 注入 base 标签，确保相对路径解析正确
    base_tag = '<base href="/easydata/">'
    html_content = html_content.replace("<head>", f"<head>\n    {base_tag}", 1)
    return html_content


# --- Token演示页面 ---
@easydata_router.get("/token-demo", response_class=HTMLResponse)
def token_demo():
    """Token权鉴演示页面"""
    template_path = os.path.join(BASE_PATH, "templates/token-demo.html")
    with open(template_path, encoding="utf-8") as f:
        html_content = f.read()
    base_tag = '<base href="/easydata/">'
    html_content = html_content.replace("<head>", f"<head>\n    {base_tag}", 1)
    return html_content


# --- 上传 ---
@easydata_router.post("/upload")
async def upload(file: UploadFile = File(...), config_name: str = Form(None)):
    try:
        file_content = await file.read()
        _validate_excel_upload(file.filename, file_content)
 
        # 将源文件异步上传到OSS（失败不影响主流程）
        try:
            oss_upload_bom_file(file.filename, file_content)
        except Exception as _oss_err:
            logger.warning("源文件OSS上传失败（不影响处理）: %s", _oss_err)

        client_data = io.BytesIO(file_content)

        if config_name:
            config = load_format_config(config_name)
            if config:
                output_data = process_excel_with_config(client_data, STANDARD_TEMPLATE, config)
            else:
                output_data = process_excel(client_data, STANDARD_TEMPLATE)
        else:
            client_data.seek(0)
            configs = list_format_configs()
            matched_config = None
            for cfg_info in configs:
                cfg = load_format_config(cfg_info["name"])
                if cfg:
                    matched_config = cfg
                    break
            client_data.seek(0)
            if matched_config:
                output_data = process_excel_with_config(client_data, STANDARD_TEMPLATE, matched_config)
            else:
                output_data = process_excel(client_data, STANDARD_TEMPLATE)

        output_filename = f"标准化_{file.filename}"
        encoded_filename = quote(output_filename)
        return StreamingResponse(
            output_data,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename*=UTF-8''{encoded_filename}"},
        )
    except (ValueError, RuntimeError) as e:
        return JSONResponse(status_code=400, content={"detail": str(e)})
    except Exception as e:
        logger.exception("上传/处理 Excel 失败")
        return JSONResponse(status_code=500, content={"detail": f"处理失败: {str(e)}"})


# --- 预览 Excel 文件 ---
@easydata_router.post("/api/preview")
async def preview_excel(file: UploadFile = File(...), sheet_name: str = Form(None)):
    # 检查文件是否已上传
    if not file or not file.filename:
        return JSONResponse(status_code=400, content={"detail": "未检测到上传的文件"})
    
    # 获取文件内容
    file_content = await file.read()
    
    # 检查文件大小（例如限制为 50MB）
    if len(file_content) == 0:
        return JSONResponse(status_code=400, content={"detail": "上传的文件为空"})

    try:
        _validate_excel_upload(file.filename, file_content)
    except (ValueError, RuntimeError) as e:
        return JSONResponse(status_code=400, content={"detail": str(e)})

    try:
        xls = _open_excel_file(file_content, file.filename)
        sheets = xls.sheet_names
        
        # 确定目标工作表
        if not sheet_name:
            target_sheet = sheets[0]  # 默认使用第一个工作表
        elif sheet_name not in sheets:
            return JSONResponse(status_code=400, content={
                "detail": f"指定的工作表 '{sheet_name}' 不存在。可用的工作表: {sheets}"
            })
        else:
            target_sheet = sheet_name

        # 读取前 50 行数据
        df = pd.read_excel(xls, sheet_name=target_sheet, header=None, nrows=50)
        
        # 辅助函数：安全地处理单元格值，确保浮点数合规
        def safe_cell_value(cell):
            if pd.isna(cell):
                return ""
            # 检查是否为浮点数，并处理NaN和无穷大
            if isinstance(cell, float):
                if math.isnan(cell) or math.isinf(cell):
                    return 0  # 替换为0或其他默认值
                return cell
            return str(cell)

        # 将 DataFrame 转换为字符串列表（处理 NaN 值和非法浮点数）
        rows = [
            [safe_cell_value(cell) for cell in row]
            for _, row in df.iterrows()
        ]

        return {
            "filename": file.filename,
            "rows": rows,
            "row_count": len(rows),
            "col_count": len(df.columns),
            "sheets": sheets,
            "current_sheet": target_sheet
        }

    except pd.errors.EmptyDataError:
        return JSONResponse(status_code=400, content={"detail": f"Excel 文件 '{file.filename}' 中没有数据或数据为空"})

    except Exception as e:
        logger.exception("预览文件失败")
        error_msg = str(e)
        if "BadZipFile" in error_msg:
            error_detail = f"文件 '{file.filename}' 不是有效的 .xlsx 文件，可能已损坏或格式错误。"
        else:
            error_detail = f"预览失败: {error_msg}"
        return JSONResponse(status_code=500, content={"detail": error_detail})


# --- 智能Sheet检测 ---
def _safe_text(v):
    """将单元格值转换为安全字符串。"""
    if v is None or (isinstance(v, float) and (math.isnan(v) or math.isinf(v))):
        return ""
    return str(v).strip()


def _is_instruction_like_sheet(sheet_name: str, text_blob: str) -> bool:
    """判断是否是说明/封面类工作表。"""
    hint_words = ["说明", "填表", "注意事项", "封面", "目录", "版本", "修订", "模板说明"]
    name_hit = any(kw in (sheet_name or "") for kw in hint_words)
    text_hit_count = sum(1 for kw in hint_words if kw in text_blob)
    return name_hit or text_hit_count >= 2


def _find_bom_header_candidates(df):
    """查找可能的BOM表头行，返回[(row_num, score)]。row_num为1-based。"""
    core_names = ["元件名称", "元器件名", "物料名称", "产品名称", "名称"]
    spec_words = ["型号", "规格", "型号规格", "规格型号"]
    qty_words = ["数量", "单位"]
    component_tokens = ["元件", "元器件", "物料", "器件"]
    cabinet_summary_tokens = ["柜号", "箱柜名称", "箱柜型号", "箱柜尺寸", "柜名", "箱柜"]

    candidates = []
    for idx, row in df.iterrows():
        cells = [_safe_text(v) for v in row]
        non_empty = [c for c in cells if c]
        if not non_empty:
            continue

        row_text = " ".join(non_empty)
        has_seq = "序号" in row_text or "序" in row_text
        has_name = any(kw in row_text for kw in core_names)
        has_spec = any(kw in row_text for kw in spec_words)
        has_qty = any(kw in row_text for kw in qty_words)
        has_component_signal = any(tok in row_text for tok in component_tokens)
        has_cabinet_summary_signal = any(tok in row_text for tok in cabinet_summary_tokens)
        first_cell = cells[0] if cells else ""
        first_ok = (not first_cell) or ("序" in first_cell)

        # 排除“柜汇总表头”：如 序号/柜号/箱柜名称/箱柜型号/数量，避免误当BOM表头。
        if has_cabinet_summary_signal and not has_component_signal:
            continue

        # 仅当结构像表头时纳入候选，避免将说明行误判为BOM表头。
        if first_ok and ((has_name and has_qty) or (has_seq and has_name and (has_spec or has_qty))):
            score = 0
            if has_seq:
                score += 2
            if has_name:
                score += 3
            if has_spec:
                score += 2
            if has_qty:
                score += 2
            score += min(3, len(non_empty))
            candidates.append((idx + 1, score))

    return candidates


def _count_bom_data_like_rows(df, header_row_1based: int, lookahead: int = 30) -> int:
    """统计表头后方疑似BOM明细行数量。"""
    if not header_row_1based:
        return 0

    header_idx = header_row_1based - 1
    end = min(len(df), header_idx + 1 + lookahead)
    count = 0
    skip_words = ["说明", "注意", "合计", "总计", "汇总"]

    for ridx in range(header_idx + 1, end):
        cells = [_safe_text(v) for v in df.iloc[ridx]]
        non_empty = [c for c in cells if c]
        if len(non_empty) < 2:
            continue

        row_text = " ".join(non_empty)
        if any(kw in row_text for kw in skip_words):
            continue

        # 明细行通常包含序号/名称/数量特征之一，且不是纯说明句。
        has_seq_like = bool(re.match(r"^\d+$", non_empty[0]))
        has_qty_like = any(re.match(r"^\d+(\.\d+)?$", c) for c in non_empty[1:])
        has_name_like = any((not re.match(r"^\d+(\.\d+)?$", c) and len(c) <= 30) for c in non_empty[1:])
        if has_seq_like and (has_qty_like or has_name_like):
            count += 1

    return count


@easydata_router.post("/api/detect-sheet")
async def detect_sheet(file: UploadFile = File(...)):
    """
    分析Excel所有Sheet，根据关键词评分找出最可能含柜体BOM数据的Sheet。
    返回最佳Sheet名称及各Sheet评分。
    """
    if not file or not file.filename:
        return JSONResponse(status_code=400, content={"detail": "未检测到上传的文件"})

    file_content = await file.read()
    if len(file_content) == 0:
        return JSONResponse(status_code=400, content={"detail": "上传的文件为空"})

    try:
        _validate_excel_upload(file.filename, file_content)
    except (ValueError, RuntimeError) as e:
        return JSONResponse(status_code=400, content={"detail": str(e)})

    try:
        xls = _open_excel_file(file_content, file.filename)
        sheets = xls.sheet_names

        if not sheets:
            return {"best_sheet": None, "sheets": [], "scores": {}}

        # 关键词及权重：优先真实BOM结构（表头+明细行），其次再看分类/柜信息关键词。
        kw_category = ["分类名称", "分类：", "分类:", "设备分类", "分类"]
        kw_cabinet = ["柜号", "柜名", "箱柜", "设备编号", "柜型"]
        kw_bom_hdr = ["元件名称", "元器件名", "物料名称", "产品名称", "序号", "型号规格", "规格型号", "数量", "单位", "品牌"]

        scores = {}
        structural_candidates = []
        for sheet in sheets:
            try:
                df = pd.read_excel(xls, sheet_name=sheet, header=None, nrows=120)
                all_text = " ".join(_safe_text(v) for v in df.values.flatten() if _safe_text(v))
                score = 0

                # 1) 结构评分：有可信BOM表头且后续有明细行，分数最高
                header_candidates = _find_bom_header_candidates(df)
                if header_candidates:
                    best_header_row, best_header_score = max(header_candidates, key=lambda x: x[1])
                    detail_rows = _count_bom_data_like_rows(df, best_header_row)
                    score += best_header_score * 4
                    score += detail_rows * 6
                    # 结构化优先：只要有可信表头且有明细行，按出现顺序作为优先候选
                    has_cabinet_kw = any(kw in all_text for kw in kw_cabinet)
                    is_info_like_name = any(k in sheet for k in ["项目信息", "汇总", "封面", "说明"])
                    if detail_rows >= 2 and has_cabinet_kw and (not is_info_like_name) and (not _is_instruction_like_sheet(sheet, all_text)):
                        structural_candidates.append(sheet)

                # 1.5) 行位置结构评分：分类行/柜信息行/BOM表头行顺序合理时加分，异常时降分
                try:
                    pos = _kw_detect_rows(df)
                    cat_row = pos.get("category_row")
                    cab_rows = pos.get("cabinet_rows") or []
                    bom_row = pos.get("bom_header_row")
                    first_cab = min(cab_rows) if cab_rows else None

                    if bom_row:
                        score += 3
                    else:
                        score -= 10

                    if first_cab and bom_row and first_cab < bom_row:
                        score += 4
                    elif first_cab and bom_row and first_cab >= bom_row:
                        score -= 8
                    elif not first_cab:
                        score -= 6

                    if cat_row and first_cab and bom_row and cat_row < first_cab < bom_row:
                        score += 3
                    elif cat_row is None:
                        score -= 2
                except Exception:
                    # 行结构评分失败不阻断主流程
                    pass

                # 2) 内容关键词评分
                for kw in kw_category:
                    if kw in all_text:
                        score += 2
                for kw in kw_cabinet:
                    if kw in all_text:
                        score += 3
                for kw in kw_bom_hdr:
                    if kw in all_text:
                        score += 1

                # 3) 说明页惩罚
                if _is_instruction_like_sheet(sheet, all_text):
                    score -= 25

                # 4) 复制Sheet轻微降权：如 CMD190(1)、高压配电室(1)
                # 目的是在相近分数时优先原始Sheet，避免跳到后置副本。
                if re.search(r"\(\d+\)$", sheet):
                    score -= 3

                scores[sheet] = score
            except Exception:
                scores[sheet] = 0

        # 选择策略：
        # 1) 优先最先出现的结构化候选（表头+明细行）
        # 2) 否则在最高分附近(容差5分)时，优先靠前Sheet
        if structural_candidates:
            best_sheet = structural_candidates[0]
        elif scores:
            max_score = max(scores.values())
            tolerance = 5
            candidates = [s for s in sheets if scores.get(s, 0) >= (max_score - tolerance)]
            best_sheet = candidates[0] if candidates else sheets[0]
        else:
            best_sheet = sheets[0]

        # 若最高分为0，保留第一个Sheet
        if scores.get(best_sheet, 0) == 0:
            best_sheet = sheets[0]

        return {"best_sheet": best_sheet, "sheets": list(sheets), "scores": scores}
    except (ValueError, RuntimeError) as e:
        return JSONResponse(status_code=400, content={"detail": str(e)})

    except Exception as e:
        logger.exception("detect-sheet 失败")
        return JSONResponse(status_code=500, content={"detail": f"检测Sheet失败: {str(e)}"})


# --- AI向导分析 ---
def _kw_detect_rows(df) -> dict:
    """
    关键词扫描定位分类行、柜信息行、BOM表头行。
    BOM表头行是最明显的标记，优先找它，再向上追溯其他行。
    """
    BOM_HDR_STRONG = ["元件名称", "元器件名", "物料名称", "产品名称"]
    BOM_HDR_NAME = ["名称", "品名"]
    BOM_HDR_SPEC = ["型号", "规格", "型号规格", "规格型号"]
    BOM_HDR_QTY = ["数量", "单位"]
    CATEGORY_KW = ["分类名称", "分类：", "分类:", "设备分类", "产品分类"]
    CABINET_KW = [
        "柜号", "柜名", "箱柜", "设备编号", "设备名称",
        "台号", "产品名称", "产品编号", "数量（台）", "数量(台)", "数量 台"
    ]
    # 使用全局默认过滤词（config.py中的6个）并补充模板常见结束/汇总词。
    DEFAULT_SKIP = list(dict.fromkeys((DEFAULT_SKIP_KEYWORDS or []) + ["单台合计", "汇总"]))
    END_KW_CANDIDATES = ["单台合计", "单柜合计", "本柜合计"]

    def _row_cells(row):
        result = []
        for v in row:
            result.append(_safe_text(v))
        return result

    # 1. 找BOM表头行：使用强约束，避免把说明行误判为BOM表头
    bom_header_row = None
    best_score = 0
    for idx, row in df.iterrows():
        cells = _row_cells(row)
        non_empty = [c for c in cells if c]
        if not non_empty:
            continue

        row_text = " ".join(cells)
        has_cabinet_summary_header = ("柜号" in row_text or "箱柜名称" in row_text or "箱柜型号" in row_text) and ("元件" not in row_text and "元器件" not in row_text and "物料" not in row_text)
        if has_cabinet_summary_header:
            continue

        has_seq = "序号" in row_text or "序" in row_text
        has_strong_name = any(kw in row_text for kw in BOM_HDR_STRONG)
        has_name = has_strong_name or any(kw in row_text for kw in BOM_HDR_NAME)
        has_spec = any(kw in row_text for kw in BOM_HDR_SPEC)
        has_qty = any(kw in row_text for kw in BOM_HDR_QTY)
        first_ok = (cells[0] == "") or ("序" in cells[0])

        if not first_ok:
            continue

        if not ((has_strong_name and has_qty) or (has_seq and has_name and (has_spec or has_qty))):
            continue

        detail_rows = _count_bom_data_like_rows(df, idx + 1)
        score = (3 if has_strong_name else 1) + (2 if has_spec else 0) + (2 if has_qty else 0) + min(3, detail_rows)
        if score > best_score:
            best_score = score
            bom_header_row = idx + 1  # 1-based

    # 2. 找分类行：BOM表头之前，含分类关键词的最早行
    category_row = None
    search_end = (bom_header_row - 1) if bom_header_row else len(df)
    for idx in range(search_end):
        cells = _row_cells(df.iloc[idx])
        row_text = " ".join(cells)
        if any(kw in row_text for kw in CATEGORY_KW):
            category_row = idx + 1
            break

    # 3. 找柜信息行：分类行和BOM表头行之间，含柜关键词的行
    cabinet_rows = []
    CABINET_DETAIL_KW = ["图号", "尺寸", "数量", "单位", "备注", "型号", "名称"]
    start = category_row if category_row else 0  # 0-based start for df.iloc
    end = (bom_header_row - 1) if bom_header_row else len(df)
    for idx in range(start, end):
        cells = _row_cells(df.iloc[idx])
        row_text = " ".join(cells)
        # 模板兼容：有些柜信息分两行，例如
        # 第1行: 台号/产品名称/型号
        # 第2行: 产品编号/数量（台）
        has_kw = any(kw in row_text for kw in CABINET_KW)
        has_pair_pattern = ("产品编号" in row_text) or ("数量（台）" in row_text) or ("数量(台)" in row_text)
        if has_kw or has_pair_pattern:
            cabinet_rows.append(idx + 1)

    # 补充规则：有些模板的第二柜行是“图号/尺寸/数量”属性行，紧挨BOM表头前，需并入柜信息行
    if cabinet_rows and bom_header_row:
        last_cab_row = max(cabinet_rows)  # 1-based
        for ridx in range(last_cab_row, bom_header_row - 1):
            row_no = ridx + 1
            if row_no in cabinet_rows:
                continue
            cells = _row_cells(df.iloc[ridx])
            row_text = " ".join(cells)
            if any(kw in row_text for kw in CABINET_DETAIL_KW):
                # 必须是非空属性行，避免把空白行误并入
                non_empty_count = sum(1 for c in cells if c)
                if non_empty_count >= 2:
                    cabinet_rows.append(row_no)

    # 柜信息兜底：如果仍未识别到，则取BOM表头前最后两行非空行（适配双行柜信息模板）
    if not cabinet_rows and bom_header_row and bom_header_row > 2:
        fallback = []
        for idx in range(bom_header_row - 2, -1, -1):
            cells = _row_cells(df.iloc[idx])
            if any(cells):
                fallback.append(idx + 1)
            if len(fallback) >= 2:
                break
        cabinet_rows = sorted(fallback)

    # 4. 顺序约束与稳定化：category -> cabinet -> bom
    if bom_header_row:
        cabinet_rows = sorted({r for r in cabinet_rows if r < bom_header_row})
        if category_row and category_row >= bom_header_row:
            category_row = None

    if category_row and cabinet_rows and category_row > cabinet_rows[0]:
        # 分类行应当在柜信息行之前，异常时放弃分类行，避免错误污染配置
        category_row = None

    # 5. 柜结束关键词：优先识别“单台合计”这类显式结束标记
    cabinet_end_keywords = []
    for _, row in df.iterrows():
        row_text = " ".join(_row_cells(row))
        for kw in END_KW_CANDIDATES:
            if kw in row_text and kw not in cabinet_end_keywords:
                cabinet_end_keywords.append(kw)

    if not cabinet_end_keywords:
        # 若未命中显式关键词，保守回退为空，避免误分柜
        cabinet_end_keywords = []

    return {
        "category_row": category_row,
        "cabinet_rows": cabinet_rows,
        "bom_header_row": bom_header_row,
        "skip_keywords": DEFAULT_SKIP,
        "cabinet_end_keywords": cabinet_end_keywords,
        "column_hints": {}
    }


@easydata_router.post("/api/wizard-ai-analyze")
async def wizard_ai_analyze(file: UploadFile = File(...), sheet_name: str = Form(None)):
    """
    分析Excel Sheet，自动识别分类行、柜信息行、BOM表头行及列映射。
    先用关键词扫描定位（可靠），再用LLM补充列名映射和过滤关键词。
    """
    if not file or not file.filename:
        return JSONResponse(status_code=400, content={"detail": "未检测到上传的文件"})

    file_content = await file.read()
    try:
        _validate_excel_upload(file.filename, file_content)
    except (ValueError, RuntimeError) as e:
        return JSONResponse(status_code=400, content={"detail": str(e)})

    try:
        xls = _open_excel_file(file_content, file.filename)
        sheets = xls.sheet_names

        target_sheet = sheet_name if (sheet_name and sheet_name in sheets) else sheets[0]
        df = pd.read_excel(xls, sheet_name=target_sheet, header=None, nrows=60)

        # --- 第一步：关键词扫描（主要定位，不依赖LLM）---
        kw_result = _kw_detect_rows(df)

        def safe_val(v):
            if v is None or (isinstance(v, float) and (math.isnan(v) or math.isinf(v))):
                return ""
            return str(v).strip()

        # --- 第二步：用LLM补充列映射和过滤词（可选，失败不影响主结果）---
        llm_extras = {"column_hints": {}, "skip_keywords": [], "cabinet_end_keywords": []}
        try:
            from backend.config.config import get_llm_config
            from backend.utils.llm_provider import get_llm_provider, WIZARD_ANALYZE_PROMPT

            # 只把BOM表头行附近的行发给LLM（减少token，提高速度）
            if kw_result["bom_header_row"]:
                start_row = max(0, kw_result["bom_header_row"] - 5)
                end_row = min(len(df), kw_result["bom_header_row"] + 3)
                rows_text = []
                for idx in range(start_row, end_row):
                    cells = [safe_val(c) for c in df.iloc[idx]]
                    non_empty = [c for c in cells if c]
                    if non_empty:
                        rows_text.append(f"第{idx + 1}行: {' | '.join(cells[:20])}")
            else:
                rows_text = []
                for idx, row in df.iterrows():
                    cells = [safe_val(c) for c in row]
                    if any(c for c in cells):
                        rows_text.append(f"第{idx + 1}行: {' | '.join(cells[:20])}")
                    if len(rows_text) >= 30:
                        break

            llm_config = get_llm_config()
            provider_type = llm_config.pop("provider_type", "qwen")
            llm = get_llm_provider(provider_type, **llm_config)
            prompt = WIZARD_ANALYZE_PROMPT.format(rows="\n".join(rows_text))
            response = llm.chat(prompt, use_cache=True)
            if response:
                parsed = llm._parse_json_response(response)
                if parsed and isinstance(parsed, dict):
                    if parsed.get("column_hints"):
                        llm_extras["column_hints"] = parsed["column_hints"]
                    if parsed.get("skip_keywords"):
                        llm_extras["skip_keywords"] = parsed["skip_keywords"]
                    if parsed.get("cabinet_end_keywords"):
                        llm_extras["cabinet_end_keywords"] = parsed["cabinet_end_keywords"]
                    # 仅当关键词未找到时才采用LLM行号
                    if not kw_result["bom_header_row"] and parsed.get("bom_header_row"):
                        kw_result["bom_header_row"] = parsed["bom_header_row"]
                    if not kw_result["category_row"] and parsed.get("category_row"):
                        kw_result["category_row"] = parsed["category_row"]
                    if not kw_result["cabinet_rows"] and parsed.get("cabinet_rows"):
                        kw_result["cabinet_rows"] = parsed["cabinet_rows"]
        except Exception as llm_err:
            logger.warning(f"LLM辅助分析失败（已有关键词结果）: {llm_err}")

        # 合并结果：关键词定位 + LLM补充
        merged_skip_keywords = list(dict.fromkeys(
            (DEFAULT_SKIP_KEYWORDS or []) +
            (kw_result.get("skip_keywords") or []) +
            (llm_extras.get("skip_keywords") or [])
        ))

        final_result = {
            **kw_result,
            "column_hints": llm_extras["column_hints"],
            "skip_keywords": merged_skip_keywords,
            "cabinet_end_keywords": llm_extras["cabinet_end_keywords"],
        }

        return {"status": "ok", "result": final_result, "sheet": target_sheet}
    except (ValueError, RuntimeError) as e:
        return JSONResponse(status_code=400, content={"detail": str(e)})

    except Exception as e:
        logger.exception("wizard-ai-analyze 失败")
        return JSONResponse(status_code=500, content={"detail": f"分析失败: {str(e)}"})


# --- 配置管理 ---
@easydata_router.post("/api/save-config")
async def save_config(config: dict, request: Request):
    try:
        # Ensure tenant/member identity available; allow frontend to pass license JSON
        from backend.api.token_manager import token_manager as _tm

        # If identities not present, attempt to extract license data from request body or header
        if AUTH_ENABLED and (not _tm.tenant_id or not _tm.member_id):
            license_data = config.get("licenseData") or request.headers.get("X-License-Data")
            if license_data:
                ok = _tm.verify_license(license_data)
                if not ok:
                    return JSONResponse(status_code=403, content={"detail": "许可证验证失败，无法保存配置"})
            else:
                return JSONResponse(status_code=400, content={"detail": "未验证许可证，无法保存配置，请先调用许可证验证接口"})

        path = save_format_config(config)
        return {"status": "ok", "config_path": path}
    except Exception as e:
        logger.exception("保存配置失败")
        return JSONResponse(status_code=500, content={"detail": str(e)})


@easydata_router.get("/api/defaults")
def get_defaults():
    """获取默认配置项（如默认过滤关键词）"""
    return {"skip_keywords": DEFAULT_SKIP_KEYWORDS}


@easydata_router.get("/api/configs")
def get_configs(request: Request):
    from backend.api.token_manager import token_manager as _tm
    # If identities missing, allow frontend to pass license JSON via header
    if AUTH_ENABLED and (not _tm.tenant_id or not _tm.member_id):
        license_data = request.headers.get("X-License-Data")
        if license_data:
            ok = _tm.verify_license(license_data)
            if not ok:
                return JSONResponse(status_code=403, content={"detail": "许可证验证失败，无法列出配置"})
        else:
            return {"configs": []}

    return {"configs": list_format_configs()}


@easydata_router.get("/api/config/{config_name:path}")
def get_config(config_name: str, request: Request):
    from backend.api.token_manager import token_manager as _tm
    if AUTH_ENABLED and (not _tm.tenant_id or not _tm.member_id):
        license_data = request.headers.get("X-License-Data")
        if license_data:
            ok = _tm.verify_license(license_data)
            if not ok:
                return JSONResponse(status_code=403, content={"detail": "许可证验证失败，无法获取配置"})
        else:
            return JSONResponse(status_code=404, content={"detail": "配置不存在"})

    config = load_format_config(config_name)
    if config:
        return config
    return JSONResponse(status_code=404, content={"detail": "配置不存在"})


@easydata_router.delete("/api/config/{config_name:path}")
def remove_config(config_name: str, request: Request):
    from backend.api.token_manager import token_manager as _tm
    if AUTH_ENABLED and (not _tm.tenant_id or not _tm.member_id):
        license_data = request.headers.get("X-License-Data")
        if license_data:
            ok = _tm.verify_license(license_data)
            if not ok:
                return JSONResponse(status_code=403, content={"detail": "许可证验证失败，无法删除配置"})
        else:
            return JSONResponse(status_code=404, content={"detail": "配置不存在"})

    if delete_format_config(config_name):
        return {"status": "ok"}
    return JSONResponse(status_code=404, content={"detail": "配置不存在"})


# --- 用户首选项 ---
@easydata_router.get("/api/preferences")
def get_preferences(request: Request):
    from backend.api.token_manager import token_manager as _tm
    from backend.config.format_config import load_user_preferences
    if AUTH_ENABLED and (not _tm.tenant_id or not _tm.member_id):
        license_data = request.headers.get("X-License-Data")
        if license_data:
            ok = _tm.verify_license(license_data)
            if not ok:
                return JSONResponse(status_code=403, content={"detail": "许可证验证失败"})
        else:
            return {"preferences": {}}
    prefs = load_user_preferences()
    return {"preferences": prefs or {}}


@easydata_router.post("/api/preferences")
async def save_preferences(request: Request):
    from backend.api.token_manager import token_manager as _tm
    from backend.config.format_config import save_user_preferences
    try:
        body = await request.json()
        preferences = body.get("preferences", body)
        if AUTH_ENABLED and (not _tm.tenant_id or not _tm.member_id):
            license_data = body.get("licenseData") or request.headers.get("X-License-Data")
            if license_data:
                ok = _tm.verify_license(license_data)
                if not ok:
                    return JSONResponse(status_code=403, content={"detail": "许可证验证失败"})
            else:
                return JSONResponse(status_code=400, content={"detail": "未验证许可证，无法保存首选项"})
        save_user_preferences(preferences)
        return {"status": "ok"}
    except Exception as e:
        logger.exception("保存用户首选项失败")
        return JSONResponse(status_code=500, content={"detail": str(e)})


# --- 使用配置处理 ---
@easydata_router.post("/api/process-with-config")
async def process_with_config_api(file: UploadFile = File(...), config: str = Form(...)):
    try:
        config_dict = json.loads(config)
        baseline_sheet_name = config_dict.get("baseline_sheet_name") or config_dict.get("sheet_name")
        if baseline_sheet_name:
            config_dict["baseline_sheet_name"] = baseline_sheet_name
            config_dict["sheet_name"] = baseline_sheet_name
        file_content = await file.read()
        _validate_excel_upload(file.filename, file_content)
 
        # 将源文件上传到OSS（失败不影响主流程）
        try:
            oss_upload_bom_file(file.filename, file_content)
        except Exception as _oss_err:
            logger.warning("源文件OSS上传失败（不影响处理）: %s", _oss_err)

        output_data = process_excel_with_config(io.BytesIO(file_content), STANDARD_TEMPLATE, config_dict)
        output_filename = f"标准化_{file.filename}"
        encoded_filename = quote(output_filename)
        return StreamingResponse(
            output_data,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            headers={"Content-Disposition": f"attachment; filename*=UTF-8''{encoded_filename}"},
        )
    except (ValueError, RuntimeError) as e:
        return JSONResponse(status_code=400, content={"detail": str(e)})
    except Exception as e:
        logger.exception("使用配置处理失败")
        return JSONResponse(status_code=500, content={"detail": f"处理失败: {str(e)}"})


# --- 导出为导入系统JSON格式 ---
@easydata_router.post("/api/export-import-json")
async def export_import_json_api(file: UploadFile = File(...), config: str = Form(...)):
    """
    将Excel文件转换为导入系统所需的JSON格式
    返回包含 T_Folder, T_Cabinet, T_Bom 三个数组的JSON
    """
    try:
        from backend.core.excel_to_json import export_to_import_json
        config_dict = json.loads(config)
        baseline_sheet_name = config_dict.get("baseline_sheet_name") or config_dict.get("sheet_name")
        if baseline_sheet_name:
            config_dict["baseline_sheet_name"] = baseline_sheet_name
            config_dict["sheet_name"] = baseline_sheet_name
        file_content = await file.read()
        _validate_excel_upload(file.filename, file_content)
 
        # 将源文件上传到OSS（失败不影响主流程）
        try:
            oss_upload_bom_file(file.filename, file_content)
        except Exception as _oss_err:
            logger.warning("源文件OSS上传失败（不影响处理）: %s", _oss_err)

        json_result = export_to_import_json(io.BytesIO(file_content), config_dict)
        
        # 直接返回JSON数据
        result_obj = json.loads(json_result)
        # DEBUG: log received config keys + output summary
        logger.info(
            "[export-import-json] file=%s apply_all_sheets=%s baseline_sheet_name=%s sheet_name=%s sheet=%s "
            "has_cabinet=%s has_fieldMapping=%s T_Cabinet_count=%d first3_units=%s",
            file.filename,
            config_dict.get("apply_all_sheets"),
            config_dict.get("baseline_sheet_name"),
            config_dict.get("sheet_name"),
            config_dict.get("sheet"),
            bool(config_dict.get("cabinet")),
            bool((config_dict.get("cabinet") or {}).get("fieldMapping")),
            len(result_obj.get("T_Cabinet", [])),
            [c.get("F_Unit") for c in result_obj.get("T_Cabinet", [])[:4]],
        )
        return {"result": result_obj}
    except (ValueError, RuntimeError) as e:
        return JSONResponse(status_code=400, content={"detail": str(e)})
    except Exception as e:
        logger.exception("导出JSON失败")
        return JSONResponse(status_code=500, content={"detail": f"导出失败: {str(e)}"})

# --- 检点系统 ---
@easydata_router.get("/checklist", response_class=HTMLResponse)
def checklist_page_v2():
    """检点系统页面 (Vue2模块化版本)"""
    template_path = os.path.join(BASE_PATH, "templates/checklist-vue2.html")
    with open(template_path, encoding="utf-8") as f:
        html_content = f.read()
    base_tag = '<base href="/easydata/">'
    html_content = html_content.replace("<head>", f"<head>\n    {base_tag}", 1)
    return html_content


@easydata_router.post("/api/checklist/execute")
async def execute_checklist(
    checklist_file: UploadFile = File(...),
    bom_file: UploadFile = File(...),
    checklist_sheet: str = Form(None),
    bom_sheet: str = Form(None),
    use_llm: bool = Form(False),
    llm_api_key: str = Form(None)
):
    """执行自动检点（支持LLM增强）"""
    try:
        checklist_content = await checklist_file.read()
        bom_content = await bom_file.read()
        
        report, summary = auto_checklist(
            io.BytesIO(checklist_content),
            io.BytesIO(bom_content),
            checklist_sheet,
            bom_sheet,
            use_llm=use_llm,
            llm_api_key=llm_api_key
        )
        
        # 辅助函数：递归处理数据结构中的浮点数，确保JSON兼容
        def make_json_compatible(obj):
            if isinstance(obj, float):
                if math.isnan(obj) or math.isinf(obj):
                    return 0  # 替换NaN或无穷大为0
                return obj
            elif isinstance(obj, dict):
                return {key: make_json_compatible(value) for key, value in obj.items()}
            elif isinstance(obj, list):
                return [make_json_compatible(item) for item in obj]
            elif isinstance(obj, tuple):
                return tuple(make_json_compatible(item) for item in obj)
            else:
                return obj
        
        # 处理summary数据，确保所有浮点数都是JSON兼容的
        processed_summary = make_json_compatible(summary)
        
        # 将报告转为base64返回
        report_bytes = report.getvalue()
        report_base64 = base64.b64encode(report_bytes).decode('utf-8')
        
        return {
            "status": "ok",
            "summary": processed_summary,  # 使用处理后的数据
            "report_base64": report_base64
        }
    except Exception as e:
        logger.exception("检点执行失败")
        return JSONResponse(status_code=500, content={"detail": f"检点失败: {str(e)}"})


# --- 报价BOM校验系统 ---
@easydata_router.get("/quotation-check", response_class=HTMLResponse)
def quotation_check_page():
    """报价BOM校验页面"""
    template_path = os.path.join(BASE_PATH, "templates/quotation-check.html")
    with open(template_path, encoding="utf-8") as f:
        html_content = f.read()
    base_tag = '<base href="/easydata/">'
    html_content = html_content.replace("<head>", f"<head>\n    {base_tag}", 1)
    return html_content


@easydata_router.post("/api/quotation/validate")
async def validate_quotation_api(
    file: UploadFile = File(...),
    sheet_names: str = Form(None),
    use_api: bool = Form(True),
    brand_price_spec_json: str = Form(None),
    selected_layers: str = Form(None),
    selected_rule_ids: str = Form(None),
    use_llm_brand_match: bool = Form(False),
):
    """执行报价BOM校验
    
    Args:
        selected_layers: 逗号分隔的层级列表，如 "1,2" 表示只校验L1和L2。为空表示全部。
        selected_rule_ids: 逗号分隔的规则ID列表，如 "HV-001,LV-003"。为空表示全部。
        use_llm_brand_match: 是否启用LLM智能品牌匹配（用于模糊品牌名称比对）。
    """
    try:
        file_content = await file.read()
        
        # 解析工作表列表
        sheets = None
        if sheet_names:
            sheets = [s.strip() for s in sheet_names.split(",") if s.strip()]
        
        # 解析品牌价格规格
        brand_price_spec = None
        if brand_price_spec_json:
            try:
                brand_price_spec = json.loads(brand_price_spec_json)
            except json.JSONDecodeError:
                logger.warning("品牌价格规格JSON解析失败")
        
        # 解析层级筛选
        layers = None
        if selected_layers:
            layers = [int(x.strip()) for x in selected_layers.split(",") if x.strip().isdigit()]
        
        # 解析规则ID筛选
        rule_ids = None
        if selected_rule_ids:
            rule_ids = [x.strip() for x in selected_rule_ids.split(",") if x.strip()]
        
        report, summary = validate_quotation(
            io.BytesIO(file_content),
            sheet_names=sheets,
            use_api=use_api,
            brand_price_spec=brand_price_spec,
            selected_layers=layers,
            selected_rule_ids=rule_ids,
            use_llm_brand_match=use_llm_brand_match,
        )
        
        # 递归处理NaN/Infinity
        def make_json_compatible(obj):
            if isinstance(obj, float):
                if math.isnan(obj) or math.isinf(obj):
                    return 0
                return obj
            elif isinstance(obj, dict):
                return {key: make_json_compatible(value) for key, value in obj.items()}
            elif isinstance(obj, list):
                return [make_json_compatible(item) for item in obj]
            elif isinstance(obj, tuple):
                return tuple(make_json_compatible(item) for item in obj)
            else:
                return obj
        
        processed_summary = make_json_compatible(summary)
        
        # 报告转base64
        report_bytes = report.getvalue()
        report_base64 = base64.b64encode(report_bytes).decode('utf-8')
        
        return {
            "status": "ok",
            "summary": processed_summary,
            "report_base64": report_base64,
        }
    except Exception as e:
        logger.exception("报价校验失败")
        return JSONResponse(status_code=500, content={"detail": f"校验失败: {str(e)}"})


@easydata_router.post("/api/quotation/parse-preview")
async def parse_quotation_preview(
    file: UploadFile = File(...),
):
    """预览报价文件结构（解析柜子列表，不执行校验）"""
    try:
        file_content = await file.read()
        
        from backend.core.quotation_validator import QuotationParser
        parser = QuotationParser()
        cabinets = parser.parse_quotation(io.BytesIO(file_content))
        
        # 获取工作表列表
        excel_data = io.BytesIO(file_content)
        xls = pd.ExcelFile(excel_data, engine='openpyxl')
        sheets = xls.sheet_names
        
        def make_json_compatible(obj):
            if isinstance(obj, float):
                if math.isnan(obj) or math.isinf(obj):
                    return 0
                return obj
            elif isinstance(obj, dict):
                return {key: make_json_compatible(value) for key, value in obj.items()}
            elif isinstance(obj, list):
                return [make_json_compatible(item) for item in obj]
            else:
                return obj
        
        return {
            "status": "ok",
            "sheets": sheets,
            "cabinets": make_json_compatible([c.to_dict() for c in cabinets]),
            "total_cabinets": len(cabinets),
            "total_items": sum(len(c.items) for c in cabinets),
        }
    except Exception as e:
        logger.exception("报价文件预览失败")
        return JSONResponse(status_code=500, content={"detail": f"解析失败: {str(e)}"})


# --- 品牌价格规格解析 ---
@easydata_router.post("/api/quotation/brand-price/parse-text")
async def parse_brand_price_text_api(request: Request):
    """解析品牌价格规格文本（支持正则和LLM两种模式）"""
    try:
        body = await request.json()
        text = body.get("text", "").strip()
        use_llm = body.get("use_llm", False)
        
        if not text:
            return JSONResponse(status_code=400, content={"detail": "文本不能为空"})
        
        from backend.core.brand_price_parser import parse_brand_price_text
        result = parse_brand_price_text(text, use_llm=use_llm)
        
        # 提取LLM调试信息
        llm_raw = result.pop("llm_raw_response", "") if isinstance(result, dict) else ""
        summary = result.get("summary", "") if isinstance(result, dict) else ""
        
        return {
            "status": "ok",
            "spec": result,
            "parse_mode": "llm" if use_llm else "regex",
            "llm_raw_response": llm_raw,
            "llm_summary": summary,
        }
    except Exception as e:
        logger.exception("品牌价格规格解析失败")
        return JSONResponse(status_code=500, content={"detail": f"解析失败: {str(e)}"})


@easydata_router.post("/api/quotation/brand-price/parse-excel")
async def parse_brand_price_excel_api(
    file: UploadFile = File(...),
    use_llm: bool = Form(False),
):
    """解析品牌价格规格Excel（支持正则和LLM两种模式）"""
    try:
        file_content = await file.read()
        
        from backend.core.brand_price_parser import parse_brand_price_excel
        result = parse_brand_price_excel(io.BytesIO(file_content), use_llm=use_llm)
        
        # 提取LLM调试信息
        llm_raw = result.pop("llm_raw_response", "") if isinstance(result, dict) else ""
        summary = result.get("summary", "") if isinstance(result, dict) else ""
        
        return {
            "status": "ok",
            "spec": result,
            "parse_mode": "llm" if use_llm else "regex",
            "llm_raw_response": llm_raw,
            "llm_summary": summary,
        }
    except Exception as e:
        logger.exception("品牌价格规格Excel解析失败")
        return JSONResponse(status_code=500, content={"detail": f"解析失败: {str(e)}"})


@easydata_router.get("/api/quotation/rules")
def get_validation_rules():
    """获取当前校验规则配置"""
    try:
        rules_path = os.path.join(BASE_PATH, "backend", "config", "validation_rules.json")
        with open(rules_path, 'r', encoding='utf-8') as f:
            rules = json.load(f)
        
        # 添加层级统计信息
        rules_list = rules.get("rules", [])
        layer_summary = {}
        for r in rules_list:
            layer = r.get("layer", 0)
            cat = r.get("category", "UNKNOWN")
            key = f"{cat}-L{layer}"
            if key not in layer_summary:
                layer_summary[key] = {"category": cat, "layer": layer, "layer_name": r.get("layer_name", ""), "count": 0, "enabled": 0}
            layer_summary[key]["count"] += 1
            if r.get("enabled", True):
                layer_summary[key]["enabled"] += 1
        
        return {"status": "ok", "rules": rules, "layer_summary": layer_summary}
    except Exception as e:
        logger.exception("获取校验规则失败")
        return JSONResponse(status_code=500, content={"detail": f"获取规则失败: {str(e)}"})


def _load_rules() -> dict:
    """加载校验规则文件"""
    rules_path = os.path.join(BASE_PATH, "backend", "config", "validation_rules.json")
    with open(rules_path, 'r', encoding='utf-8') as f:
        return json.load(f)

def _save_rules(data: dict):
    """保存校验规则文件"""
    rules_path = os.path.join(BASE_PATH, "backend", "config", "validation_rules.json")
    with open(rules_path, 'w', encoding='utf-8') as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


@easydata_router.post("/api/quotation/rules")
async def add_validation_rule(request: Request):
    """添加新校验规则"""
    try:
        body = await request.json()
        rule = body.get("rule")
        if not rule:
            return JSONResponse(status_code=400, content={"detail": "缺少rule字段"})

        data = _load_rules()
        rules_list = data.get("rules", [])

        # 自动生成ID (支持新的分类-层级格式)
        category = rule.get("category", "LV")
        layer = rule.get("layer", 1)
        prefix = f"{category}-L{layer}-"
        
        existing_ids = [r.get("id", "") for r in rules_list if r.get("id", "").startswith(prefix)]
        max_num = 0
        for rid in existing_ids:
            m = re.search(r'(\d+)$', rid)
            if m:
                max_num = max(max_num, int(m.group(1)))
        new_id = f"{prefix}{max_num + 1:03d}"
        
        rule["id"] = new_id
        rule.setdefault("enabled", True)
        rule.setdefault("check_scope", "per_cabinet")
        rule.setdefault("layer_name", {1: "基础规则", 2: "工程规则", 3: "经验规则"}.get(layer, ""))

        rules_list.append(rule)
        data["rules"] = rules_list
        _save_rules(data)

        return {"status": "ok", "rule_id": new_id, "rule": rule}
    except Exception as e:
        logger.exception("添加规则失败")
        return JSONResponse(status_code=500, content={"detail": f"添加失败: {str(e)}"})


@easydata_router.put("/api/quotation/rules/{rule_id}")
async def update_validation_rule(rule_id: str, request: Request):
    """更新校验规则"""
    try:
        body = await request.json()
        updates = body.get("rule", body)

        data = _load_rules()
        rules_list = data.get("rules", [])

        found = False
        for i, r in enumerate(rules_list):
            if r.get("id") == rule_id:
                # 保留id，更新其他字段
                updates["id"] = rule_id
                rules_list[i] = updates
                found = True
                break

        if not found:
            return JSONResponse(status_code=404, content={"detail": f"规则 {rule_id} 不存在"})

        data["rules"] = rules_list
        _save_rules(data)
        return {"status": "ok", "rule": rules_list[i]}
    except Exception as e:
        logger.exception("更新规则失败")
        return JSONResponse(status_code=500, content={"detail": f"更新失败: {str(e)}"})


@easydata_router.delete("/api/quotation/rules/{rule_id}")
def delete_validation_rule(rule_id: str):
    """删除校验规则"""
    try:
        data = _load_rules()
        rules_list = data.get("rules", [])

        new_rules = [r for r in rules_list if r.get("id") != rule_id]
        if len(new_rules) == len(rules_list):
            return JSONResponse(status_code=404, content={"detail": f"规则 {rule_id} 不存在"})

        data["rules"] = new_rules
        _save_rules(data)
        return {"status": "ok", "deleted": rule_id}
    except Exception as e:
        logger.exception("删除规则失败")
        return JSONResponse(status_code=500, content={"detail": f"删除失败: {str(e)}"})


@easydata_router.put("/api/quotation/rules/{rule_id}/toggle")
async def toggle_validation_rule(rule_id: str, request: Request):
    """启用/禁用校验规则"""
    try:
        body = await request.json()
        enabled = body.get("enabled", True)

        data = _load_rules()
        rules_list = data.get("rules", [])

        found = False
        for r in rules_list:
            if r.get("id") == rule_id:
                r["enabled"] = enabled
                found = True
                break

        if not found:
            return JSONResponse(status_code=404, content={"detail": f"规则 {rule_id} 不存在"})

        data["rules"] = rules_list
        _save_rules(data)
        return {"status": "ok", "rule_id": rule_id, "enabled": enabled}
    except Exception as e:
        logger.exception("切换规则失败")
        return JSONResponse(status_code=500, content={"detail": f"切换失败: {str(e)}"})


@easydata_router.post("/api/quotation/rules/parse")
async def parse_rule_description_api(request: Request):
    """解析自然语言规则描述，返回结构化规则配置"""
    try:
        body = await request.json()
        description = body.get("description", "").strip()
        use_llm = body.get("use_llm", False)

        if not description:
            return JSONResponse(status_code=400, content={"detail": "描述不能为空"})

        from backend.core.rule_parser import parse_rule_description
        result = parse_rule_description(description, use_llm=use_llm)

        return {"status": "ok", "parsed_rule": result}
    except Exception as e:
        logger.exception("规则解析失败")
        return JSONResponse(status_code=500, content={"detail": f"解析失败: {str(e)}"})


# =============================
# 注册路由到主应用
# =============================
app.include_router(easydata_router)

# 可选：如果你也希望根路径 / 能访问首页（比如直接访问 :8000/）
@app.get("/", response_class=HTMLResponse)
def root_index():
    return index()