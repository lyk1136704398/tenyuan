import json
import os
import sys
from pathlib import Path
from typing import Any, Dict, List, Optional

_DIRECT_CONFIG_KEYS = {
    "base_url",
    "license_url",
    "client_secret_url",
    "token_url",
    "auth_enabled",
    "llm",
    "oss",
}

_cached_config: Optional[Dict[str, Any]] = None
_cached_config_path: Optional[str] = None
_cached_app_env: Optional[str] = None


def get_app_env() -> str:
    app_env = os.environ.get("APP_ENV", "test").lower()
    if app_env == "prod":
        return "production"
    if app_env == "testing":
        return "test"
    return app_env


def _env_file_candidates(app_env: str) -> List[str]:
    if app_env == "production":
        return ["env.production.json", "env.prod.json"]
    if app_env == "test":
        return ["env.test.json"]
    if app_env == "dev":
        return ["env.dev.json"]
    return [f"env.{app_env}.json"]


def _get_candidate_paths(app_env: str) -> List[Path]:
    candidates: List[Path] = []
    names = _env_file_candidates(app_env)
    exe_dir = Path(sys.executable).resolve().parent if getattr(sys, "frozen", False) else None
    repo_cfg_dir = Path(__file__).resolve().parent
    repo_env_dir = repo_cfg_dir / "environments"

    if exe_dir is not None:
        for name in names:
            candidates.append(exe_dir / name)
            candidates.append(exe_dir / "environments" / name)
            candidates.append(exe_dir / "config" / name)
            candidates.append(exe_dir / "config" / "environments" / name)

    for name in names:
        candidates.append(Path.cwd() / name)
        candidates.append(Path.cwd() / "environments" / name)
        candidates.append(Path.cwd() / "backend" / "config" / name)
        candidates.append(Path.cwd() / "backend" / "config" / "environments" / name)
        candidates.append(repo_cfg_dir / name)
        candidates.append(repo_env_dir / name)

    return candidates


def get_runtime_config_path() -> str:
    app_env = get_app_env()
    configured_path = os.environ.get("APP_CONFIG_PATH", "").strip()
    if configured_path:
        path = Path(configured_path).expanduser().resolve()
        if not path.is_file():
            raise RuntimeError(f"配置文件不存在: {path}")
        return str(path)

    for candidate in _get_candidate_paths(app_env):
        if candidate.is_file():
            return str(candidate)

    searched = [str(path) for path in _get_candidate_paths(app_env)]
    raise RuntimeError("未找到可用配置文件，请设置 APP_CONFIG_PATH。已检查路径: " + " | ".join(searched))


def _resolve_env_key(all_config: Dict[str, Any], app_env: str) -> Optional[str]:
    candidates = [app_env]
    if app_env == "prod":
        candidates.append("production")
    elif app_env == "production":
        candidates.append("prod")
    elif app_env == "testing":
        candidates.append("test")
    elif app_env == "test":
        candidates.append("testing")

    for key in candidates:
        if key in all_config and isinstance(all_config[key], dict):
            return key
    return None


def _select_runtime_config(all_config: Dict[str, Any], app_env: str) -> Dict[str, Any]:
    if any(key in all_config for key in _DIRECT_CONFIG_KEYS):
        return all_config

    env_key = _resolve_env_key(all_config, app_env)
    if env_key:
        return all_config[env_key]

    raise RuntimeError(f"配置文件中未找到环境:get_runtime_config {app_env}")


def get_runtime_config() -> Dict[str, Any]:
    global _cached_config, _cached_config_path, _cached_app_env

    config_path = get_runtime_config_path()
    app_env = get_app_env()

    if _cached_config is not None and _cached_config_path == config_path and _cached_app_env == app_env:
        return _cached_config

    with open(config_path, "r", encoding="utf-8") as f:
        all_config = json.load(f)

    if not isinstance(all_config, dict):
        raise RuntimeError(f"配置文件格式错误: {config_path}")

    runtime_config = _select_runtime_config(all_config, app_env)
    if not isinstance(runtime_config, dict):
        raise RuntimeError(f"环境配置格式错误: {config_path}")

    _cached_config = runtime_config
    _cached_config_path = config_path
    _cached_app_env = app_env
    return runtime_config


def get_runtime_config_value(key: str, default: Any = None) -> Any:
    return get_runtime_config().get(key, default)


def get_runtime_subconfig(key: str, default: Optional[Dict[str, Any]] = None) -> Dict[str, Any]:
    value = get_runtime_config().get(key)
    if isinstance(value, dict):
        return value
    return default or {}
