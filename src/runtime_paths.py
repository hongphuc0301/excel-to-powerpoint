from __future__ import annotations

import os
import sys
from pathlib import Path

APP_DATA_ENV = "EXCELTOPP_DATA_DIR"
APP_DATA_NAME = "ExcelToPowerPoint"


def resource_root() -> Path:
    if getattr(sys, "frozen", False):
        return Path(getattr(sys, "_MEIPASS")).resolve()
    return Path(__file__).resolve().parents[1]


def bundled_template_dir() -> Path:
    return resource_root() / "templates"


def _default_data_root() -> Path:
    if not getattr(sys, "frozen", False):
        return resource_root() / "data"

    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        fallback = Path(local_app_data) / APP_DATA_NAME
    else:
        fallback = Path.home() / ".excel_to_powerpoint"

    executable_data = Path(sys.executable).resolve().parent / "data"
    try:
        executable_data.mkdir(parents=True, exist_ok=True)
        return executable_data
    except OSError:
        return fallback


def user_data_root() -> Path:
    configured = os.environ.get(APP_DATA_ENV)
    if configured:
        return Path(configured).expanduser().resolve()
    return _default_data_root()


def user_template_dir() -> Path:
    return user_data_root() / "templates"


def fallback_user_template_dir() -> Path:
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        return Path(local_app_data) / APP_DATA_NAME / "templates"
    return Path.home() / ".excel_to_powerpoint" / "templates"


def ensure_user_template_dir() -> Path:
    target = user_template_dir()
    try:
        target.mkdir(parents=True, exist_ok=True)
        return target
    except OSError:
        fallback = fallback_user_template_dir()
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback
