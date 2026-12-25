from __future__ import annotations

import hashlib
import io
import re
import sys
import threading
import time
import zipfile
from collections import OrderedDict
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Any
from urllib.parse import quote

import pandas as pd
from fastapi import FastAPI, File, Form, HTTPException, Query, UploadFile
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, Response
from fastapi.staticfiles import StaticFiles
from pydantic import BaseModel, Field

try:
    from src.data_loader import (
        list_excel_sheets,
        read_csv_bytes,
        read_excel_all_sheets,
        read_excel_bytes,
        read_google_sheet,
    )
    from src.generator import (
        DeckOptions,
        available_background_styles,
        available_layout_modes,
        available_theme_names,
        create_pptx_bytes,
        get_pptx_slide_count,
        preview_template_slide_detail,
        preview_template_slide_titles,
        preview_template_text_shapes,
        render_pptx_slide_preview,
        suggest_columns,
    )
    from src.presets import build_mapping_preset, parse_preset_json, serialize_preset_json
    from src.runtime_paths import bundled_template_dir, ensure_user_template_dir, resource_root
    from src.template_library import BUILTIN_TEMPLATES, create_builtin_template_bytes
except ImportError:
    from data_loader import (
        list_excel_sheets,
        read_csv_bytes,
        read_excel_all_sheets,
        read_excel_bytes,
        read_google_sheet,
    )
    from generator import (
        DeckOptions,
        available_background_styles,
        available_layout_modes,
        available_theme_names,
        create_pptx_bytes,
        get_pptx_slide_count,
        preview_template_slide_detail,
        preview_template_slide_titles,
        preview_template_text_shapes,
        render_pptx_slide_preview,
        suggest_columns,
    )
    from presets import build_mapping_preset, parse_preset_json, serialize_preset_json
    from runtime_paths import bundled_template_dir, ensure_user_template_dir, resource_root
    from template_library import BUILTIN_TEMPLATES, create_builtin_template_bytes


DEFAULT_LOGO_PATH = resource_root() / "assets" / "logo_nhinhi.png"
BUNDLED_TEMPLATE_DIR = bundled_template_dir()
USER_TEMPLATE_DIR = ensure_user_template_dir()


class _BoundedStore:
    """Thread-safe bounded LRU cache for uploaded datasets, templates, logos, and decks."""

    def __init__(self, max_entries: int = 24) -> None:
        self._max = max_entries
        self._lock = threading.Lock()
        self._data: OrderedDict[str, dict[str, Any]] = OrderedDict()

    def get(self, key: str) -> dict[str, Any] | None:
        with self._lock:
            value = self._data.get(key)
            if value is not None:
                self._data.move_to_end(key)
            return value

    def set(self, key: str, value: dict[str, Any]) -> None:
        with self._lock:
            self._data[key] = value
            self._data.move_to_end(key)
            while len(self._data) > self._max:
                self._data.popitem(last=False)


_DATA_STORE = _BoundedStore(max_entries=24)
_TEMPLATE_STORE = _BoundedStore(max_entries=24)
_LOGO_STORE = _BoundedStore(max_entries=16)
_DECK_STORE = _BoundedStore(max_entries=12)
_PREVIEW_PNG_STORE = _BoundedStore(max_entries=240)


def _digest_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()[:16]


def _sanitize_filename(value: str, fallback: str) -> str:
    cleaned = (value or "").strip() or fallback
    for ch in ("\\", "/", ":", "*", "?", '"', "<", ">", "|"):
        cleaned = cleaned.replace(ch, "_")
    return cleaned


def _sanitize_template_name(value: str) -> str:
    cleaned = re.sub(r"[^\w\-. ]+", "_", (value or "").strip()).replace(" ", "_")
    if not cleaned:
        cleaned = "template"
    if not cleaned.lower().endswith(".pptx"):
        cleaned = f"{cleaned}.pptx"
    return cleaned


def _content_disposition(filename: str) -> str:
    ascii_fallback = re.sub(r"[^\x20-\x7e]+", "_", filename).replace('"', "")
    encoded = quote(filename, safe="")
    return f"attachment; filename=\"{ascii_fallback}\"; filename*=UTF-8''{encoded}"


def _is_user_managed_template(path: Path) -> bool:
    try:
        path.resolve().relative_to(USER_TEMPLATE_DIR.resolve())
        return True
    except ValueError:
        return False


def _is_in_bundled_template_dir(path: Path) -> bool:
    try:
        path.resolve().relative_to(BUNDLED_TEMPLATE_DIR.resolve())
        return True
    except ValueError:
        return False


def _is_deletable_template(path: Path) -> bool:
    if _is_user_managed_template(path):
        return True
    if not getattr(sys, "frozen", False) and _is_in_bundled_template_dir(path):
        return True
    return False


def _list_saved_templates() -> list[dict[str, Any]]:
    found: dict[str, Path] = {}
    for directory in (BUNDLED_TEMPLATE_DIR, USER_TEMPLATE_DIR):
        if directory.exists():
            for path in directory.glob("*.pptx"):
                found[path.name.lower()] = path
    ordered = sorted(found.values(), key=lambda p: p.stat().st_mtime, reverse=True)
    return [
        {
            "filename": path.name,
            "name": path.stem,
            "managed": _is_user_managed_template(path),
            "deletable": _is_deletable_template(path),
            "size_bytes": path.stat().st_size,
        }
        for path in ordered
    ]


def _validate_pptx_bytes(file_bytes: bytes) -> None:
    if not file_bytes or not zipfile.is_zipfile(io.BytesIO(file_bytes)):
        raise ValueError("File template không phải định dạng .pptx hợp lệ.")
    try:
        from pptx import Presentation

        Presentation(io.BytesIO(file_bytes))
    except Exception as ex:
        raise ValueError(f"Không thể đọc file template PPTX: {ex}") from ex


def _safe_cell_str(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    text = str(value).strip()
    return "" if text.lower() == "nan" else text


def _dataframe_summary(df: pd.DataFrame, max_preview_rows: int = 30) -> dict[str, Any]:
    columns = [str(c) for c in df.columns]
    title_col, content_cols, subtitle_col = suggest_columns(df)
    preview_df = df.head(max_preview_rows)
    preview_rows: list[dict[str, str]] = []
    for _, row in preview_df.iterrows():
        preview_rows.append({col: _safe_cell_str(row[col]) for col in columns})
    return {
        "columns": columns,
        "row_count": int(len(df)),
        "preview_rows": preview_rows,
        "suggested": {
            "title_col": title_col,
            "content_cols": content_cols,
            "subtitle_col": subtitle_col,
        },
    }


def _filter_shape_map_for_columns(
    shape_column_map: dict[int, list[str]] | None,
    columns: list[str],
    rows_per_slide: int,
) -> dict[int, list[str]] | None:
    if not shape_column_map:
        return None
    valid = set(columns)
    filtered: dict[int, list[str]] = {}
    for shape_id, mapped_cols in shape_column_map.items():
        kept: list[str] = []
        for col in mapped_cols:
            if col in valid:
                kept.append(col)
                continue
            base_col, dot, idx_str = col.rpartition(".")
            if dot and base_col in valid and idx_str.isdigit():
                if rows_per_slide <= 1 or 1 <= int(idx_str) <= rows_per_slide:
                    kept.append(col)
        if kept:
            filtered[shape_id] = kept
    return filtered or None


def _get_dataset_frame(data_id: str, sheet_name: str | None) -> tuple[dict[str, Any], pd.DataFrame, str]:
    record = _DATA_STORE.get(data_id)
    if record is None:
        raise HTTPException(status_code=404, detail="Dữ liệu không còn trong phiên. Vui lòng tải lại file.")
    frames: dict[str, pd.DataFrame] = record["frames"]
    sheets: list[str] = record["sheets"]
    selected_sheet = sheet_name if sheet_name and sheet_name in sheets else sheets[0]
    df = frames.get(selected_sheet)
    if df is None:
        if record["kind"] == "xlsx" and record["file_bytes"]:
            df = read_excel_bytes(record["file_bytes"], sheet_name=selected_sheet)
            frames[selected_sheet] = df
        else:
            raise HTTPException(status_code=404, detail=f"Không tìm thấy sheet '{selected_sheet}'.")
    return record, df, selected_sheet


def _resolve_logo_bytes(logo_id: str | None, use_default_logo: bool) -> bytes | None:
    if logo_id:
        record = _LOGO_STORE.get(logo_id)
        if record is not None:
            return record["bytes"]
    if use_default_logo and DEFAULT_LOGO_PATH.exists():
        return DEFAULT_LOGO_PATH.read_bytes()
    return None


def _normalize_shape_map(raw: dict[str, list[str]] | None) -> dict[int, list[str]] | None:
    if not raw:
        return None
    result: dict[int, list[str]] = {}
    for k, v in raw.items():
        try:
            sid = int(k)
        except (TypeError, ValueError):
            continue
        cols = [str(c) for c in (v or []) if str(c).strip()]
        if cols:
            result[sid] = cols
    return result or None


def _normalize_font_size_map(raw: dict[str, float] | None) -> dict[int, float] | None:
    if not raw:
        return None
    result: dict[int, float] = {}
    for k, v in raw.items():
        try:
            sid = int(k)
            size = float(v)
        except (TypeError, ValueError):
            continue
        if size > 0:
            result[sid] = size
    return result or None


# --- Request schemas ---


class GoogleSheetRequest(BaseModel):
    url_or_id: str = Field(..., min_length=3)


class TemplateSelectRequest(BaseModel):
    source: str = Field(..., pattern="^(builtin|saved|none)$")
    key_or_name: str = ""


class PresetExportRequest(BaseModel):
    template_name: str = ""
    template_cover_layout_index: int = 0
    template_body_layout_index: int = 1
    template_shape_column_map: dict[str, list[str]] = Field(default_factory=dict)
    template_shape_value_separator: str = "\n"
    template_shape_font_size_map: dict[str, float] = Field(default_factory=dict)
    template_text_font_name: str | None = None
    template_group_rows_per_slide: int = 1
    reveal_template_shapes: bool = False
    theme_name: str | None = None
    layout_mode: str | None = None
    background_style: str | None = None
    auto_advance_seconds: float | None = None
    logo_position: str | None = None
    logo_width_inches: float | None = None


class GenerateDeckRequest(BaseModel):
    data_id: str
    sheet_name: str | None = None
    template_id: str | None = None
    deck_title: str = "Vocabulary Deck"
    title_col: str
    subtitle_col: str | None = None
    content_cols: list[str] = Field(default_factory=list)
    theme_name: str = "Ocean"
    layout_mode: str = "auto"
    background_style: str = "soft_shapes"
    cover_index: int = 0
    body_index: int = 1
    shape_column_map: dict[str, list[str]] | None = None
    shape_value_separator: str = "\n"
    shape_font_size_map: dict[str, float] | None = None
    text_font_name: str | None = None
    rows_per_slide: int = Field(default=1, ge=1, le=20)
    reveal_shapes: bool = False
    auto_advance_seconds: float | None = None
    logo_id: str | None = None
    use_default_logo: bool = True
    logo_position: str = "top_right"
    logo_width_inches: float = Field(default=1.0, ge=0.2, le=4.0)
    image_column: str | None = None
    image_position: str = "right_panel"
    max_slides: int | None = None


# --- FastAPI application ---

app = FastAPI(
    title="ExcelToPowerPoint API",
    version="2.0.0",
    description="Backend API tốc độ cao cho công cụ chuyển đổi Excel/CSV/Google Sheets sang PowerPoint.",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=[
        "http://localhost:5173",
        "http://127.0.0.1:5173",
        "http://localhost:4173",
        "http://127.0.0.1:4173",
        "http://localhost:8000",
        "http://127.0.0.1:8000",
    ],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.get("/api/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.get("/api/meta")
def get_meta() -> dict[str, Any]:
    return {
        "themes": available_theme_names(),
        "layout_modes": available_layout_modes(),
        "background_styles": available_background_styles(),
        "builtin_templates": [
            {
                "key": t.key,
                "name": t.name,
                "description": t.description,
                "category": t.category,
                "has_animations": t.has_animations,
                "recommended_rows_per_slide": t.recommended_rows_per_slide,
            }
            for t in BUILTIN_TEMPLATES
            if t.key != "none"
        ],
        "saved_templates": _list_saved_templates(),
        "default_logo": {
            "available": DEFAULT_LOGO_PATH.exists(),
            "name": DEFAULT_LOGO_PATH.name if DEFAULT_LOGO_PATH.exists() else "",
        },
        "fonts": ["Giữ font template", "Arial", "Calibri", "Aptos", "Yu Gothic", "Meiryo"],
        "separators": [
            {"label": "Xuống dòng", "value": "\n"},
            {"label": "Dấu cách", "value": " "},
            {"label": "Dấu gạch ngang", "value": " - "},
            {"label": "Dấu phẩy", "value": ", "},
        ],
        "logo_positions": [
            {"label": "Góc trên phải", "value": "top_right"},
            {"label": "Góc trên trái", "value": "top_left"},
            {"label": "Góc dưới phải", "value": "bottom_right"},
            {"label": "Góc dưới trái", "value": "bottom_left"},
            {"label": "Giữa slide", "value": "center"},
        ],
        "image_positions": [
            {"label": "Khung phải (mẫu kèm hình)", "value": "right_panel"},
            {"label": "Góc dưới phải", "value": "bottom_right"},
            {"label": "Góc trên phải", "value": "top_right"},
            {"label": "Góc dưới trái", "value": "bottom_left"},
            {"label": "Giữa slide", "value": "center"},
        ],
    }


@app.post("/api/data/upload")
async def upload_data_file(file: UploadFile = File(...)) -> dict[str, Any]:
    file_bytes = await file.read()
    file_name = file.filename or "data.xlsx"
    lower = file_name.lower()
    data_id = _digest_bytes(file_bytes)

    try:
        if lower.endswith(".csv"):
            df = read_csv_bytes(file_bytes, source_name=file_name)
            sheets = ["CSV"]
            current_sheet = "CSV"
            _DATA_STORE.set(
                data_id,
                {
                    "kind": "csv",
                    "file_name": file_name,
                    "file_bytes": file_bytes,
                    "sheets": sheets,
                    "frames": {"CSV": df},
                },
            )
        else:
            sheets = list_excel_sheets(file_bytes)
            if not sheets:
                raise ValueError("File Excel không có sheet nào.")
            current_sheet = sheets[0]
            df = read_excel_bytes(file_bytes, sheet_name=current_sheet)
            _DATA_STORE.set(
                data_id,
                {
                    "kind": "xlsx",
                    "file_name": file_name,
                    "file_bytes": file_bytes,
                    "sheets": sheets,
                    "frames": {current_sheet: df},
                },
            )
    except ValueError as ex:
        raise HTTPException(status_code=400, detail=str(ex)) from ex
    except Exception as ex:
        raise HTTPException(status_code=400, detail=f"Không thể đọc file dữ liệu: {ex}") from ex

    return {
        "data_id": data_id,
        "file_name": file_name,
        "is_csv": lower.endswith(".csv"),
        "sheets": sheets,
        "current_sheet": current_sheet,
        **_dataframe_summary(df),
    }


@app.get("/api/data/{data_id}/sheet")
def switch_excel_sheet(data_id: str, name: str = Query(...)) -> dict[str, Any]:
    try:
        record, df, selected_sheet = _get_dataset_frame(data_id, name)
    except ValueError as ex:
        raise HTTPException(status_code=400, detail=str(ex)) from ex
    return {
        "data_id": data_id,
        "file_name": record["file_name"],
        "is_csv": record["kind"] == "csv",
        "sheets": record["sheets"],
        "current_sheet": selected_sheet,
        **_dataframe_summary(df),
    }


@app.post("/api/data/google-sheet")
def load_google_sheet(payload: GoogleSheetRequest) -> dict[str, Any]:
    try:
        df = read_google_sheet(payload.url_or_id.strip())
    except ValueError as ex:
        raise HTTPException(status_code=400, detail=str(ex)) from ex
    except Exception as ex:
        raise HTTPException(status_code=400, detail=f"Không thể tải Google Sheets: {ex}") from ex

    data_id = _digest_bytes(f"gsheet:{payload.url_or_id.strip()}:{len(df)}".encode("utf-8"))
    _DATA_STORE.set(
        data_id,
        {
            "kind": "gsheet",
            "file_name": "Google Sheets",
            "file_bytes": None,
            "sheets": ["Google Sheets"],
            "frames": {"Google Sheets": df},
        },
    )
    return {
        "data_id": data_id,
        "file_name": "Google Sheets",
        "is_csv": True,
        "sheets": ["Google Sheets"],
        "current_sheet": "Google Sheets",
        **_dataframe_summary(df),
    }


@app.post("/api/templates/upload")
async def upload_template(
    file: UploadFile = File(...),
    save_to_library: bool = Form(False),
) -> dict[str, Any]:
    file_bytes = await file.read()
    file_name = file.filename or "template.pptx"
    try:
        _validate_pptx_bytes(file_bytes)
    except ValueError as ex:
        raise HTTPException(status_code=400, detail=str(ex)) from ex

    saved_filename: str | None = None
    if save_to_library:
        target_dir = ensure_user_template_dir()
        target = target_dir / _sanitize_template_name(file_name)
        target.write_bytes(file_bytes)
        saved_filename = target.name

    template_id = _digest_bytes(file_bytes)
    _TEMPLATE_STORE.set(template_id, {"name": file_name, "bytes": file_bytes})
    slides = preview_template_slide_titles(file_bytes, max_items=80)
    return {
        "template_id": template_id,
        "name": file_name,
        "saved_filename": saved_filename,
        "slides": slides,
        "slide_count": len(slides),
        "saved_templates": _list_saved_templates(),
    }


@app.post("/api/templates/{template_id}/save")
def save_cached_template(template_id: str) -> dict[str, Any]:
    record = _TEMPLATE_STORE.get(template_id)
    if record is None:
        raise HTTPException(status_code=404, detail="Không tìm thấy template trong phiên.")
    target_dir = ensure_user_template_dir()
    target = target_dir / _sanitize_template_name(record["name"])
    target.write_bytes(record["bytes"])
    return {
        "saved_filename": target.name,
        "saved_templates": _list_saved_templates(),
    }


@app.post("/api/templates/select")
def select_template(payload: TemplateSelectRequest) -> dict[str, Any]:
    if payload.source == "none":
        return {"template_id": None, "name": "", "slides": [], "slide_count": 0}

    if payload.source == "builtin":
        file_bytes = create_builtin_template_bytes(payload.key_or_name)
        if not file_bytes:
            raise HTTPException(status_code=404, detail=f"Không tìm thấy mẫu tích hợp '{payload.key_or_name}'.")
        name = f"{payload.key_or_name}.pptx"
    else:
        target: Path | None = None
        for directory in (USER_TEMPLATE_DIR, BUNDLED_TEMPLATE_DIR):
            candidate = directory / Path(payload.key_or_name).name
            if candidate.exists() and candidate.is_file():
                target = candidate
                break
        if target is None:
            raise HTTPException(status_code=404, detail=f"Không tìm thấy template đã lưu '{payload.key_or_name}'.")
        file_bytes = target.read_bytes()
        name = target.name

    template_id = _digest_bytes(file_bytes)
    _TEMPLATE_STORE.set(template_id, {"name": name, "bytes": file_bytes})
    slides = preview_template_slide_titles(file_bytes, max_items=80)
    return {
        "template_id": template_id,
        "name": name,
        "slides": slides,
        "slide_count": len(slides),
    }


@app.get("/api/templates/builtin/{key}/thumbnail")
def get_builtin_template_thumbnail(
    key: str,
    slide: int = Query(default=1, ge=0, le=20),
    w: int = Query(default=420, ge=160, le=1280),
) -> Response:
    cache_key = f"builtin_thumb:{key}:{slide}:{w}"
    cached = _PREVIEW_PNG_STORE.get(cache_key)
    if cached is not None:
        return Response(content=cached["bytes"], media_type="image/png", headers={"Cache-Control": "max-age=3600"})
    tpl_bytes = create_builtin_template_bytes(key)
    if not tpl_bytes:
        raise HTTPException(status_code=404, detail=f"Không tìm thấy mẫu '{key}'.")
    png_bytes = render_pptx_slide_preview(tpl_bytes, slide, width=w)
    if not png_bytes:
        raise HTTPException(status_code=404, detail="Không render được ảnh thu nhỏ mẫu.")
    _PREVIEW_PNG_STORE.set(cache_key, {"bytes": png_bytes})
    return Response(content=png_bytes, media_type="image/png", headers={"Cache-Control": "max-age=3600"})


@app.get("/api/templates/saved/{filename}/thumbnail")
def get_saved_template_thumbnail(
    filename: str,
    slide: int = Query(default=0, ge=0, le=20),
    w: int = Query(default=420, ge=160, le=1280),
) -> Response:
    safe_name = Path(filename).name
    target: Path | None = None
    for directory in (USER_TEMPLATE_DIR, BUNDLED_TEMPLATE_DIR):
        candidate = directory / safe_name
        if candidate.exists() and candidate.is_file():
            target = candidate
            break
    if target is None:
        raise HTTPException(status_code=404, detail="Không tìm thấy template.")
    mtime = target.stat().st_mtime_ns
    cache_key = f"saved_thumb:{safe_name}:{mtime}:{slide}:{w}"
    cached = _PREVIEW_PNG_STORE.get(cache_key)
    if cached is not None:
        return Response(content=cached["bytes"], media_type="image/png", headers={"Cache-Control": "max-age=600"})
    png_bytes = render_pptx_slide_preview(target.read_bytes(), slide, width=w)
    if not png_bytes:
        raise HTTPException(status_code=404, detail="Không render được ảnh thu nhỏ.")
    _PREVIEW_PNG_STORE.set(cache_key, {"bytes": png_bytes})
    return Response(content=png_bytes, media_type="image/png", headers={"Cache-Control": "max-age=600"})


@app.delete("/api/templates/saved/{filename}")
def delete_saved_template(filename: str) -> dict[str, Any]:
    safe_name = Path(filename).name
    if not safe_name.lower().endswith(".pptx"):
        raise HTTPException(status_code=400, detail="Tên file template không hợp lệ.")

    candidates = [USER_TEMPLATE_DIR / safe_name]
    if not getattr(sys, "frozen", False):
        candidates.append(BUNDLED_TEMPLATE_DIR / safe_name)

    target = next(
        (path for path in candidates if path.exists() and path.is_file() and _is_deletable_template(path)),
        None,
    )
    if target is None:
        raise HTTPException(status_code=404, detail="Không tìm thấy template hoặc template không thể xóa.")
    target.unlink()
    return {"deleted": safe_name, "saved_templates": _list_saved_templates()}


@app.get("/api/templates/{template_id}/slides/{slide_index}/inspect")
def inspect_template_slide(template_id: str, slide_index: int) -> dict[str, Any]:
    record = _TEMPLATE_STORE.get(template_id)
    if record is None:
        raise HTTPException(status_code=404, detail="Template không còn trong phiên.")
    shapes = preview_template_text_shapes(record["bytes"], slide_index)
    slide_width = int(shapes[0]["slide_width"]) if shapes else 12192000
    slide_height = int(shapes[0]["slide_height"]) if shapes else 6858000
    enriched_shapes: list[dict[str, Any]] = []
    for s in shapes:
        sw = max(int(s.get("slide_width") or slide_width), 1)
        sh = max(int(s.get("slide_height") or slide_height), 1)
        enriched_shapes.append(
            {
                **s,
                "left_pct": round(int(s["left"]) / sw * 100, 3),
                "top_pct": round(int(s["top"]) / sh * 100, 3),
                "width_pct": round(int(s["width"]) / sw * 100, 3),
                "height_pct": round(int(s["height"]) / sh * 100, 3),
            }
        )
    return {
        "template_id": template_id,
        "slide_index": slide_index,
        "slide_width": slide_width,
        "slide_height": slide_height,
        "aspect_ratio": round(slide_width / max(slide_height, 1), 4),
        "shapes": enriched_shapes,
    }


@app.get("/api/templates/{template_id}/slides/{slide_index}/image")
def get_template_slide_image(
    template_id: str,
    slide_index: int,
    highlight_index: int | None = Query(default=None),
) -> Response:
    record = _TEMPLATE_STORE.get(template_id)
    if record is None:
        raise HTTPException(status_code=404, detail="Template không còn trong phiên.")
    png_bytes = preview_template_slide_detail(
        record["bytes"],
        slide_index,
        width=960,
        highlight_index=highlight_index,
    )
    if not png_bytes:
        raise HTTPException(status_code=404, detail="Không thể render ảnh slide mẫu.")
    return Response(content=png_bytes, media_type="image/png", headers={"Cache-Control": "max-age=300"})


@app.post("/api/logo/upload")
async def upload_logo(file: UploadFile = File(...)) -> dict[str, Any]:
    file_bytes = await file.read()
    if not file_bytes:
        raise HTTPException(status_code=400, detail="File logo trống.")
    logo_id = _digest_bytes(file_bytes)
    file_name = file.filename or "logo.png"
    _LOGO_STORE.set(logo_id, {"name": file_name, "bytes": file_bytes})
    return {"logo_id": logo_id, "name": file_name, "size_bytes": len(file_bytes)}


@app.post("/api/presets/parse")
async def parse_uploaded_preset(file: UploadFile = File(...)) -> dict[str, Any]:
    raw = await file.read()
    try:
        parsed = parse_preset_json(raw)
    except ValueError as ex:
        raise HTTPException(status_code=400, detail=str(ex)) from ex
    # Convert int dict keys back to string for JSON transport
    return {
        **parsed,
        "template_shape_column_map": {str(k): v for k, v in parsed["template_shape_column_map"].items()},
        "template_shape_font_size_map": {str(k): v for k, v in parsed["template_shape_font_size_map"].items()},
    }


@app.post("/api/presets/export")
def export_preset(payload: PresetExportRequest) -> Response:
    preset = build_mapping_preset(
        template_cover_layout_index=payload.template_cover_layout_index,
        template_body_layout_index=payload.template_body_layout_index,
        template_shape_column_map=_normalize_shape_map(payload.template_shape_column_map),
        template_shape_value_separator=payload.template_shape_value_separator,
        template_shape_font_size_map=_normalize_font_size_map(payload.template_shape_font_size_map),
        template_text_font_name=payload.template_text_font_name,
        template_group_rows_per_slide=payload.template_group_rows_per_slide,
        reveal_template_shapes=payload.reveal_template_shapes,
        theme_name=payload.theme_name,
        layout_mode=payload.layout_mode,
        background_style=payload.background_style,
        auto_advance_seconds=payload.auto_advance_seconds,
        logo_position=payload.logo_position,
        logo_width_inches=payload.logo_width_inches,
        template_name=payload.template_name,
    )
    stem = _sanitize_filename(Path(payload.template_name or "template").stem, "template")
    return Response(
        content=serialize_preset_json(preset),
        media_type="application/json",
        headers={"Content-Disposition": _content_disposition(f"preset_{stem}.json")},
    )


@app.post("/api/deck/preview-sample")
def preview_sample_slide(
    payload: GenerateDeckRequest,
    sample_index: int = Query(default=0, ge=0, le=500),
    w: int = Query(default=800, ge=320, le=1600),
) -> Response:
    """Render 1 sample body slide on demand with response caching."""
    cache_signature = _digest_bytes(
        f"sample:{sample_index}:{w}:{payload.model_dump_json()}".encode("utf-8")
    )
    cached = _PREVIEW_PNG_STORE.get(cache_signature)
    if cached is not None:
        return Response(content=cached["bytes"], media_type="image/png", headers={"Cache-Control": "max-age=120"})

    _, df, _ = _get_dataset_frame(payload.data_id, payload.sheet_name)
    template_bytes: bytes | None = None
    if payload.template_id:
        tpl_record = _TEMPLATE_STORE.get(payload.template_id)
        if tpl_record is not None:
            template_bytes = tpl_record["bytes"]

    shape_map = _normalize_shape_map(payload.shape_column_map)
    font_size_map = _normalize_font_size_map(payload.shape_font_size_map)
    rows_per_slide = max(1, min(20, int(payload.rows_per_slide or 1)))

    total_groups = max(1, (len(df) + rows_per_slide - 1) // rows_per_slide)
    safe_group = min(sample_index, total_groups - 1)
    start = safe_group * rows_per_slide
    sample_df = df.iloc[start : start + rows_per_slide].reset_index(drop=True)
    if sample_df.empty:
        raise HTTPException(status_code=400, detail="Không có dòng dữ liệu nào để xem mẫu.")

    title_col = payload.title_col if payload.title_col in sample_df.columns else str(sample_df.columns[0])
    content_cols = [c for c in payload.content_cols if c in sample_df.columns]
    if not content_cols and not shape_map:
        content_cols = [c for c in sample_df.columns if c != title_col][:3]

    logo_bytes = _resolve_logo_bytes(payload.logo_id, payload.use_default_logo)
    text_font = None if not payload.text_font_name or payload.text_font_name == "Giữ font template" else payload.text_font_name

    options = DeckOptions(
        deck_title=payload.deck_title.strip() or "Generated Deck",
        slide_title_column=title_col,
        slide_content_columns=content_cols,
        subtitle_column=(payload.subtitle_col if payload.subtitle_col in sample_df.columns else None),
        theme_name=payload.theme_name,
        layout_mode=payload.layout_mode,
        background_style=payload.background_style,
        template_pptx_bytes=template_bytes,
        template_cover_layout_index=payload.cover_index,
        template_body_layout_index=payload.body_index,
        template_shape_column_map=shape_map,
        template_shape_value_separator=payload.shape_value_separator,
        template_shape_font_size_map=font_size_map,
        template_text_font_name=text_font,
        template_group_rows_per_slide=rows_per_slide,
        reveal_template_shapes=False,
        logo_image_bytes=logo_bytes,
        logo_position=payload.logo_position,
        logo_width_inches=payload.logo_width_inches,
        image_column=(payload.image_column if payload.image_column in sample_df.columns else None),
        image_position=payload.image_position,
        max_slides=1,
    )
    pptx_bytes = create_pptx_bytes(sample_df, options)
    png_bytes = render_pptx_slide_preview(pptx_bytes, 1, width=w)
    if not png_bytes:
        raise HTTPException(status_code=500, detail="Không render được ảnh slide mẫu.")
    _PREVIEW_PNG_STORE.set(cache_signature, {"bytes": png_bytes})
    return Response(content=png_bytes, media_type="image/png", headers={"Cache-Control": "max-age=120"})


@app.post("/api/deck/generate")
def generate_deck(payload: GenerateDeckRequest) -> dict[str, Any]:
    _, df, _ = _get_dataset_frame(payload.data_id, payload.sheet_name)
    template_bytes: bytes | None = None
    if payload.template_id:
        tpl_record = _TEMPLATE_STORE.get(payload.template_id)
        if tpl_record is None:
            raise HTTPException(status_code=404, detail="Template không còn trong phiên. Vui lòng chọn lại.")
        template_bytes = tpl_record["bytes"]

    shape_map = _normalize_shape_map(payload.shape_column_map)
    font_size_map = _normalize_font_size_map(payload.shape_font_size_map)
    if not payload.content_cols and not shape_map:
        raise HTTPException(status_code=400, detail="Cần chọn ít nhất 1 cột nội dung hoặc ánh xạ ít nhất 1 vùng văn bản.")
    if payload.title_col not in df.columns:
        raise HTTPException(status_code=400, detail="Cột tiêu đề không tồn tại trong dữ liệu.")

    logo_bytes = _resolve_logo_bytes(payload.logo_id, payload.use_default_logo)
    max_slides = payload.max_slides if payload.max_slides and payload.max_slides > 0 else None
    text_font = None if not payload.text_font_name or payload.text_font_name == "Giữ font template" else payload.text_font_name

    t0 = time.perf_counter()
    try:
        options = DeckOptions(
            deck_title=payload.deck_title.strip() or "Generated Deck",
            slide_title_column=payload.title_col,
            slide_content_columns=payload.content_cols,
            subtitle_column=payload.subtitle_col or None,
            theme_name=payload.theme_name,
            layout_mode=payload.layout_mode,
            background_style=payload.background_style,
            template_pptx_bytes=template_bytes,
            template_cover_layout_index=payload.cover_index,
            template_body_layout_index=payload.body_index,
            template_shape_column_map=shape_map,
            template_shape_value_separator=payload.shape_value_separator,
            template_shape_font_size_map=font_size_map,
            template_text_font_name=text_font,
            template_group_rows_per_slide=payload.rows_per_slide,
            auto_advance_seconds=payload.auto_advance_seconds if payload.auto_advance_seconds and payload.auto_advance_seconds > 0 else None,
            reveal_template_shapes=payload.reveal_shapes,
            logo_image_bytes=logo_bytes,
            logo_position=payload.logo_position,
            logo_width_inches=payload.logo_width_inches,
            image_column=payload.image_column or None,
            image_position=payload.image_position,
            max_slides=max_slides,
        )
        pptx_bytes = create_pptx_bytes(df, options)
    except Exception as ex:
        raise HTTPException(status_code=400, detail=f"Lỗi khi tạo PowerPoint: {ex}") from ex

    elapsed_ms = round((time.perf_counter() - t0) * 1000, 1)
    deck_id = _digest_bytes(pptx_bytes)
    slide_count = get_pptx_slide_count(pptx_bytes)
    _DECK_STORE.set(deck_id, {"bytes": pptx_bytes, "slide_count": slide_count})

    return {
        "deck_id": deck_id,
        "slide_count": slide_count,
        "size_bytes": len(pptx_bytes),
        "elapsed_ms": elapsed_ms,
    }


@app.get("/api/deck/{deck_id}/download")
def download_deck(deck_id: str, filename: str = Query(default="slides.pptx")) -> Response:
    record = _DECK_STORE.get(deck_id)
    if record is None:
        raise HTTPException(status_code=404, detail="File PowerPoint đã hết hạn trong bộ nhớ đệm. Hãy bấm tạo lại.")
    clean = _sanitize_filename(filename, "slides.pptx")
    if not clean.lower().endswith(".pptx"):
        clean = f"{clean}.pptx"
    return Response(
        content=record["bytes"],
        media_type="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        headers={"Content-Disposition": _content_disposition(clean)},
    )


@app.get("/api/deck/{deck_id}/slides/{slide_index}/preview")
def preview_generated_slide(
    deck_id: str,
    slide_index: int,
    w: int = Query(default=1280, ge=160, le=1920),
) -> Response:
    record = _DECK_STORE.get(deck_id)
    if record is None:
        raise HTTPException(status_code=404, detail="Không tìm thấy bộ slide trong bộ nhớ đệm.")
    cache_key = f"{deck_id}:{slide_index}:{w}"
    cached = _PREVIEW_PNG_STORE.get(cache_key)
    if cached is not None:
        png_bytes = cached["bytes"]
    else:
        png_bytes = render_pptx_slide_preview(record["bytes"], slide_index, width=w)
        if not png_bytes:
            raise HTTPException(status_code=404, detail="Không render được ảnh slide.")
        _PREVIEW_PNG_STORE.set(cache_key, {"bytes": png_bytes})
    return Response(content=png_bytes, media_type="image/png", headers={"Cache-Control": "max-age=600"})


@app.post("/api/deck/batch-zip")
def generate_batch_zip(payload: GenerateDeckRequest, filename: str = Query(default="slides_batch.zip")) -> Response:
    record = _DATA_STORE.get(payload.data_id)
    if record is None or record["kind"] != "xlsx" or not record["file_bytes"]:
        raise HTTPException(status_code=400, detail="Xuất ZIP hàng loạt chỉ áp dụng cho file Excel (.xlsx).")

    template_bytes: bytes | None = None
    if payload.template_id:
        tpl_record = _TEMPLATE_STORE.get(payload.template_id)
        if tpl_record is None:
            raise HTTPException(status_code=404, detail="Template không còn trong phiên.")
        template_bytes = tpl_record["bytes"]

    sheet_map = read_excel_all_sheets(record["file_bytes"])
    if not sheet_map:
        raise HTTPException(status_code=400, detail="Không có sheet nào có dữ liệu để xuất.")

    raw_shape_map = _normalize_shape_map(payload.shape_column_map)
    font_size_map = _normalize_font_size_map(payload.shape_font_size_map)
    logo_bytes = _resolve_logo_bytes(payload.logo_id, payload.use_default_logo)
    max_slides = payload.max_slides if payload.max_slides and payload.max_slides > 0 else None
    text_font = None if not payload.text_font_name or payload.text_font_name == "Giữ font template" else payload.text_font_name

    tasks: list[tuple[str, pd.DataFrame, DeckOptions]] = []
    for sheet_name, df in sheet_map.items():
        title_col, content_cols, subtitle_col = suggest_columns(df)
        sheet_shape_map = _filter_shape_map_for_columns(raw_shape_map, list(df.columns), payload.rows_per_slide)
        if not content_cols and not sheet_shape_map:
            continue
        options = DeckOptions(
            deck_title=f"{payload.deck_title.strip() or 'Generated Deck'} - {sheet_name}",
            slide_title_column=title_col,
            slide_content_columns=content_cols,
            subtitle_column=subtitle_col,
            theme_name=payload.theme_name,
            layout_mode=payload.layout_mode,
            background_style=payload.background_style,
            template_pptx_bytes=template_bytes,
            template_cover_layout_index=payload.cover_index,
            template_body_layout_index=payload.body_index,
            template_shape_column_map=sheet_shape_map,
            template_shape_value_separator=payload.shape_value_separator,
            template_shape_font_size_map=font_size_map if sheet_shape_map else None,
            template_text_font_name=text_font,
            template_group_rows_per_slide=payload.rows_per_slide,
            auto_advance_seconds=payload.auto_advance_seconds if payload.auto_advance_seconds and payload.auto_advance_seconds > 0 else None,
            reveal_template_shapes=payload.reveal_shapes,
            logo_image_bytes=logo_bytes,
            logo_position=payload.logo_position,
            logo_width_inches=payload.logo_width_inches,
            image_column=(payload.image_column if payload.image_column and payload.image_column in df.columns else None),
            image_position=payload.image_position,
            max_slides=max_slides,
        )
        tasks.append((sheet_name, df, options))

    if not tasks:
        raise HTTPException(status_code=400, detail="Không có sheet nào hợp lệ để tạo file PowerPoint.")

    def _run_task(item: tuple[str, pd.DataFrame, DeckOptions]) -> tuple[str, bytes]:
        sheet_name, df, options = item
        return sheet_name, create_pptx_bytes(df, options)

    max_workers = min(4, len(tasks))
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        rendered = list(executor.map(_run_task, tasks))

    zip_buf = io.BytesIO()
    used_names: set[str] = set()
    with zipfile.ZipFile(zip_buf, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for sheet_name, pptx_data in rendered:
            safe_sheet = _sanitize_filename(sheet_name, "sheet")
            entry = f"{safe_sheet}.pptx"
            suffix = 2
            while entry.lower() in used_names:
                entry = f"{safe_sheet}_{suffix}.pptx"
                suffix += 1
            used_names.add(entry.lower())
            zf.writestr(entry, pptx_data)

    clean_zip = _sanitize_filename(filename, "slides_batch.zip")
    if not clean_zip.lower().endswith(".zip"):
        clean_zip = f"{clean_zip}.zip"
    return Response(
        content=zip_buf.getvalue(),
        media_type="application/zip",
        headers={"Content-Disposition": _content_disposition(clean_zip)},
    )


# --- Serve built React/Vite SPA automatically when present ---

_FRONTEND_DIST = resource_root() / "frontend" / "dist"
if (_FRONTEND_DIST / "assets").exists():
    app.mount("/assets", StaticFiles(directory=str(_FRONTEND_DIST / "assets")), name="frontend-assets")


@app.get("/favicon.svg", include_in_schema=False)
@app.get("/favicon.ico", include_in_schema=False)
def serve_favicon():
    for candidate in (
        _FRONTEND_DIST / "favicon.svg",
        resource_root() / "frontend" / "public" / "favicon.svg",
    ):
        if candidate.exists():
            return FileResponse(str(candidate), media_type="image/svg+xml")
    raise HTTPException(status_code=404, detail="Favicon not found.")


@app.get("/", include_in_schema=False)
def serve_spa_root():
    index_file = _FRONTEND_DIST / "index.html"
    if index_file.exists():
        return FileResponse(str(index_file))
    return {
        "message": "ExcelToPowerPoint FastAPI backend is running. Open /docs for Swagger UI or build frontend/dist.",
    }
