from __future__ import annotations

import hashlib
import io
import inspect
import re
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

try:
    from src.runtime_paths import (
        bundled_template_dir,
        ensure_user_template_dir,
        resource_root,
    )
except ImportError:
    from runtime_paths import bundled_template_dir, ensure_user_template_dir, resource_root
from PIL import Image

try:
    from src import data_loader as _data_loader
    from src.generator import (
        available_background_styles,
        DeckOptions,
        available_layout_modes,
        available_theme_names,
        create_pptx_bytes,
        preview_template_slide_detail,
        preview_template_slide_titles,
        preview_template_text_shapes,
        get_pptx_slide_count,
        render_pptx_slide_preview,
        suggest_columns,
    )
    from src.presets import build_mapping_preset, parse_preset_json, serialize_preset_json
    from src.template_library import available_builtin_templates, create_builtin_template_bytes, get_builtin_template_by_name
except ImportError:
    import data_loader as _data_loader
    from generator import (
        available_background_styles,
        DeckOptions,
        available_layout_modes,
        available_theme_names,
        create_pptx_bytes,
        preview_template_slide_detail,
        preview_template_slide_titles,
        preview_template_text_shapes,
        get_pptx_slide_count,
        render_pptx_slide_preview,
        suggest_columns,
    )
    from presets import build_mapping_preset, parse_preset_json, serialize_preset_json
    from template_library import available_builtin_templates, create_builtin_template_bytes, get_builtin_template_by_name


list_excel_sheets = _data_loader.list_excel_sheets
read_excel_bytes = _data_loader.read_excel_bytes
read_google_sheet = _data_loader.read_google_sheet
read_csv_bytes = getattr(_data_loader, "read_csv_bytes", None)
read_excel_all_sheets = getattr(_data_loader, "read_excel_all_sheets", None)


if read_csv_bytes is None:
    def read_csv_bytes(file_bytes: bytes, source_name: str = "File CSV") -> pd.DataFrame:
        df = pd.read_csv(io.BytesIO(file_bytes))
        return _data_loader.validate_dataframe(_data_loader.normalize_dataframe(df), source_name)


if read_excel_all_sheets is None:
    def read_excel_all_sheets(file_bytes: bytes) -> dict[str, pd.DataFrame]:
        """Compatibility fallback for older cached data_loader modules."""
        result: dict[str, pd.DataFrame] = {}
        for sheet in list_excel_sheets(file_bytes):
            df = read_excel_bytes(file_bytes, sheet_name=sheet)
            if not df.empty:
                result[sheet] = df
        return result


st.set_page_config(page_title="Excel/Sheets to PowerPoint", page_icon=":material/slideshow:", layout="wide")


def _inject_workspace_css() -> None:
    st.markdown(
        """
        <style>
        :root {
            --workspace-bg: #171b1f;
            --workspace-surface: #1e2429;
            --workspace-surface-raised: #252c32;
            --workspace-border: #303840;
            --workspace-border-soft: #293138;
            --workspace-text: #d6dce2;
            --workspace-muted: #929ca6;
            --workspace-accent: #8793dc;
            --workspace-accent-soft: rgba(135, 147, 220, .13);
            --workspace-success: #73b99b;
        }
        .stApp { background: var(--workspace-bg); }
        [data-testid="stAppViewContainer"] { background: var(--workspace-bg); }
        [data-testid="stHeader"] { background: rgba(32, 36, 40, .92); }
        .block-container { max-width: 1520px; padding-top: 4rem; padding-bottom: 3rem; }
        [data-testid="stVerticalBlockBorderWrapper"] { border-color: var(--workspace-border-soft); background: rgba(30, 36, 41, .58); }
        .st-key-mapping-panel { border-color: #3b4650 !important; background: #1c2227 !important; }
        [data-testid="stExpander"] { border-color: var(--workspace-border-soft); background: rgba(30, 36, 41, .42); }
        .workspace-appbar {
            display: flex; align-items: center; justify-content: space-between; gap: 1.25rem;
            padding: .2rem 0 .85rem; border-bottom: 1px solid var(--workspace-border-soft);
        }
        .workspace-brand { display: flex; align-items: center; gap: .7rem; }
        .workspace-brand-mark {
            width: 2rem; height: 2rem; display: grid; place-items: center;
            border: 1px solid rgba(130, 144, 255, .55); border-radius: 7px;
            color: #c9d0ff; background: var(--workspace-accent-soft); font-size: 1.05rem;
        }
        .workspace-brand-title { color: var(--workspace-text); font-size: 1.05rem; font-weight: 700; letter-spacing: -.01em; }
        .workspace-brand-subtitle { color: var(--workspace-muted); font-size: .78rem; margin-top: .12rem; }
        .workspace-progress {
            display: grid; grid-template-columns: repeat(4, minmax(0, 1fr)); gap: .25rem;
            margin: .65rem 0 .9rem; padding: .25rem; border: 1px solid var(--workspace-border-soft);
            border-radius: 7px; background: rgba(30, 36, 41, .55);
        }
        .workspace-step {
            display: flex; align-items: center; gap: .45rem; min-width: 0;
            color: var(--workspace-muted); font-size: .72rem; padding: .48rem .6rem;
            border: 1px solid transparent; border-radius: 5px; background: transparent;
        }
        .workspace-step-number {
            display: grid; place-items: center; flex: 0 0 1.35rem; height: 1.35rem;
            border-radius: 50%; border: 1px solid var(--workspace-border); font-size: .68rem; font-weight: 700;
        }
        .workspace-step.active { color: var(--workspace-text); border-color: rgba(135, 147, 220, .55); background: var(--workspace-accent-soft); }
        .workspace-step.active .workspace-step-number { color: #f4f5ff; border-color: var(--workspace-accent); background: var(--workspace-accent); }
        .workspace-step.complete { color: #acd1bf; border-color: rgba(115, 185, 155, .28); }
        .workspace-step.complete .workspace-step-number { color: #17201b; border-color: var(--workspace-success); background: var(--workspace-success); }
        .workspace-section-title {
            display: flex; align-items: center; gap: .5rem; color: var(--workspace-text);
            font-size: .9rem; font-weight: 700; margin: 1.1rem 0 .25rem;
        }
        .workspace-section-title::before { content: ''; width: 3px; height: 1rem; border-radius: 3px; background: var(--workspace-accent); }
        .workspace-section-caption { color: var(--workspace-muted); font-size: .78rem; margin: 0 0 .6rem; }
        .panel-eyebrow { color: #9aa9bd; font-size: .66rem; font-weight: 800; letter-spacing: .14em; margin-bottom: .15rem; }
        .panel-title { color: var(--workspace-text); font-size: .88rem; font-weight: 700; margin-bottom: .15rem; }
        .panel-caption { color: var(--workspace-muted); font-size: .72rem; line-height: 1.35; }
        [data-testid="stFileUploaderDropzone"] { background: rgba(37, 44, 50, .62); border-color: var(--workspace-border); }
        [data-testid="stDataFrame"] { border: 1px solid var(--workspace-border); border-radius: 7px; overflow: hidden; }
        [data-testid="stHorizontalBlock"] { gap: .8rem; }
        .mapping-workspace, .preview-frame, .export-summary {
            border: 1px solid var(--workspace-border); border-radius: 8px; background: rgba(30, 36, 41, .58);
            padding: .8rem; margin: .5rem 0 .9rem;
        }
        .preview-frame { background: #20262b; box-shadow: inset 0 0 0 1px rgba(255,255,255,.025); }
        .mapping-toolbar {
            padding: .55rem .65rem; margin: .35rem 0 .7rem; border: 1px solid var(--workspace-border-soft);
            border-radius: 7px; background: rgba(8, 12, 18, .42);
        }
        .mapping-pane-label {
            color: #e4e9f5; font-size: .74rem; font-weight: 800; letter-spacing: .1em;
            text-transform: uppercase; margin: .15rem 0 .45rem;
        }
        .mapping-pane-copy { color: #b6bfcf; font-size: .78rem; line-height: 1.45; margin-bottom: .55rem; }
        .mapping-steps { display: flex; flex-wrap: wrap; gap: .35rem; margin: .35rem 0 .75rem; }
        .mapping-step { padding: .28rem .55rem; border: 1px solid var(--workspace-border-soft); border-radius: 999px; color: #aab3c2; font-size: .72rem; font-weight: 600; }
        .mapping-step.active { color: #f2f4ff; border-color: rgba(130, 144, 255, .8); background: rgba(135, 147, 220, .28); }
        .shape-picker-panel {
            padding: .65rem; border: 1px solid var(--workspace-border-soft); border-radius: 7px;
            background: rgba(8, 12, 18, .4); min-height: 100%;
        }
        .shape-picker-panel img { border: 1px solid var(--workspace-border); border-radius: 5px; max-width: 100%; height: auto; object-fit: contain; }
        [data-testid="stImage"] img { max-width: 100%; height: auto; }
        .selected-shape-summary {
            display: flex; align-items: center; flex-wrap: wrap; gap: .5rem .7rem;
            padding: .7rem .85rem; margin: .6rem 0 .8rem; border: 1px solid rgba(135, 147, 220, .45);
            border-left: 4px solid var(--workspace-accent); border-radius: 6px;
            background: rgba(135, 147, 220, .16); color: #f2f4ff;
        }
        .selected-shape-label {
            color: #c3cbf5; font-size: .7rem; font-weight: 800; text-transform: uppercase; letter-spacing: .08em;
        }
        .selected-shape-sample {
            flex: 1 1 100%; color: #dde2f5; font-size: .8rem; line-height: 1.4;
            white-space: normal; overflow-wrap: break-word;
        }
        .st-key-canvas-shape-selector { margin-top: .65rem; }
        .st-key-canvas-shape-selector .stButton button {
            min-height: 2.45rem; padding: .25rem .4rem; font-size: .72rem;
            line-height: 1.15; white-space: normal; text-align: left;
        }
        .st-key-canvas-shape-selector [data-testid="stHorizontalBlock"] { gap: .4rem; }
        .sortable-component.vertical { width: 100%; }
        .status-chip {
            display: inline-flex; align-items: center; gap: .3rem; padding: .22rem .5rem;
            border: 1px solid var(--workspace-border); border-radius: 999px; color: var(--workspace-muted); font-size: .7rem;
        }
        .status-chip.active { color: #c9d0ff; border-color: rgba(130, 144, 255, .55); background: var(--workspace-accent-soft); }
        .stButton button, [data-testid="stDownloadButton"] button { border-radius: 6px; font-weight: 600; }
        .stButton button[kind="primary"], [data-testid="stDownloadButton"] button[kind="primary"] { box-shadow: 0 4px 14px rgba(124, 140, 255, .17); }
        div[data-testid="stVerticalBlockBorderWrapper"] { background: rgba(17, 24, 33, .62); border-color: var(--workspace-border); }
        .workspace-shell { margin-top: .35rem; }
        div[data-testid="stVerticalBlockBorderWrapper"] > div { gap: .45rem; }
        .st-key-export-footer {
            margin-top: 1rem;
            padding: .65rem .85rem .75rem;
            background: rgba(23, 27, 31, .98);
            border: 1px solid #3b4650;
            border-radius: 8px;
            box-shadow: 0 8px 24px rgba(0, 0, 0, .18);
        }
        .st-key-export-footer > div { width: 100%; margin: 0 auto; }
        .st-key-export-footer h3 { margin: 0; font-size: .86rem; }
        .st-key-export-footer [data-testid="stHorizontalBlock"] { align-items: end; }
        @media (max-width: 700px) {
            .st-key-export-footer { padding: .55rem .65rem .65rem; bottom: .35rem; }
            .st-key-export-footer [data-testid="stHorizontalBlock"] { flex-wrap: wrap; }
        }
        [data-testid="stColumn"] > div[data-testid="stVerticalBlock"] { height: max-content; }
        @media (max-width: 900px) {
            .workspace-appbar { align-items: flex-start; flex-direction: column; }
            .workspace-progress { grid-template-columns: repeat(2, minmax(0, 1fr)); }
            /* Streamlit keeps columns side by side on narrow viewports. Stack the
               workspace and the mapping editor so controls remain readable. */
            /* Streamlit columns do not stack by default. Stack the outer workspace
               and the mapping editor so each control group keeps usable width. */
            [data-testid="stHorizontalBlock"]:has(.st-key-mapping-panel) {
                flex-direction: column !important;
                gap: .9rem !important;
            }
            [data-testid="stHorizontalBlock"]:has(.st-key-mapping-panel) > [data-testid="stColumn"] {
                width: 100% !important;
                max-width: 100% !important;
                flex: 1 1 100% !important;
            }
            .st-key-mapping-panel [data-testid="stHorizontalBlock"] {
                flex-direction: column !important;
                gap: .65rem !important;
            }
            .st-key-mapping-panel [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] {
                width: 100% !important;
                max-width: 100% !important;
                flex: 1 1 100% !important;
            }
            .st-key-mapping-panel .mapping-toolbar [data-testid="stHorizontalBlock"] {
                flex-direction: column !important;
                gap: .35rem !important;
            }
            .st-key-mapping-panel .mapping-toolbar [data-testid="stColumn"] {
                min-width: 0 !important;
            }
            .st-key-mapping-panel .shape-picker-panel {
                min-height: auto;
            }
            .st-key-mapping-panel .shape-picker-panel [data-testid="stHorizontalBlock"] {
                flex-direction: row !important;
                gap: .35rem !important;
            }
            .st-key-mapping-panel .shape-picker-panel [data-testid="stHorizontalBlock"] > [data-testid="stColumn"] {
                width: auto !important;
                max-width: none !important;
                flex: 1 1 0 !important;
            }
            .st-key-mapping-panel [data-testid="stDataFrame"] {
                max-width: 100%;
                overflow-x: auto;
            }
        }
        @media (max-width: 640px) {
            .block-container { padding-left: .8rem; padding-right: .8rem; }
            .workspace-progress { grid-template-columns: 1fr; }
        }
        </style>
        """,
        unsafe_allow_html=True,
    )


def _render_progress_header(
    active_step: int = 1,
    complete_through: int = 0,
    target=None,
) -> None:
    steps = ["Chọn template", "Ánh xạ dữ liệu", "Cấu hình slide", "Xuất file"]
    step_html = []
    for index, label in enumerate(steps):
        state = "complete" if index < complete_through else "active" if index == active_step else ""
        marker = "✓" if state == "complete" else str(index + 1)
        step_html.append(
            f'<div class="workspace-step {state}"><span class="workspace-step-number">{marker}</span>'
            f'<span>{label}</span></div>'
        )
    (target or st).markdown(f'<div class="workspace-progress">{"".join(step_html)}</div>', unsafe_allow_html=True)


def _render_section_heading(title: str, caption: str | None = None) -> None:
    st.markdown(f'<div class="workspace-section-title">{title}</div>', unsafe_allow_html=True)
    if caption:
        st.markdown(f'<div class="workspace-section-caption">{caption}</div>', unsafe_allow_html=True)


_inject_workspace_css()

st.markdown(
    """
    <div class="workspace-appbar">
        <div class="workspace-brand">
            <div class="workspace-brand-mark">▦</div>
            <div>
                <div class="workspace-brand-title">PowerPoint Generator</div>
                <div class="workspace-brand-subtitle">Tạo bài trình chiếu tự động từ Excel, CSV hoặc Google Sheets</div>
            </div>
        </div>
    </div>
    """,
    unsafe_allow_html=True,
)
progress_slot = st.empty()

with st.container(border=True, key="data-source-panel"):
    source_header_col, source_control_col = st.columns([2, 3], vertical_alignment="center")
    with source_header_col:
        st.markdown('<div class="panel-eyebrow">NGUỒN DỮ LIỆU</div>', unsafe_allow_html=True)
        st.caption("Chọn bảng tính để tạo bộ slide trình chiếu.")
    with source_control_col:
        if hasattr(st, "segmented_control"):
            source = st.segmented_control(
                "Nguồn dữ liệu",
                ["Excel / CSV", "Google Sheets"],
                default="Excel / CSV",
                label_visibility="collapsed",
            ) or "Excel / CSV"
        else:
            source = st.radio(
                "Nguồn dữ liệu",
                ["Excel / CSV", "Google Sheets"],
                horizontal=True,
                label_visibility="collapsed",
            )

DEFAULT_LOGO_PATH = resource_root() / "assets" / "logo_nhinhi.png"
BUNDLED_TEMPLATE_DIR = bundled_template_dir()
USER_TEMPLATE_DIR = ensure_user_template_dir()


def _sanitize_output_name(value: str, fallback: str) -> str:
    cleaned = (value or "").strip()
    if not cleaned:
        cleaned = fallback
    for ch in ["\\", "/", ":", "*", "?", '"', "<", ">", "|"]:
        cleaned = cleaned.replace(ch, "_")
    return cleaned


def _sanitize_template_file_name(value: str) -> str:
    cleaned = re.sub(r"[^\w\-. ]+", "_", (value or "").strip())
    cleaned = cleaned.replace(" ", "_")
    if not cleaned:
        cleaned = "template"
    if not cleaned.lower().endswith(".pptx"):
        cleaned = f"{cleaned}.pptx"
    return cleaned


def _list_user_templates() -> list[Path]:
    templates: dict[str, Path] = {}
    for directory in (BUNDLED_TEMPLATE_DIR, USER_TEMPLATE_DIR):
        if directory.exists():
            for path in directory.glob("*.pptx"):
                templates[path.name.lower()] = path
    return sorted(templates.values(), key=lambda p: p.stat().st_mtime, reverse=True)


def _bytes_digest(data: bytes | None) -> str:
    if not data:
        return "empty"
    return hashlib.sha256(data).hexdigest()[:12]


def _is_user_managed_template(path: Path) -> bool:
    try:
        path.resolve().relative_to(USER_TEMPLATE_DIR.resolve())
        return True
    except ValueError:
        return False


def _save_user_template(file_name: str, file_bytes: bytes) -> Path:
    _validate_template_bytes(file_bytes)
    target_dir = ensure_user_template_dir()
    target = target_dir / _sanitize_template_file_name(file_name)
    target.write_bytes(file_bytes)
    return target


def _delete_user_template(template_path: Path) -> bool:
    if not _is_user_managed_template(template_path):
        return False
    if template_path.exists() and template_path.is_file():
        template_path.unlink()
        return True
    return False


def _filter_shape_map_for_columns(
    shape_column_map: dict[int, list[str]] | None,
    columns: list[str],
    rows_per_slide: int,
) -> dict[int, list[str]] | None:
    if not shape_column_map:
        return None
    valid_columns = set(columns)
    filtered: dict[int, list[str]] = {}
    for shape_id, mapped_cols in shape_column_map.items():
        kept: list[str] = []
        for col in mapped_cols:
            if col in valid_columns:
                kept.append(col)
                continue
            base_col, dot, idx_str = col.rpartition(".")
            if dot and base_col in valid_columns and idx_str.isdigit():
                if rows_per_slide <= 1 or 1 <= int(idx_str) <= rows_per_slide:
                    kept.append(col)
        if kept:
            filtered[shape_id] = kept
    return filtered or None


def _validate_template_bytes(file_bytes: bytes) -> None:
    if not file_bytes or not zipfile.is_zipfile(io.BytesIO(file_bytes)):
        raise ValueError("File template không phải PPTX hợp lệ.")
    try:
        from pptx import Presentation

        Presentation(io.BytesIO(file_bytes))
    except Exception as ex:
        raise ValueError(f"Không thể đọc template PPTX: {ex}") from ex


def _make_deck_options(**kwargs) -> DeckOptions:
    """Build DeckOptions safely even when runtime module is older/cached."""
    supported = set(inspect.signature(DeckOptions).parameters.keys())
    filtered = {k: v for k, v in kwargs.items() if k in supported}
    return DeckOptions(**filtered)


def _arrow_safe_preview(df: pd.DataFrame) -> pd.DataFrame:
    """Convert mixed object columns to strings to avoid Arrow serialization errors."""
    safe_df = df.copy()
    safe_df.columns = [str(c) for c in safe_df.columns]
    for col in safe_df.columns:
        if safe_df[col].dtype == "object":
            safe_df[col] = safe_df[col].map(lambda v: "" if pd.isna(v) else str(v))
    return safe_df


@st.cache_data(show_spinner=False, max_entries=8)
def _read_default_logo(path_str: str) -> bytes | None:
    p = Path(path_str)
    if p.exists() and p.is_file():
        return p.read_bytes()
    return None


@st.cache_data(show_spinner=False, max_entries=16)
def _cached_builtin_template_bytes(key: str) -> bytes | None:
    return create_builtin_template_bytes(key)


@st.cache_data(show_spinner=False, max_entries=16)
def _cached_read_template_file(path_str: str, mtime_ns: int) -> bytes:
    return Path(path_str).read_bytes()


@st.cache_data(show_spinner=False, max_entries=16)
def _cached_validate_template_bytes(digest: str, _file_bytes: bytes) -> bool:
    _validate_template_bytes(_file_bytes)
    return True


@st.cache_data(show_spinner=False, max_entries=16)
def _cached_template_slide_titles(digest: str, _template_pptx_bytes: bytes) -> list[dict[str, object]]:
    return preview_template_slide_titles(_template_pptx_bytes, max_items=80)


@st.cache_data(show_spinner=False, max_entries=32)
def _cached_template_text_shapes(digest: str, _template_pptx_bytes: bytes, slide_index: int) -> list[dict[str, object]]:
    return preview_template_text_shapes(_template_pptx_bytes, slide_index)


@st.cache_data(show_spinner=False, max_entries=64)
def _cached_template_slide_detail(
    digest: str,
    _template_pptx_bytes: bytes,
    slide_index: int,
    highlight_index: int | None = None,
    width: int = 640,
    height: int | None = None,
) -> bytes:
    supported = inspect.signature(preview_template_slide_detail).parameters
    kwargs: dict[str, object] = {}
    if "width" in supported:
        kwargs["width"] = width
    if height is not None and "height" in supported:
        kwargs["height"] = height
    if highlight_index is not None and "highlight_index" in supported:
        kwargs["highlight_index"] = highlight_index
    return preview_template_slide_detail(_template_pptx_bytes, slide_index, **kwargs)


def _shape_at_preview_coordinates(
    text_shapes: list[dict[str, object]],
    click_x: int,
    click_y: int,
    preview_width: int = 640,
    preview_height: int = 360,
) -> dict[str, object] | None:
    matches: list[dict[str, object]] = []
    for shape in text_shapes:
        slide_width = int(shape.get("slide_width", 0))
        slide_height = int(shape.get("slide_height", 0))
        if not slide_width or not slide_height:
            continue
        left = int(shape["left"]) / slide_width * preview_width
        top = int(shape["top"]) / slide_height * preview_height
        right = (int(shape["left"]) + int(shape["width"])) / slide_width * preview_width
        bottom = (int(shape["top"]) + int(shape["height"])) / slide_height * preview_height
        if left <= click_x <= right and top <= click_y <= bottom:
            matches.append(shape)
    if not matches:
        return None
    return min(matches, key=lambda shape: int(shape["width"]) * int(shape["height"]))


SHAPE_PICKER_WIDTH = 420
SHAPE_PICKER_HEIGHT = 236


@st.cache_data(show_spinner=False, max_entries=16)
def _cached_generated_slide_count(digest: str, _pptx_bytes: bytes) -> int:
    return get_pptx_slide_count(_pptx_bytes)


@st.cache_data(show_spinner=False, max_entries=64)
def _cached_generated_slide_preview(digest: str, _pptx_bytes: bytes, slide_index: int) -> bytes:
    return render_pptx_slide_preview(_pptx_bytes, slide_index)


@st.cache_data(show_spinner=False, max_entries=16)
def _cached_excel_sheet_names(digest: str, _file_bytes: bytes) -> list[str]:
    return list_excel_sheets(_file_bytes)


@st.cache_data(show_spinner=False, max_entries=16)
def _cached_excel_sheet(digest: str, _file_bytes: bytes, sheet_name: str) -> pd.DataFrame:
    return read_excel_bytes(_file_bytes, sheet_name=sheet_name)


@st.cache_data(show_spinner=False, max_entries=16)
def _cached_csv_bytes(digest: str, _file_bytes: bytes) -> pd.DataFrame:
    return read_csv_bytes(_file_bytes)


@st.cache_data(show_spinner=False, max_entries=8)
def _cached_excel_sheets(digest: str, _file_bytes: bytes) -> dict[str, pd.DataFrame]:
    return read_excel_all_sheets(_file_bytes)


@st.cache_data(show_spinner=False, ttl="5m", max_entries=32)
def _cached_google_sheet(sheet_url_or_id: str) -> pd.DataFrame:
    return read_google_sheet(sheet_url_or_id)


def _suggest_dated_output_name(source_name: str | None, extension: str) -> str:
    raw = (source_name or "").strip()
    stem = re.sub(r"\.(xlsx|xls|csv)$", "", raw, flags=re.IGNORECASE).strip()
    clean_stem = _sanitize_output_name(stem, "slides")
    date_tag = datetime.now().strftime("%d-%m-%Y")
    return f"{clean_stem}_{date_tag}.{extension}"


def load_df_from_excel() -> tuple[pd.DataFrame | None, bytes | None, list[str], str]:
    uploaded = st.file_uploader("Tải lên file Excel (.xlsx) hoặc CSV", type=["xlsx", "csv"])
    if not uploaded:
        return None, None, [], ""

    file_bytes = uploaded.getvalue()
    file_digest = _bytes_digest(file_bytes)
    st.session_state.uploaded_source_name = uploaded.name or "slides"
    file_name = (uploaded.name or "").lower()
    if file_name.endswith(".csv"):
        st.session_state.current_excel_sheet = "csv"
        df = _cached_csv_bytes(file_digest, file_bytes)
        return df, None, [], file_digest

    sheet_names = _cached_excel_sheet_names(file_digest, file_bytes)
    if not sheet_names:
        st.warning("File Excel không có sheet nào.")
        return None, file_bytes, [], file_digest

    sheet_name = st.selectbox(
        "Chọn sheet để xem trước",
        sheet_names,
        index=0,
        key="excel_sheet_selector",
    )
    st.session_state.current_excel_sheet = sheet_name
    df = _cached_excel_sheet(file_digest, file_bytes, sheet_name)

    return df, file_bytes, sheet_names, file_digest


def _batch_export_zip(
    file_bytes: bytes,
    base_title: str,
    theme_name: str,
    layout_mode: str,
    background_style: str,
    template_pptx_bytes: bytes | None,
    template_cover_layout_index: int,
    template_body_layout_index: int,
    template_shape_column_map: dict[int, list[str]] | None,
    template_shape_value_separator: str,
    template_shape_font_size_map: dict[int, float] | None,
    template_text_font_name: str | None,
    template_group_rows_per_slide: int,
    auto_advance_seconds: float | None,
    reveal_template_shapes: bool,
    logo_image_bytes: bytes | None,
    logo_position: str,
    logo_width_inches: float,
    max_slides: int | None,
    progress_callback=None,
) -> bytes:
    file_digest = _bytes_digest(file_bytes)
    sheet_map = _cached_excel_sheets(file_digest, file_bytes)
    if not sheet_map:
        raise ValueError("Không có sheet nào có dữ liệu để xuất file.")

    tasks: list[tuple[int, str, pd.DataFrame, DeckOptions]] = []
    for order_idx, (sheet_name, df) in enumerate(sheet_map.items()):
        title_col, content_cols, subtitle_col = suggest_columns(df)
        sheet_shape_map = _filter_shape_map_for_columns(
            template_shape_column_map,
            list(df.columns),
            int(template_group_rows_per_slide),
        )
        if not content_cols and not sheet_shape_map:
            continue

        options = _make_deck_options(
            deck_title=f"{base_title} - {sheet_name}",
            slide_title_column=title_col,
            slide_content_columns=content_cols,
            subtitle_column=subtitle_col,
            theme_name=theme_name,
            layout_mode=layout_mode,
            background_style=background_style,
            template_pptx_bytes=template_pptx_bytes,
            template_cover_layout_index=template_cover_layout_index,
            template_body_layout_index=template_body_layout_index,
            template_shape_column_map=sheet_shape_map,
            template_shape_value_separator=template_shape_value_separator,
            template_shape_font_size_map=template_shape_font_size_map if sheet_shape_map else None,
            template_text_font_name=template_text_font_name,
            template_group_rows_per_slide=template_group_rows_per_slide,
            auto_advance_seconds=auto_advance_seconds,
            reveal_template_shapes=reveal_template_shapes,
            logo_image_bytes=logo_image_bytes,
            logo_position=logo_position,
            logo_width_inches=logo_width_inches,
            max_slides=max_slides,
        )
        tasks.append((order_idx, sheet_name, df, options))

    total = len(tasks)
    if total == 0:
        raise ValueError("Không có sheet nào hợp lệ để tạo file PowerPoint.")

    rendered: dict[int, tuple[str, bytes]] = {}
    max_workers = min(4, total)
    if max_workers == 1:
        order_idx, sheet_name, df, options = tasks[0]
        rendered[order_idx] = (sheet_name, create_pptx_bytes(df, options))
        if progress_callback:
            progress_callback(1, 1, sheet_name)
    else:
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            future_map = {
                executor.submit(create_pptx_bytes, df, options): (order_idx, sheet_name)
                for order_idx, sheet_name, df, options in tasks
            }
            done_count = 0
            for future in as_completed(future_map):
                order_idx, sheet_name = future_map[future]
                rendered[order_idx] = (sheet_name, future.result())
                done_count += 1
                if progress_callback:
                    progress_callback(done_count, total, sheet_name)

    zip_buffer = io.BytesIO()
    used_names: set[str] = set()
    with zipfile.ZipFile(zip_buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for order_idx in sorted(rendered.keys()):
            sheet_name, pptx_data = rendered[order_idx]
            safe_sheet = _sanitize_output_name(sheet_name, "sheet")
            output_file = f"{safe_sheet}.pptx"
            suffix = 2
            while output_file.lower() in used_names:
                output_file = f"{safe_sheet}_{suffix}.pptx"
                suffix += 1
            used_names.add(output_file.lower())
            zf.writestr(output_file, pptx_data)

    return zip_buffer.getvalue()


def load_df_from_google_sheets() -> pd.DataFrame | None:
    value = st.text_input("Điền URL hoặc Sheet ID")
    if not value:
        return None

    if st.button("Tải dữ liệu Google Sheets"):
        with st.spinner("Đang tải dữ liệu..."):
            return _cached_google_sheet(value.strip())
    return None


if "df" not in st.session_state:
    st.session_state.df = None
if "excel_bytes" not in st.session_state:
    st.session_state.excel_bytes = None
if "excel_sheets" not in st.session_state:
    st.session_state.excel_sheets = []
if "current_excel_sheet" not in st.session_state:
    st.session_state.current_excel_sheet = None
if "excel_sheet_context" not in st.session_state:
    st.session_state.excel_sheet_context = None
if "generated_pptx" not in st.session_state:
    st.session_state.generated_pptx = None
if "generated_pptx_digest" not in st.session_state:
    st.session_state.generated_pptx_digest = ""
if "generated_output_name" not in st.session_state:
    st.session_state.generated_output_name = "slides.pptx"
if "slideshow_index" not in st.session_state:
    st.session_state.slideshow_index = 0
if "data_source" not in st.session_state:
    st.session_state.data_source = source
elif st.session_state.data_source != source:
    st.session_state.data_source = source
    st.session_state.df = None
    st.session_state.excel_bytes = None
    st.session_state.excel_sheets = []
    st.session_state.generated_pptx = None
    st.session_state.generated_output_name = "slides.pptx"
    st.session_state.slideshow_index = 0

try:
    if source == "Excel / CSV":
        df, excel_bytes, excel_sheets, file_digest = load_df_from_excel()
        if df is not None:
            next_sheet_context = (file_digest, st.session_state.current_excel_sheet)
            if st.session_state.get("last_uploaded_digest") != file_digest:
                st.session_state.last_uploaded_digest = file_digest
                source_name = st.session_state.get("uploaded_source_name") or "slides"
                st.session_state["output_file_name"] = _suggest_dated_output_name(source_name, "pptx")
                st.session_state["batch_zip_file_name"] = _suggest_dated_output_name(source_name, "zip")
            if st.session_state.excel_sheet_context != next_sheet_context:
                st.session_state.excel_sheet_context = next_sheet_context
                st.session_state.generated_pptx = None
                st.session_state.generated_output_name = "slides.pptx"
                st.session_state.slideshow_index = 0
            st.session_state.df = df
            st.session_state.excel_bytes = excel_bytes
            st.session_state.excel_sheets = excel_sheets
        elif st.session_state.data_source == "Excel / CSV":
            st.session_state.df = None
            st.session_state.excel_bytes = None
            st.session_state.excel_sheets = []
    else:
        df = load_df_from_google_sheets()
        if df is not None:
            st.session_state.df = df
            st.session_state.generated_pptx = None
            st.session_state.slideshow_index = 0
except Exception as ex:
    st.error(f"Không thể đọc dữ liệu: {ex}")


df = st.session_state.df
if df is not None:
    if df.empty:
        st.warning("Dữ liệu trống, không thể tạo PowerPoint.")
        st.stop()

    # Keep setup compact in the left rail and use the right canvas for the
    # left-to-right mapping workflow.
    with st.container(key="workspace-shell"):
        workspace_cols = st.columns([1, 3], gap="large")
        config_rail, canvas = workspace_cols

    with config_rail:
        with st.expander("Cài đặt bản trình chiếu", expanded=False, icon=":material/tune:"):
            st.caption("Tùy chỉnh giao diện và thời lượng trình chiếu.")
            settings_cols = st.columns(2)
            with settings_cols[0]:
                theme_name = st.selectbox("Chủ đề màu", options=available_theme_names(), index=0)
                layout_mode = st.selectbox("Kiểu bố cục", options=available_layout_modes(), index=0)
                background_style = st.selectbox("Kiểu nền", options=available_background_styles(), index=1)
                max_slides = st.number_input("Số slide tối đa (0 = tất cả)", min_value=0, value=0, step=1)
            with settings_cols[1]:
                enable_auto_advance = st.checkbox("Tự động chuyển slide trong PPTX", value=False)
                auto_advance_seconds = st.number_input("Số giây mỗi slide", min_value=1.0, max_value=60.0, value=5.0, step=0.5, disabled=not enable_auto_advance)
                logo_positions = {"Góc trên phải": "top_right", "Góc trên trái": "top_left", "Góc dưới phải": "bottom_right", "Góc dưới trái": "bottom_left", "Giữa slide": "center"}
                logo_position_label = st.selectbox("Vị trí logo", options=list(logo_positions.keys()), index=0)
                logo_width_inches = st.number_input("Chiều rộng logo (inch)", min_value=0.2, max_value=4.0, value=1.0, step=0.1)
            logo_file = st.file_uploader("Logo trên mỗi slide", type=["png", "jpg", "jpeg", "webp"])
            uploaded_logo_bytes = logo_file.getvalue() if logo_file else None
            default_logo_bytes = _read_default_logo(str(DEFAULT_LOGO_PATH))
            logo_image_bytes = uploaded_logo_bytes if uploaded_logo_bytes else default_logo_bytes
            logo_position = logo_positions[logo_position_label]
            st.caption("Logo: file đã upload" if uploaded_logo_bytes else f"Logo: mặc định ({DEFAULT_LOGO_PATH.name})" if default_logo_bytes else "Logo: không sử dụng")
            auto_advance_value = float(auto_advance_seconds) if enable_auto_advance else None

        with st.container(border=True):
            _render_section_heading("Mẫu PowerPoint", "Chọn mẫu có sẵn hoặc tải lên file PowerPoint của bạn.")
            user_templates = _list_user_templates()
            template_sources = ["Upload PPTX"] + (["Thư viện đã lưu"] if user_templates else []) + ["Mẫu tích hợp sẵn", "Không dùng template"]
            template_mode = st.radio("Nguồn template", template_sources, horizontal=True, index=0)
            template_bytes = None
            template_download_name = None
            if template_mode == "Mẫu tích hợp sẵn":
                builtin_name = st.selectbox("Chọn phong cách", options=available_builtin_templates(), index=1)
                builtin_template = get_builtin_template_by_name(builtin_name)
                template_bytes = _cached_builtin_template_bytes(builtin_template.key)
                template_download_name = f"{builtin_template.key}.pptx"
                st.caption(builtin_template.description)
            elif template_mode == "Thư viện đã lưu":
                selected_path = st.selectbox(
                    "Chọn template đã lưu",
                    options=user_templates,
                    format_func=lambda p: f"{p.stem} ({'tự lưu' if _is_user_managed_template(p) else 'mặc định'})",
                )
                template_bytes = _cached_read_template_file(str(selected_path), selected_path.stat().st_mtime_ns)
                template_download_name = selected_path.name
                st.caption(f"Đang dùng template trong thư viện: {selected_path.name}")
                if _is_user_managed_template(selected_path):
                    if st.button("Xóa template này", icon=":material/delete:", key=f"delete_tpl_{selected_path.name}"):
                        if _delete_user_template(selected_path):
                            st.toast(f"Đã xóa template {selected_path.name}")
                            st.rerun()
            elif template_mode == "Upload PPTX":
                template_file = st.file_uploader("Tải lên template PPTX", type=["pptx"])
                if template_file:
                    try:
                        candidate_template_bytes = template_file.getvalue()
                        _cached_validate_template_bytes(_bytes_digest(candidate_template_bytes), candidate_template_bytes)
                        template_bytes = candidate_template_bytes
                    except ValueError as ex:
                        st.error(str(ex))
                template_download_name = template_file.name if template_file else None
                if template_bytes and template_download_name:
                    st.caption("Đang dùng template đã tải lên.")
                    if st.button("Lưu vào thư viện", icon=":material/bookmark_add:", key=f"save_tpl_{_bytes_digest(template_bytes)}"):
                        try:
                            saved_path = _save_user_template(template_download_name, template_bytes)
                            st.success(f"Đã lưu mẫu: {saved_path.name}")
                            st.rerun()
                        except Exception as ex:
                            st.error(f"Không thể lưu template: {ex}")
                else:
                    st.caption("Chưa tải lên template, sẽ dùng giao diện generator nội bộ.")
            else:
                st.caption("Sẽ dùng giao diện generator nội bộ.")
            if template_bytes and template_download_name:
                st.download_button(
                    "Tải template để xem thử",
                    data=template_bytes,
                    file_name=template_download_name,
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    icon=":material/download:",
                )
            template_digest = _bytes_digest(template_bytes) if template_bytes else ""
            template_cover_layout_index = 0
            template_body_layout_index = 1
            template_slide_titles = _cached_template_slide_titles(template_digest, template_bytes) if template_bytes else []
            if template_slide_titles:
                slide_indices = [item["index"] for item in template_slide_titles]
                title_by_index = {int(item["index"]): str(item["title"]) for item in template_slide_titles}
                def _slide_label(idx: int) -> str:
                    return f"{idx}: {title_by_index.get(int(idx), str(idx))}"
                cover_default = 0 if 0 in slide_indices else slide_indices[0]
                body_default = 1 if 1 in slide_indices else slide_indices[0]
                template_cover_layout_index = st.selectbox("Slide bìa mẫu (Cover)", slide_indices, index=slide_indices.index(cover_default), format_func=_slide_label)
                template_body_layout_index = st.selectbox("Slide nội dung mẫu (Body)", slide_indices, index=slide_indices.index(body_default), format_func=_slide_label)
                st.caption(f"Template có {len(template_slide_titles)} slide.")
            elif template_bytes:
                st.warning("Không đọc được danh sách slide từ template. Hãy thử file PPTX khác.")

        with st.container(border=True):
            _render_section_heading("Nội dung", "Chọn cột dùng làm tiêu đề và nội dung trên slide.")
            default_title, default_content, default_subtitle = suggest_columns(df)
            deck_title = st.text_input("Tên bộ slide", value="Vocabulary Deck")
            sheet_widget_suffix = str(st.session_state.get("current_excel_sheet") or "google-sheet")
            title_col = st.selectbox(
                "Cột tiêu đề slide",
                options=list(df.columns),
                index=list(df.columns).index(default_title),
                key=f"title_col_{sheet_widget_suffix}",
            )
            subtitle_col_options = ["(Không dùng)"] + list(df.columns)
            subtitle_selected = st.selectbox(
                "Cột phụ đề (tùy chọn)",
                subtitle_col_options,
                index=(subtitle_col_options.index(default_subtitle) if default_subtitle else 0),
                key=f"subtitle_col_{sheet_widget_suffix}",
            )
            content_cols = st.multiselect(
                "Cột nội dung bullet (chọn nhiều cột)",
                options=[c for c in df.columns if c != title_col],
                default=[c for c in default_content if c in df.columns and c != title_col],
                key=f"content_cols_{sheet_widget_suffix}",
            )
            preview_data_expander = st.expander("Xem trước dữ liệu", expanded=False, icon=":material/table_view:", on_change="rerun")
            if preview_data_expander.open:
                with preview_data_expander:
                    st.dataframe(_arrow_safe_preview(df.head(20)), width="stretch", height=260)

    max_slides_value = None if int(max_slides) == 0 else int(max_slides)
    template_shape_column_map: dict[int, list[str]] | None = None
    separator_options = {"Xuống dòng": "\n", "Dấu cách": " ", "Dấu gạch ngang": " - ", "Dấu phẩy": ", "}
    template_shape_value_separator = "\n"
    template_shape_font_size_map: dict[int, float] | None = None
    template_text_font_name: str | None = "Arial"
    template_group_rows_per_slide = 1
    reveal_template_shapes = False

    with canvas:
        if template_bytes:
            text_shapes = _cached_template_text_shapes(template_digest, template_bytes, int(template_body_layout_index))
            sheet_state_id = hashlib.sha256(
                str(st.session_state.get("current_excel_sheet") or "data").encode("utf-8")
            ).hexdigest()[:10]
            state_scope = f"{template_digest}_{sheet_state_id}_{template_body_layout_index}"
            canonical_mapping_key = f"canonical_shape_mapping_{state_scope}"
            canonical_font_size_key = f"canonical_shape_font_sizes_{state_scope}"
            mapping_revision_key = f"mapping_revision_{state_scope}"
            sep_widget_key = f"mapping_sep_{state_scope}"
            font_widget_key = f"mapping_font_{state_scope}"
            rows_widget_key = f"mapping_rows_{state_scope}"

            st.session_state.setdefault(canonical_mapping_key, {})
            st.session_state.setdefault(canonical_font_size_key, {})
            st.session_state.setdefault(mapping_revision_key, 0)
            st.session_state.setdefault(sep_widget_key, "Xuống dòng")
            st.session_state.setdefault(font_widget_key, "Giữ font template")
            st.session_state.setdefault(rows_widget_key, 1)

            with st.container(border=True, key="mapping-panel"):
                header_left, header_right = st.columns([3, 1], vertical_alignment="center")
                with header_left:
                    _render_section_heading("Ánh xạ nội dung", "Chọn vùng văn bản trên slide mẫu, sau đó gán cột dữ liệu tương ứng.")
                with header_right:
                    with st.popover("Preset JSON", icon=":material/save:", width="stretch"):
                        st.caption("Lưu hoặc nạp lại cấu hình ánh xạ để dùng lại cho Web UI và CLI (`--preset`).")
                        preset_upload = st.file_uploader(
                            "Nạp file preset (.json)",
                            type=["json"],
                            key=f"preset_upload_{state_scope}",
                        )
                        if preset_upload is not None:
                            if st.button("Áp dụng preset", type="primary", icon=":material/upload:", width="stretch", key=f"apply_preset_{state_scope}"):
                                try:
                                    loaded_preset = parse_preset_json(preset_upload.getvalue())
                                    st.session_state[canonical_mapping_key] = dict(loaded_preset["template_shape_column_map"])
                                    st.session_state[canonical_font_size_key] = dict(loaded_preset["template_shape_font_size_map"])
                                    sep_value = loaded_preset["template_shape_value_separator"]
                                    matched_sep_label = next(
                                        (label for label, val in separator_options.items() if val == sep_value),
                                        "Xuống dòng",
                                    )
                                    st.session_state[sep_widget_key] = matched_sep_label
                                    font_val = loaded_preset["template_text_font_name"] or "Giữ font template"
                                    valid_fonts = ["Arial", "Calibri", "Aptos", "Yu Gothic", "Meiryo", "Giữ font template"]
                                    st.session_state[font_widget_key] = font_val if font_val in valid_fonts else "Giữ font template"
                                    st.session_state[rows_widget_key] = int(loaded_preset["template_group_rows_per_slide"])
                                    st.session_state[mapping_revision_key] = int(st.session_state.get(mapping_revision_key, 0)) + 1
                                    st.toast("Đã áp dụng preset ánh xạ.")
                                    st.rerun()
                                except Exception as ex:
                                    st.error(str(ex))
                        current_preset = build_mapping_preset(
                            template_cover_layout_index=int(template_cover_layout_index),
                            template_body_layout_index=int(template_body_layout_index),
                            template_shape_column_map=st.session_state.get(canonical_mapping_key, {}),
                            template_shape_value_separator=separator_options.get(st.session_state.get(sep_widget_key, "Xuống dòng"), "\n"),
                            template_shape_font_size_map=st.session_state.get(canonical_font_size_key, {}),
                            template_text_font_name=(
                                None
                                if st.session_state.get(font_widget_key, "Giữ font template") == "Giữ font template"
                                else st.session_state.get(font_widget_key)
                            ),
                            template_group_rows_per_slide=int(st.session_state.get(rows_widget_key, 1)),
                            reveal_template_shapes=False,
                            theme_name=theme_name,
                            layout_mode=layout_mode,
                            background_style=background_style,
                            auto_advance_seconds=auto_advance_value,
                            logo_position=logo_position,
                            logo_width_inches=float(logo_width_inches),
                            template_name=template_download_name,
                        )
                        st.download_button(
                            "Tải preset hiện tại (.json)",
                            data=serialize_preset_json(current_preset),
                            file_name=f"preset_{_sanitize_output_name(Path(template_download_name or 'template').stem, 'template')}.json",
                            mime="application/json",
                            icon=":material/download:",
                            width="stretch",
                        )

                st.markdown('<div class="mapping-steps"><span class="mapping-step active">1 · Chọn vùng</span><span class="mapping-step">2 · Gán cột dữ liệu</span><span class="mapping-step">3 · Kiểm tra kết quả</span></div>', unsafe_allow_html=True)
                settings_cols = st.columns([2, 2, 1])
                with settings_cols[0]:
                    separator_label = st.selectbox("Cách nối nhiều cột trong cùng vùng", list(separator_options.keys()), key=sep_widget_key)
                with settings_cols[1]:
                    font_options = ["Arial", "Calibri", "Aptos", "Yu Gothic", "Meiryo", "Giữ font template"]
                    selected_font = st.selectbox("Font chữ đầu ra", font_options, key=font_widget_key)
                with settings_cols[2]:
                    template_group_rows_per_slide = st.number_input("Số dòng / slide", min_value=1, max_value=20, step=1, key=rows_widget_key, help="Số dòng dữ liệu được gom trên một slide.")
                template_text_font_name = None if selected_font == "Giữ font template" else selected_font
                template_shape_value_separator = separator_options[separator_label]
                if text_shapes:
                    shape_selection_key = f"selected_template_shape_{state_scope}"
                    drag_target_key = f"drag_target_shape_{state_scope}"
                    mode_tracker_key = f"last_mapping_mode_{state_scope}"

                    shape_ids = [int(shape["shape_id"]) for shape in text_shapes]
                    shape_by_id = {int(shape["shape_id"]): shape for shape in text_shapes}
                    if st.session_state.get(shape_selection_key) not in shape_ids:
                        st.session_state[shape_selection_key] = shape_ids[0]
                    selected_preview_shape_id = int(st.session_state[shape_selection_key])
                    selected_preview_shape = shape_by_id.get(selected_preview_shape_id)
                    selected_preview_index = int(selected_preview_shape["index"]) if selected_preview_shape else None

                    slide_w = int(text_shapes[0].get("slide_width") or 0)
                    slide_h = int(text_shapes[0].get("slide_height") or 0)
                    picker_width = SHAPE_PICKER_WIDTH
                    picker_height = (
                        max(120, int(round(picker_width * slide_h / slide_w)))
                        if slide_w > 0 and slide_h > 0
                        else SHAPE_PICKER_HEIGHT
                    )

                    click_preview_col, mapping_col = st.columns([2, 3], gap="medium")
                    with click_preview_col:
                        st.markdown('<div class="mapping-pane-label">Khung slide mẫu</div>', unsafe_allow_html=True)
                        st.markdown('<div class="mapping-pane-copy">Nhấn trực tiếp vào vùng văn bản nổi bật để chọn vùng cần gán cột.</div>', unsafe_allow_html=True)
                        slide_detail_bytes = _cached_template_slide_detail(
                            template_digest,
                            template_bytes,
                            int(template_body_layout_index),
                            highlight_index=selected_preview_index,
                            width=640,
                            height=max(120, int(round(640 * slide_h / slide_w))) if slide_w > 0 and slide_h > 0 else 360,
                        )
                        if slide_detail_bytes:
                            try:
                                from streamlit_image_coordinates import streamlit_image_coordinates
                            except ImportError:
                                st.warning("Chưa cài streamlit-image-coordinates. Chạy: pip install -r requirements.txt")
                                st.image(slide_detail_bytes, width="stretch")
                            else:
                                slide_image = Image.open(io.BytesIO(slide_detail_bytes)).convert("RGB").resize((picker_width, picker_height))
                                click = streamlit_image_coordinates(
                                    slide_image,
                                    width=picker_width,
                                    height=picker_height,
                                    use_column_width="always",
                                    cursor="crosshair",
                                    key=f"template_slide_click_{state_scope}",
                                )
                                if click and click.get("x") is not None and click.get("y") is not None:
                                    rendered_width = int(click.get("width") or picker_width)
                                    rendered_height = int(click.get("height") or picker_height)
                                    source_x = int(round(int(click["x"]) * picker_width / max(rendered_width, 1)))
                                    source_y = int(round(int(click["y"]) * picker_height / max(rendered_height, 1)))
                                    click_coordinates = (source_x, source_y)
                                    click_state_key = f"{shape_selection_key}_click"
                                    click_event_id = click.get("unix_time", click_coordinates)
                                    if st.session_state.get(click_state_key) != click_event_id:
                                        st.session_state[click_state_key] = click_event_id
                                        clicked_shape = _shape_at_preview_coordinates(
                                            text_shapes,
                                            click_coordinates[0],
                                            click_coordinates[1],
                                            preview_width=picker_width,
                                            preview_height=picker_height,
                                        )
                                        if clicked_shape:
                                            clicked_id = int(clicked_shape["shape_id"])
                                            if clicked_id != st.session_state.get(shape_selection_key):
                                                st.session_state[shape_selection_key] = clicked_id
                                                st.session_state[drag_target_key] = clicked_id
                                                st.rerun()
                        else:
                            st.info("Không render được ảnh slide mẫu.")

                        positioned_shapes = sorted(
                            text_shapes,
                            key=lambda shape: (int(shape.get("top", 0)), int(shape.get("left", 0))),
                        )
                        with st.container(key="canvas-shape-selector"):
                            st.markdown('<div class="mapping-pane-label">Điều hướng vùng văn bản</div>', unsafe_allow_html=True)
                            st.caption("Chọn trực tiếp vùng trên slide hoặc dùng nút tương ứng bên dưới.")
                            shape_button_cols = st.columns(3)
                            for shape_position, shape in enumerate(positioned_shapes):
                                button_shape_id = int(shape["shape_id"])
                                button_shape_index = int(shape["index"])
                                button_text = str(shape.get("text", "")).replace("\n", " / ").strip()
                                button_text = button_text[:28] or "Vùng văn bản trống"
                                with shape_button_cols[shape_position % 3]:
                                    if st.button(
                                        f"Vùng {button_shape_index}\n{button_text}",
                                        key=f"canvas_shape_select_{state_scope}_{button_shape_id}",
                                        type="primary" if button_shape_id == st.session_state.get(shape_selection_key) else "secondary",
                                        width="stretch",
                                    ):
                                        st.session_state[shape_selection_key] = button_shape_id
                                        st.session_state[drag_target_key] = button_shape_id
                                        st.rerun()
                    with mapping_col:
                        st.markdown('<div class="mapping-pane-label">Gán cột dữ liệu</div>', unsafe_allow_html=True)
                        st.markdown('<div class="mapping-pane-copy">Kéo thả cột vào vùng đang chọn hoặc chuyển sang chọn thủ công. Thay đổi được đồng bộ giữa hai chế độ.</div>', unsafe_allow_html=True)
                        mapping_source_columns = list(df.columns)
                        column_options = (
                            [f"{col}.{row_number}" for row_number in range(1, int(template_group_rows_per_slide) + 1) for col in mapping_source_columns]
                            if template_group_rows_per_slide > 1
                            else mapping_source_columns
                        )
                        st.caption(f"{len(mapping_source_columns)} cột dữ liệu × {int(template_group_rows_per_slide)} dòng/slide = {len(column_options)} mục có thể gán.")
                        mode_col, reset_col = st.columns([3, 1], vertical_alignment="bottom")
                        with mode_col:
                            mapping_mode = st.radio("Cách gán cột vào vùng văn bản", ["Kéo thả cột", "Chọn cột thủ công"], index=0, horizontal=True)
                        with reset_col:
                            if st.button("Xóa ánh xạ", icon=":material/restart_alt:", width="stretch", key=f"reset_mapping_{state_scope}"):
                                st.session_state[canonical_mapping_key] = {}
                                st.session_state[canonical_font_size_key] = {}
                                st.session_state[mapping_revision_key] = int(st.session_state.get(mapping_revision_key, 0)) + 1
                                st.rerun()

                        if st.session_state.get(mode_tracker_key) != mapping_mode:
                            st.session_state[mode_tracker_key] = mapping_mode
                            st.session_state[mapping_revision_key] = int(st.session_state.get(mapping_revision_key, 0)) + 1

                        revision = int(st.session_state.get(mapping_revision_key, 0))

                        if st.session_state.get(shape_selection_key) in shape_by_id:
                            st.session_state[drag_target_key] = int(st.session_state[shape_selection_key])
                        elif st.session_state.get(drag_target_key) not in shape_by_id:
                            st.session_state[drag_target_key] = shape_ids[0]
                        selected_shape_id = st.selectbox(
                            "Vùng đang chọn (nhấn vào khung slide để đổi nhanh)",
                            shape_ids,
                            format_func=lambda shape_id: f"Vùng {int(shape_by_id[shape_id]['index'])}: {str(shape_by_id[shape_id].get('text', '')).replace(chr(10), ' / ')[:60] or '(rỗng)'}",
                            key=drag_target_key,
                        )
                        st.session_state[shape_selection_key] = selected_shape_id
                        selected_shape = shape_by_id[selected_shape_id]
                        st.markdown(
                            '<div class="selected-shape-summary">'
                            '<span class="selected-shape-label">Vùng đang chọn</span>'
                            f'<strong>Vùng {int(selected_shape["index"])}</strong>'
                            f'<span class="selected-shape-sample">{str(selected_shape.get("text", "")).replace(chr(10), " / ")[:70] or "Vùng văn bản trống"}</span>'
                            '</div>',
                            unsafe_allow_html=True,
                        )

                        persisted_mapping = st.session_state.get(canonical_mapping_key, {})
                        mapped: dict[int, list[str]] = {
                            int(sid): [col for col in cols if col in column_options]
                            for sid, cols in persisted_mapping.items()
                            if int(sid) in shape_by_id
                        }
                        mapped = {sid: cols for sid, cols in mapped.items() if cols}

                        if mapping_mode == "Chọn cột thủ công":
                            manual_widget_key = f"manual_shape_map_{state_scope}_{int(template_group_rows_per_slide)}_{revision}_{selected_shape_id}"
                            st.session_state.setdefault(manual_widget_key, list(mapped.get(selected_shape_id, [])))
                            selected_manual_cols = st.multiselect(
                                "Cột dữ liệu cho vùng đang chọn",
                                column_options,
                                key=manual_widget_key,
                            )
                            if selected_manual_cols:
                                mapped[selected_shape_id] = list(selected_manual_cols)
                            else:
                                mapped.pop(selected_shape_id, None)
                            st.session_state[canonical_mapping_key] = mapped
                        else:
                            try:
                                from streamlit_sortables import sort_items
                            except ImportError:
                                st.warning("Chưa cài streamlit-sortables. Chạy: pip install streamlit-sortables")
                            else:
                                selected_cols = mapped.get(selected_shape_id, [])
                                used_by_other_shapes = {
                                    column
                                    for shape_id, columns in mapped.items()
                                    if shape_id != selected_shape_id
                                    for column in columns
                                }
                                unused_columns = [
                                    column
                                    for column in column_options
                                    if column not in used_by_other_shapes and column not in selected_cols
                                ]
                                drag_style = ".sortable-component.vertical { display: grid !important; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr) !important; gap: 12px; width: 100%; } .sortable-component.vertical .sortable-container { min-width: 0; width: 100%; border: 1px solid #3c4753; border-radius: 6px; overflow: hidden; background: #232a31; } .sortable-container-header { font-weight: 700; font-size: 13px; padding: 10px 12px; color: #eef1f7; background: #2d3540; border-bottom: 1px solid #3c4753; } .sortable-container-body { min-height: 220px; max-height: 390px; overflow-y: auto; padding: 8px; background: #1b2126; } .sortable-item, .sortable-item:hover { border: 1px solid #454f5c; border-radius: 4px; margin: 4px 0; padding: 9px 10px; color: #eef1f7; background: #2f3742; font-size: 13px; }"
                                sorted_containers = sort_items(
                                    [
                                        {"header": f"Cột chưa được gán ({len(unused_columns)})", "items": unused_columns},
                                        {"header": f"Vùng {int(selected_shape['index'])} ({len(selected_cols)} cột đã gán)", "items": selected_cols},
                                    ],
                                    multi_containers=True,
                                    direction="vertical",
                                    custom_style=drag_style,
                                    key=f"drag_drop_{state_scope}_{int(template_group_rows_per_slide)}_{revision}_{selected_shape_id}",
                                )
                                drag_mapped = {
                                    shape_id: columns
                                    for shape_id, columns in mapped.items()
                                    if shape_id != selected_shape_id
                                }
                                selected_items = list(sorted_containers[1].get("items") or [])
                                if selected_items:
                                    drag_mapped[selected_shape_id] = selected_items
                                st.session_state[canonical_mapping_key] = drag_mapped
                                mapped = drag_mapped

                        persisted_font_sizes: dict[int, float] = {
                            int(sid): float(size)
                            for sid, size in st.session_state.get(canonical_font_size_key, {}).items()
                            if int(sid) in shape_by_id and float(size) > 0
                        }
                        size_widget_key = f"shape_font_size_{state_scope}_{revision}_{selected_shape_id}"
                        st.session_state.setdefault(size_widget_key, float(persisted_font_sizes.get(selected_shape_id, 0.0)))
                        selected_size_value = st.number_input(
                            "Cỡ chữ riêng cho vùng đang chọn (pt)",
                            min_value=0.0,
                            max_value=120.0,
                            step=1.0,
                            key=size_widget_key,
                            help="Để 0 để giữ nguyên cỡ chữ gốc của template.",
                        )
                        if float(selected_size_value) > 0:
                            persisted_font_sizes[selected_shape_id] = float(selected_size_value)
                        else:
                            persisted_font_sizes.pop(selected_shape_id, None)
                        st.session_state[canonical_font_size_key] = persisted_font_sizes

                        mapping_overview = []
                        for shape in sorted(text_shapes, key=lambda item: (int(item["top"]), int(item["left"]))):
                            shape_id = int(shape["shape_id"])
                            mapped_columns = mapped.get(shape_id, [])
                            override_pt = persisted_font_sizes.get(shape_id)
                            mapping_overview.append(
                                {
                                    "Vùng": f"Vùng {int(shape['index'])}",
                                    "Nội dung mẫu": str(shape.get("text", "")).replace("\n", " / ")[:80] or "(rỗng)",
                                    "Cột dữ liệu được gán": ", ".join(mapped_columns) if mapped_columns else "Chưa gán",
                                    "Cỡ chữ": f"{override_pt:g} pt" if override_pt else "Mặc định",
                                }
                            )
                        template_shape_column_map = mapped or None
                        template_shape_font_size_map = persisted_font_sizes or None
                        reveal_template_shapes = st.checkbox(
                            "Hiệu ứng xuất hiện lần lượt các vùng văn bản đã gán (chỉ áp dụng khi slide mẫu chưa có animation).",
                            value=False,
                            disabled=not bool(template_shape_column_map),
                        )
                    st.markdown("#### Tổng quan các cột đã gán")
                    overview_df = pd.DataFrame(mapping_overview)
                    if not overview_df.empty:
                        st.dataframe(
                            overview_df.style.apply(
                                lambda row: [
                                    "background-color: rgba(154, 167, 255, .14); color: #e2e6ea;"
                                    if row["Cột dữ liệu được gán"] != "Chưa gán"
                                    else "color: #9aa3aa;"
                                    for _ in row
                                ],
                                axis=1,
                            ),
                            width="stretch",
                            hide_index=True,
                        )
                else:
                    st.info("Slide nội dung mẫu không có vùng văn bản nào để ánh xạ.")
        else:
            text_shapes = []
            st.info("Chưa chọn template. Bạn vẫn có thể tạo bộ slide bằng giao diện generator nội bộ.")

    # Rendered full-width below both columns so it never gets stranded under
    # the sticky header when the canvas column is shorter than the config rail.
    with st.container(border=True, key="export-footer"):
        st.markdown("### Xuất bản trình chiếu")
        is_export_ready = bool(content_cols or template_shape_column_map)
        export_state_label = "Sẵn sàng" if is_export_ready else "Cần chọn nội dung"
        st.session_state.setdefault(
            "output_file_name",
            _suggest_dated_output_name(st.session_state.get("uploaded_source_name") or "slides", "pptx"),
        )
        output_name = st.text_input(
            "Tên file tải xuống (.pptx)",
            key="output_file_name",
            help="Tên này được dùng cho file PowerPoint sau khi tạo.",
        )
        download_name = (output_name or "slides.pptx").strip()
        if not download_name.lower().endswith(".pptx"):
            download_name = f"{download_name}.pptx"
        has_batch = (
            source == "Excel / CSV"
            and bool(st.session_state.excel_bytes)
            and len(st.session_state.excel_sheets) > 1
        )
        export_cols = st.columns([1, 2, 2, 2] if has_batch else [1, 2, 2])
        with export_cols[0]:
            st.markdown(f'<span class="status-chip {"active" if is_export_ready else ""}">{export_state_label}</span>', unsafe_allow_html=True)
        if has_batch:
            st.session_state.setdefault(
                "batch_zip_file_name",
                _suggest_dated_output_name(st.session_state.get("uploaded_source_name") or "slides_batch", "zip"),
            )
            with export_cols[1]:
                zip_name = st.text_input("Tên file ZIP", key="batch_zip_file_name")
            with export_cols[2]:
                batch_clicked = st.button(
                    "Tạo ZIP từ tất cả sheet",
                    icon=":material/archive:",
                    disabled=not is_export_ready,
                )
            if batch_clicked:
                try:
                    batch_progress = st.progress(0.0, text="Đang xử lý song song các sheet...")

                    def _on_sheet_done(done_count: int, total_count: int, sheet_name: str) -> None:
                        batch_progress.progress(
                            done_count / max(total_count, 1),
                            text=f"Đã xử lý {done_count}/{total_count} sheet ({sheet_name})",
                        )

                    zip_bytes = _batch_export_zip(
                        st.session_state.excel_bytes,
                        base_title=deck_title.strip() or "Generated Deck",
                        theme_name=theme_name,
                        layout_mode=layout_mode,
                        background_style=background_style,
                        template_pptx_bytes=template_bytes,
                        template_cover_layout_index=int(template_cover_layout_index),
                        template_body_layout_index=int(template_body_layout_index),
                        template_shape_column_map=template_shape_column_map,
                        template_shape_value_separator=template_shape_value_separator,
                        template_shape_font_size_map=template_shape_font_size_map,
                        template_text_font_name=template_text_font_name,
                        template_group_rows_per_slide=int(template_group_rows_per_slide),
                        auto_advance_seconds=auto_advance_value,
                        reveal_template_shapes=reveal_template_shapes,
                        logo_image_bytes=logo_image_bytes,
                        logo_position=logo_position,
                        logo_width_inches=float(logo_width_inches),
                        max_slides=max_slides_value,
                        progress_callback=_on_sheet_done,
                    )
                    batch_progress.empty()
                    st.success("Đã tạo file ZIP thành công.")
                    st.download_button(
                        "Tải file ZIP",
                        data=zip_bytes,
                        file_name=zip_name if zip_name.lower().endswith(".zip") else f"{zip_name}.zip",
                        mime="application/zip",
                        icon=":material/download:",
                    )
                except Exception as ex:
                    st.error(f"Lỗi khi tạo ZIP: {ex}")
                    st.exception(ex)
            generate_col = export_cols[3]
        else:
            generate_col = export_cols[2]
        with generate_col:
            generate_clicked = st.button("Tạo file PowerPoint", type="primary", disabled=not is_export_ready, icon=":material/rocket_launch:")
        if generate_clicked:
            if not content_cols and not template_shape_column_map:
                st.error("Cần chọn ít nhất 1 cột nội dung hoặc ánh xạ ít nhất 1 vùng văn bản.")
            elif title_col not in df.columns:
                st.error("Cột tiêu đề không tồn tại trong dữ liệu.")
            else:
                try:
                    with st.spinner("Đang tạo bài trình chiếu PowerPoint..."):
                        options = _make_deck_options(
                            deck_title=deck_title.strip() or "Generated Deck",
                            slide_title_column=title_col,
                            slide_content_columns=content_cols,
                            subtitle_column=None if subtitle_selected == "(Không dùng)" else subtitle_selected,
                            theme_name=theme_name,
                            layout_mode=layout_mode,
                            background_style=background_style,
                            template_pptx_bytes=template_bytes,
                            template_cover_layout_index=int(template_cover_layout_index),
                            template_body_layout_index=int(template_body_layout_index),
                            template_shape_column_map=template_shape_column_map,
                            template_shape_value_separator=template_shape_value_separator,
                            template_shape_font_size_map=template_shape_font_size_map,
                            template_text_font_name=template_text_font_name,
                            template_group_rows_per_slide=int(template_group_rows_per_slide),
                            auto_advance_seconds=auto_advance_value,
                            reveal_template_shapes=reveal_template_shapes,
                            logo_image_bytes=logo_image_bytes,
                            logo_position=logo_position,
                            logo_width_inches=float(logo_width_inches),
                            max_slides=max_slides_value,
                        )
                        pptx_bytes = create_pptx_bytes(df, options)
                    st.session_state.generated_pptx = pptx_bytes
                    st.session_state.generated_pptx_digest = _bytes_digest(pptx_bytes)
                    st.session_state.generated_output_name = download_name
                    st.session_state.slideshow_index = 0
                    st.success("Đã tạo file PowerPoint thành công. Bạn có thể tải xuống hoặc xem trước bên dưới.")
                except Exception as ex:
                    st.error(f"Lỗi khi tạo PPTX: {ex}")
                    st.exception(ex)

    @st.fragment
    def _render_generated_preview(pptx_digest: str, pptx_bytes: bytes, file_name: str) -> None:
        with st.container(border=True, key="generated-preview-panel"):
            st.markdown("### Xem trước bản trình chiếu")
            st.caption("Kiểm tra lại các slide đã tạo trước khi tải xuống và chia sẻ.")
            st.download_button(
                "Tải file .pptx",
                data=pptx_bytes,
                file_name=file_name,
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                type="primary",
                icon=":material/download:",
            )
            total_preview_slides = _cached_generated_slide_count(pptx_digest, pptx_bytes)
            if total_preview_slides:
                st.session_state.slideshow_index = min(st.session_state.slideshow_index, total_preview_slides - 1)
                current = st.session_state.slideshow_index
                prev_col, page_col, next_col = st.columns([1, 2, 1])
                with prev_col:
                    if st.button("Slide trước", disabled=current <= 0, icon=":material/chevron_left:"):
                        st.session_state.slideshow_index = max(0, current - 1)
                        st.rerun()
                with page_col:
                    selected_slide = st.slider("Slide", min_value=1, max_value=total_preview_slides, value=current + 1, step=1)
                    if selected_slide - 1 != current:
                        st.session_state.slideshow_index = selected_slide - 1
                        st.rerun()
                with next_col:
                    if st.button("Slide tiếp", disabled=current >= total_preview_slides - 1, icon=":material/chevron_right:"):
                        st.session_state.slideshow_index = min(total_preview_slides - 1, current + 1)
                        st.rerun()
                preview = _cached_generated_slide_preview(
                    pptx_digest,
                    pptx_bytes,
                    st.session_state.slideshow_index,
                )
                st.image(preview, caption=f"Slide {st.session_state.slideshow_index + 1}/{total_preview_slides}", width="stretch")

    if st.session_state.generated_pptx:
        pptx_digest = st.session_state.get("generated_pptx_digest") or _bytes_digest(st.session_state.generated_pptx)
        _render_generated_preview(pptx_digest, st.session_state.generated_pptx, download_name)
    active_step = 3 if st.session_state.generated_pptx else 2 if template_shape_column_map else 1 if template_bytes else 0
    complete_through = 3 if st.session_state.generated_pptx else 2 if template_shape_column_map else 1 if template_bytes else 0
    _render_progress_header(active_step=active_step, complete_through=complete_through, target=progress_slot)
else:
    _render_progress_header(active_step=0, complete_through=0, target=progress_slot)
    st.info("Hãy tải file Excel/CSV hoặc nhập Google Sheets để bắt đầu.")
