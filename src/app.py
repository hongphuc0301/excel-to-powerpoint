from __future__ import annotations

import io
import inspect
import re
import zipfile
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

try:
    from src.runtime_paths import (
        bundled_template_dir,
        ensure_user_template_dir,
        resource_root,
        user_template_dir,
    )
except ImportError:
    from runtime_paths import bundled_template_dir, ensure_user_template_dir, resource_root, user_template_dir
from PIL import Image

try:
    from src import data_loader as _data_loader
    from src.generator import (
        available_background_styles,
        DeckOptions,
        available_layout_modes,
        available_theme_names,
        create_pptx_bytes,
        preview_template_shape_highlight,
        preview_template_slide_detail,
        preview_template_slides,
        preview_template_text_shapes,
        render_pptx_slide_previews,
        suggest_columns,
    )
    from src.template_library import available_builtin_templates, create_builtin_template_bytes, get_builtin_template_by_name
except ImportError:
    import data_loader as _data_loader
    from generator import (
        available_background_styles,
        DeckOptions,
        available_layout_modes,
        available_theme_names,
        create_pptx_bytes,
        preview_template_shape_highlight,
        preview_template_slide_detail,
        preview_template_slides,
        preview_template_text_shapes,
        render_pptx_slide_previews,
        suggest_columns,
    )
    from template_library import available_builtin_templates, create_builtin_template_bytes, get_builtin_template_by_name


list_excel_sheets = _data_loader.list_excel_sheets
read_excel_bytes = _data_loader.read_excel_bytes
read_google_sheet = _data_loader.read_google_sheet
read_excel_all_sheets = getattr(_data_loader, "read_excel_all_sheets", None)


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
                <div class="workspace-brand-subtitle">Build presentation decks from Excel or Google Sheets</div>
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
        st.markdown('<div class="panel-eyebrow">DATA SOURCE</div>', unsafe_allow_html=True)
        st.caption("Choose the spreadsheet that powers this deck.")
    with source_control_col:
        if hasattr(st, "segmented_control"):
            source = st.segmented_control(
                "Nguồn dữ liệu",
                ["Excel", "Google Sheets"],
                default="Excel",
                label_visibility="collapsed",
            )
        else:
            source = st.radio(
                "Nguồn dữ liệu",
                ["Excel", "Google Sheets"],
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


def _save_user_template(file_name: str, file_bytes: bytes) -> Path:
    _validate_template_bytes(file_bytes)
    target_dir = ensure_user_template_dir()
    target = target_dir / _sanitize_template_file_name(file_name)
    target.write_bytes(file_bytes)
    return target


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


def _grouped_slide_overview(df: pd.DataFrame, rows_per_slide: int) -> pd.DataFrame:
    group_size = max(1, int(rows_per_slide))
    overview_rows: list[dict[str, object]] = []

    for group_start in range(0, len(df), group_size):
        group = df.iloc[group_start : group_start + group_size]
        slide_number = (group_start // group_size) + 1
        excel_rows = ", ".join(str(row_number + 2) for row_number in range(group_start, group_start + len(group)))
        overview_row: dict[str, object] = {
                    "Số slide": slide_number,
                    "Số dòng Excel": excel_rows,
                    "Số dòng trong nhóm": len(group),
        }
        for position, (_, row) in enumerate(group.iterrows(), start=1):
            for column in df.columns:
                overview_row[f"{column}.{position}"] = row[column]
        overview_rows.append(overview_row)

    return pd.DataFrame(overview_rows)


@st.cache_data(show_spinner=False)
def _read_default_logo(path_str: str) -> bytes | None:
    p = Path(path_str)
    if p.exists() and p.is_file():
        return p.read_bytes()
    return None


@st.cache_data(show_spinner=False)
def _cached_template_previews(template_pptx_bytes: bytes) -> list[dict[str, object]]:
    return preview_template_slides(template_pptx_bytes, max_items=80)


@st.cache_data(show_spinner=False)
def _cached_template_text_shapes(template_pptx_bytes: bytes, slide_index: int) -> list[dict[str, object]]:
    return preview_template_text_shapes(template_pptx_bytes, slide_index)


@st.cache_data(show_spinner=False)
def _cached_template_slide_detail(template_pptx_bytes: bytes, slide_index: int, highlight_index: int | None = None) -> bytes:
    supported = inspect.signature(preview_template_slide_detail).parameters
    if highlight_index is None or "highlight_index" not in supported:
        return preview_template_slide_detail(template_pptx_bytes, slide_index)
    return preview_template_slide_detail(
        template_pptx_bytes,
        slide_index,
        highlight_index=highlight_index,
    )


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


@st.cache_data(show_spinner=False)
def _cached_shape_highlight(template_pptx_bytes: bytes, slide_index: int, shape_index: int) -> bytes:
    return preview_template_shape_highlight(template_pptx_bytes, slide_index, shape_index)


@st.cache_data(show_spinner=False)
def _cached_generated_slide_previews(pptx_bytes: bytes) -> list[bytes]:
    return render_pptx_slide_previews(pptx_bytes)


def load_df_from_excel() -> tuple[pd.DataFrame | None, bytes | None, list[str]]:
    uploaded = st.file_uploader("Tải lên file Excel", type=["xlsx", "xls"])
    if not uploaded:
        return None, None, []

    file_bytes = uploaded.getvalue()
    sheet_names = list_excel_sheets(file_bytes)
    if not sheet_names:
        st.warning("File Excel không có sheet nào.")
        return None, file_bytes, []

    sheet_name = st.selectbox(
        "Chọn Sheet để preview",
        sheet_names,
        index=0,
        key="excel_sheet_selector",
    )
    st.session_state.current_excel_sheet = sheet_name
    df = read_excel_bytes(file_bytes, sheet_name=sheet_name)

    return df, file_bytes, sheet_names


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
    max_slides: int,
) -> bytes:
    sheet_map = read_excel_all_sheets(file_bytes)
    if not sheet_map:
        raise ValueError("Không có sheet nào có dữ liệu để export.")

    zip_buffer = io.BytesIO()
    used_names: set[str] = set()
    with zipfile.ZipFile(zip_buffer, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for sheet_name, df in sheet_map.items():
            title_col, content_cols, subtitle_col = suggest_columns(df)
            if not content_cols and not template_shape_column_map:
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
                template_shape_column_map=template_shape_column_map,
                template_shape_value_separator=template_shape_value_separator,
                template_shape_font_size_map=template_shape_font_size_map,
                template_text_font_name=template_text_font_name,
                template_group_rows_per_slide=template_group_rows_per_slide,
                auto_advance_seconds=auto_advance_seconds,
                reveal_template_shapes=reveal_template_shapes,
                logo_image_bytes=logo_image_bytes,
                logo_position=logo_position,
                logo_width_inches=logo_width_inches,
                max_slides=max_slides,
            )
            pptx_data = create_pptx_bytes(df, options)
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
            return read_google_sheet(value)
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
    if source == "Excel":
        df, excel_bytes, excel_sheets = load_df_from_excel()
        if df is not None:
            next_sheet_context = (hash(excel_bytes), st.session_state.current_excel_sheet)
            if st.session_state.excel_sheet_context != next_sheet_context:
                st.session_state.excel_sheet_context = next_sheet_context
                st.session_state.generated_pptx = None
                st.session_state.generated_output_name = "slides.pptx"
                st.session_state.slideshow_index = 0
            st.session_state.df = df
            st.session_state.excel_bytes = excel_bytes
            st.session_state.excel_sheets = excel_sheets
        elif st.session_state.data_source == "Excel":
            st.session_state.df = None
            st.session_state.excel_bytes = None
            st.session_state.excel_sheets = []
    else:
        df = load_df_from_google_sheets()
        if df is not None:
            st.session_state.df = df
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
                theme_name = st.selectbox("Theme", options=available_theme_names(), index=0)
                layout_mode = st.selectbox("Layout mode", options=available_layout_modes(), index=0)
                background_style = st.selectbox("Background", options=available_background_styles(), index=1)
                max_slides = st.number_input("Max slides (0 = all)", min_value=0, value=0, step=1)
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
            template_sources = ["Upload PPTX"] + (["Template đã import"] if user_templates else []) + ["Thư viện có sẵn", "Không dùng template"]
            template_mode = st.radio("Nguồn template", template_sources, horizontal=True, index=0)
            template_bytes = None
            template_download_name = None
            if template_mode == "Thư viện có sẵn":
                builtin_name = st.selectbox("Chọn phong cách", options=available_builtin_templates(), index=1)
                builtin_template = get_builtin_template_by_name(builtin_name)
                template_bytes = create_builtin_template_bytes(builtin_template.key)
                template_download_name = f"{builtin_template.key}.pptx"
                st.caption(builtin_template.description)
            elif template_mode == "Template đã import":
                selected_path = st.selectbox("Template đã import", options=user_templates, format_func=lambda p: p.stem)
                template_bytes = selected_path.read_bytes()
                template_download_name = selected_path.name
                st.caption(f"Đang dùng template trong thư viện: {selected_path.name}")
            elif template_mode == "Upload PPTX":
                template_file = st.file_uploader("Template PPTX", type=["pptx"])
                if template_file:
                    try:
                        candidate_template_bytes = template_file.getvalue()
                        _validate_template_bytes(candidate_template_bytes)
                        template_bytes = candidate_template_bytes
                    except ValueError as ex:
                        st.error(str(ex))
                template_download_name = template_file.name if template_file else None
                st.caption("Đang dùng template đã upload." if template_bytes else "Chưa upload template, sẽ dùng style generator nội bộ.")
            else:
                st.caption("Sẽ dùng style generator nội bộ.")
            if template_bytes and template_download_name:
                st.download_button("Download template để xem thử", data=template_bytes, file_name=template_download_name, mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
            template_cover_layout_index = 0
            template_body_layout_index = 1
            template_previews = _cached_template_previews(template_bytes) if template_bytes else []
            if template_previews:
                slide_indices = [item["index"] for item in template_previews]
                def _slide_label(idx: int) -> str:
                    for item in template_previews:
                        if item["index"] == idx:
                            return f"{idx}: {item['title']}"
                    return str(idx)
                cover_default = 0 if 0 in slide_indices else slide_indices[0]
                body_default = 1 if 1 in slide_indices else slide_indices[0]
                template_cover_layout_index = st.selectbox("Cover template slide", slide_indices, index=slide_indices.index(cover_default), format_func=_slide_label)
                template_body_layout_index = st.selectbox("Body template slide", slide_indices, index=slide_indices.index(body_default), format_func=_slide_label)
                st.caption(f"Template có {len(template_previews)} slide preview.")
            elif template_bytes:
                st.warning("Không đọc được preview từ template. Hãy thử file PPTX khác.")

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
                "Cột subtitle (optional)",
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
            with st.expander("Xem trước dữ liệu", expanded=False, icon=":material/table_view:"):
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
            text_shapes = _cached_template_text_shapes(template_bytes, int(template_body_layout_index))
            with st.container(border=True, key="mapping-panel"):
                _render_section_heading("Ánh xạ nội dung", "Chọn vùng văn bản trên slide mẫu, sau đó gán cột dữ liệu tương ứng.")
                st.markdown('<div class="mapping-steps"><span class="mapping-step active">1 · Chọn vùng</span><span class="mapping-step">2 · Gán cột dữ liệu</span><span class="mapping-step">3 · Kiểm tra kết quả</span></div>', unsafe_allow_html=True)
                settings_cols = st.columns([2, 2, 1])
                with settings_cols[0]:
                    separator_label = st.selectbox("Cách nối nhiều cột trong cùng shape", list(separator_options.keys()), index=0)
                with settings_cols[1]:
                    font_options = ["Arial", "Calibri", "Aptos", "Yu Gothic", "Meiryo", "Giữ font template"]
                    selected_font = st.selectbox("Font chữ output", font_options, index=font_options.index("Giữ font template"))
                with settings_cols[2]:
                    template_group_rows_per_slide = st.number_input("Rows / slide", min_value=1, max_value=20, value=1, step=1, help="Số dòng Excel được gom trên một slide.")
                template_text_font_name = None if selected_font == "Giữ font template" else selected_font
                template_shape_value_separator = separator_options[separator_label]
                if text_shapes:
                    sheet_state_id = abs(hash(st.session_state.get("current_excel_sheet") or "data"))
                    shape_selection_key = f"selected_template_shape_{hash(template_bytes)}_{sheet_state_id}_{template_body_layout_index}"
                    shape_ids = [int(shape["shape_id"]) for shape in text_shapes]
                    shape_by_id = {int(shape["shape_id"]): shape for shape in text_shapes}
                    template_state_id = abs(hash((template_bytes, st.session_state.get("current_excel_sheet") or "data")))
                    drag_target_key = f"drag_target_shape_{template_state_id}_{template_body_layout_index}"
                    if st.session_state.get(shape_selection_key) not in shape_ids:
                        st.session_state[shape_selection_key] = shape_ids[0]
                    selected_preview_shape_id = st.session_state.get(shape_selection_key)
                    selected_preview_shape = next(
                        (shape for shape in text_shapes if int(shape["shape_id"]) == selected_preview_shape_id),
                        None,
                    )
                    selected_preview_index = int(selected_preview_shape["index"]) if selected_preview_shape else None
                    click_preview_col, mapping_col = st.columns([2, 3], gap="medium")
                    with click_preview_col:
                        st.markdown('<div class="mapping-pane-label">Slide canvas</div>', unsafe_allow_html=True)
                        st.markdown('<div class="mapping-pane-copy">Click a highlighted text region to select the shape you want to configure.</div>', unsafe_allow_html=True)
                        slide_detail_bytes = _cached_template_slide_detail(
                            template_bytes,
                            int(template_body_layout_index),
                            highlight_index=selected_preview_index,
                        )
                        if slide_detail_bytes:
                            try:
                                from streamlit_image_coordinates import streamlit_image_coordinates
                            except ImportError:
                                st.warning("Chưa cài streamlit-image-coordinates. Chạy: pip install -r requirements.txt")
                                st.image(slide_detail_bytes, width="stretch")
                            else:
                                slide_image = Image.open(io.BytesIO(slide_detail_bytes)).convert("RGB").resize((SHAPE_PICKER_WIDTH, SHAPE_PICKER_HEIGHT))
                                click = streamlit_image_coordinates(
                                    slide_image,
                                    width=SHAPE_PICKER_WIDTH,
                                    height=SHAPE_PICKER_HEIGHT,
                                    use_column_width="always",
                                    cursor="crosshair",
                                    key=f"template_slide_click_{hash(template_bytes)}_{sheet_state_id}_{template_body_layout_index}",
                                )
                                if click and click.get("x") is not None and click.get("y") is not None:
                                    rendered_width = int(click.get("width") or SHAPE_PICKER_WIDTH)
                                    rendered_height = int(click.get("height") or SHAPE_PICKER_HEIGHT)
                                    source_x = int(round(int(click["x"]) * SHAPE_PICKER_WIDTH / rendered_width))
                                    source_y = int(round(int(click["y"]) * SHAPE_PICKER_HEIGHT / rendered_height))
                                    click_coordinates = (source_x, source_y)
                                    click_state_key = f"{shape_selection_key}_click"
                                    click_event_id = click.get("unix_time", click_coordinates)
                                    if st.session_state.get(click_state_key) != click_event_id:
                                        st.session_state[click_state_key] = click_event_id
                                        selected_shape = _shape_at_preview_coordinates(text_shapes, click_coordinates[0], click_coordinates[1], preview_width=SHAPE_PICKER_WIDTH, preview_height=SHAPE_PICKER_HEIGHT)
                                        if selected_shape:
                                            st.session_state[shape_selection_key] = int(selected_shape["shape_id"])
                        else:
                            st.info("Không render được ảnh slide mẫu.")

                        positioned_shapes = sorted(
                            text_shapes,
                            key=lambda shape: (int(shape.get("top", 0)), int(shape.get("left", 0))),
                        )
                        with st.container(key="canvas-shape-selector"):
                            st.markdown('<div class="mapping-pane-label">Shape navigator</div>', unsafe_allow_html=True)
                            st.caption("Chọn trực tiếp vùng trên slide hoặc dùng nút tương ứng bên dưới.")
                            shape_button_cols = st.columns(3)
                            for shape_position, shape in enumerate(positioned_shapes):
                                button_shape_id = int(shape["shape_id"])
                                button_shape_index = int(shape["index"])
                                button_text = str(shape.get("text", "")).replace("\n", " / ").strip()
                                button_text = button_text[:28] or "Empty text region"
                                with shape_button_cols[shape_position % 3]:
                                    if st.button(
                                        f"Shape {button_shape_index}\n{button_text}",
                                        key=f"canvas_shape_select_{hash(template_bytes)}_{sheet_state_id}_{template_body_layout_index}_{button_shape_id}",
                                        type="primary" if button_shape_id == st.session_state.get(shape_selection_key) else "secondary",
                                        width="stretch",
                                    ):
                                        st.session_state[shape_selection_key] = button_shape_id
                                        st.session_state[drag_target_key] = button_shape_id
                                        st.rerun()
                    with mapping_col:
                        st.markdown('<div class="mapping-pane-label">Field assignment</div>', unsafe_allow_html=True)
                        st.markdown('<div class="mapping-pane-copy">The selected shape is shown below. Drag fields into it or switch to manual selection.</div>', unsafe_allow_html=True)
                        mapping_source_columns = list(df.columns)
                        column_options = [f"{col}.{row_number}" for row_number in range(1, int(template_group_rows_per_slide) + 1) for col in mapping_source_columns] if template_group_rows_per_slide > 1 else mapping_source_columns
                        st.caption(f"{len(mapping_source_columns)} cột Excel × {int(template_group_rows_per_slide)} dòng/slide = {len(column_options)} mục có thể gán.")
                        mapping_mode = st.radio("Cách gán cột vào vùng văn bản", ["Kéo thả cột", "Chọn cột thủ công"], index=0, horizontal=True)
                        shape_by_id = {int(shape["shape_id"]): shape for shape in text_shapes}
                        template_state_id = abs(hash((template_bytes, st.session_state.get("current_excel_sheet") or "data")))
                        drag_target_key = f"drag_target_shape_{template_state_id}_{template_body_layout_index}"
                        if st.session_state.get(shape_selection_key) in shape_by_id:
                            st.session_state[drag_target_key] = int(st.session_state[shape_selection_key])
                        elif st.session_state.get(drag_target_key) not in shape_by_id:
                            st.session_state[drag_target_key] = shape_ids[0]
                        selected_shape_id = st.selectbox(
                            "Selected shape (click the canvas to change)",
                            shape_ids,
                            format_func=lambda shape_id: f"Shape {int(shape_by_id[shape_id]['index'])}: {str(shape_by_id[shape_id].get('text', '')).replace(chr(10), ' / ')[:60] or '(rỗng)'}",
                            key=drag_target_key,
                        )
                        st.session_state[shape_selection_key] = selected_shape_id
                        selected_shape = shape_by_id[selected_shape_id]
                        st.markdown(
                            '<div class="selected-shape-summary">'
                            '<span class="selected-shape-label">Selected shape</span>'
                            f'<strong>Shape {int(selected_shape["index"])}</strong>'
                            f'<span class="selected-shape-sample">{str(selected_shape.get("text", "")).replace(chr(10), " / ")[:70] or "Empty text region"}</span>'
                            '</div>',
                            unsafe_allow_html=True,
                        )
                        mapped: dict[int, list[str]] = {}
                        font_sizes: dict[int, float] = {}
                        if mapping_mode == "Chọn cột thủ công":
                            for shape in text_shapes:
                                shape_id = int(shape["shape_id"])
                                shape_map_key = f"shape_map_{sheet_state_id}_{template_body_layout_index}_{shape_id}"
                                current = st.session_state.get(shape_map_key, [])
                                if not isinstance(current, list):
                                    current = []
                                current = [column for column in current if column in column_options]
                                if shape_id == selected_shape_id:
                                    selected = st.multiselect("Cột Excel cho shape đang chọn", column_options, default=current, key=shape_map_key)
                                else:
                                    selected = current
                                if selected:
                                    mapped[shape_id] = selected
                                size_key = f"shape_font_size_{sheet_state_id}_{template_body_layout_index}_{shape_id}"
                                size_value = st.session_state.get(size_key, 0.0)
                                if shape_id == selected_shape_id:
                                    size_value = st.number_input("Font size override", min_value=0.0, max_value=120.0, value=float(size_value or 0.0), step=1.0, key=size_key, help="0 = giữ nguyên size font của template")
                                if size_value and float(size_value) > 0:
                                    font_sizes[shape_id] = float(size_value)
                        else:
                            try:
                                from streamlit_sortables import sort_items
                            except ImportError:
                                st.warning("Chưa cài streamlit-sortables. Chạy: pip install streamlit-sortables")
                            else:
                                drag_mapping_key = f"drag_shape_mapping_{template_state_id}_{template_body_layout_index}"
                                persisted_mapping = st.session_state.get(drag_mapping_key, {})
                                mapped = {shape_id: [column for column in columns if column in column_options] for shape_id, columns in persisted_mapping.items() if shape_id in shape_by_id}
                                selected_cols = mapped.get(selected_shape_id, [])
                                used_by_other_shapes = {column for shape_id, columns in mapped.items() if shape_id != selected_shape_id for column in columns}
                                unused_columns = [column for column in column_options if column not in used_by_other_shapes and column not in selected_cols]
                                drag_style = ".sortable-component.vertical { display: grid !important; grid-template-columns: minmax(0, 1fr) minmax(0, 1fr) !important; gap: 12px; width: 100%; } .sortable-component.vertical .sortable-container { min-width: 0; width: 100%; border: 1px solid #3c4753; border-radius: 6px; overflow: hidden; background: #232a31; } .sortable-container-header { font-weight: 700; font-size: 13px; padding: 10px 12px; color: #eef1f7; background: #2d3540; border-bottom: 1px solid #3c4753; } .sortable-container-body { min-height: 220px; max-height: 390px; overflow-y: auto; padding: 8px; background: #1b2126; } .sortable-item, .sortable-item:hover { border: 1px solid #454f5c; border-radius: 4px; margin: 4px 0; padding: 9px 10px; color: #eef1f7; background: #2f3742; font-size: 13px; }"
                                sorted_containers = sort_items([{"header": f"Cột Excel chưa được gán ({len(unused_columns)})", "items": unused_columns}, {"header": f"Shape {int(selected_shape['index'])} ({len(selected_cols)} cột đã gán)", "items": selected_cols}], multi_containers=True, direction="vertical", custom_style=drag_style, key=f"drag_drop_{template_state_id}_{template_body_layout_index}_{int(template_group_rows_per_slide)}_{selected_shape_id}")
                                drag_mapped = {shape_id: columns for shape_id, columns in mapped.items() if shape_id != selected_shape_id}
                                selected_items = list(sorted_containers[1].get("items") or [])
                                if selected_items:
                                    drag_mapped[selected_shape_id] = selected_items
                                st.session_state[drag_mapping_key] = drag_mapped
                                mapped = drag_mapped
                        mapping_overview = []
                        for shape in sorted(text_shapes, key=lambda item: (int(item["top"]), int(item["left"]))):
                            shape_id = int(shape["shape_id"])
                            mapped_columns = mapped.get(shape_id, [])
                            mapping_overview.append({"Shape": f"Shape {int(shape['index'])}", "Nội dung mẫu": str(shape.get("text", "")).replace("\n", " / ")[:80] or "(rỗng)", "Cột Excel được gán": ", ".join(mapped_columns) if mapped_columns else "Chưa gán"})
                        template_shape_column_map = mapped or None
                        template_shape_font_size_map = font_sizes or None
                        reveal_template_shapes = st.checkbox("Hiệu ứng xuất hiện lần lượt các vùng văn bản đã gán (chỉ dùng khi slide mẫu có animation).", value=False, disabled=not bool(template_shape_column_map))
                    st.markdown("#### Overview of assigned columns")
                    overview_df = pd.DataFrame(mapping_overview)
                    if not overview_df.empty:
                        st.dataframe(overview_df.style.apply(lambda row: ["background-color: rgba(154, 167, 255, .14); color: #e2e6ea;" if row["Cột Excel được gán"] != "Chưa gán" else "color: #9aa3aa;" for _ in row], axis=1), width="stretch", hide_index=True)
                else:
                    st.info("Body template slide không có text shape để map.")
        else:
            text_shapes = []
            st.info("Chưa chọn template. Bạn vẫn có thể tạo deck bằng style generator nội bộ.")

    # Rendered full-width below both columns so it never gets stranded under
    # the sticky header when the canvas column is shorter than the config rail.
    with st.container(border=True, key="export-footer"):
        st.markdown("### Xuất bản trình chiếu")
        export_state = "ready" if (content_cols or template_shape_column_map) else "needs content"
        output_name = st.text_input(
            "Tên file tải xuống (.pptx)",
            value=f"slides_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx",
            key="output_file_name",
            help="Tên này được dùng cho file PowerPoint sau khi tạo.",
        )
        download_name = (output_name or "slides.pptx").strip()
        if not download_name.lower().endswith(".pptx"):
            download_name = f"{download_name}.pptx"
        has_batch = source == "Excel" and st.session_state.excel_bytes and len(st.session_state.excel_sheets) > 1
        export_cols = st.columns([1, 2, 2, 2] if has_batch else [1, 2, 2])
        with export_cols[0]:
            st.markdown(f'<span class="status-chip {"active" if export_state == "ready" else ""}">{export_state}</span>', unsafe_allow_html=True)
        if has_batch:
            with export_cols[1]:
                zip_name = st.text_input("Tên file ZIP", value=f"slides_batch_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip")
            with export_cols[2]:
                batch_clicked = st.button("Generate ZIP from all sheets", icon=":material/archive:", disabled=export_state != "ready")
            if batch_clicked:
                try:
                    zip_bytes = _batch_export_zip(st.session_state.excel_bytes, base_title=deck_title.strip() or "Generated Deck", theme_name=theme_name, layout_mode=layout_mode, background_style=background_style, template_pptx_bytes=template_bytes, template_cover_layout_index=int(template_cover_layout_index), template_body_layout_index=int(template_body_layout_index), template_shape_column_map=template_shape_column_map, template_shape_value_separator=template_shape_value_separator, template_shape_font_size_map=template_shape_font_size_map, template_text_font_name=template_text_font_name, template_group_rows_per_slide=int(template_group_rows_per_slide), auto_advance_seconds=auto_advance_value, reveal_template_shapes=reveal_template_shapes, logo_image_bytes=logo_image_bytes, logo_position=logo_position, logo_width_inches=float(logo_width_inches), max_slides=(0 if max_slides_value is None else max_slides_value))
                    st.success("Đã tạo ZIP thành công.")
                    st.download_button("Tải file ZIP", data=zip_bytes, file_name=zip_name if zip_name.lower().endswith(".zip") else f"{zip_name}.zip", mime="application/zip")
                except Exception as ex:
                    st.error(f"Lỗi khi tạo ZIP: {ex}")
                    st.exception(ex)
            generate_col = export_cols[3]
        else:
            generate_col = export_cols[2]
        with generate_col:
            generate_clicked = st.button("Tạo file PowerPoint", type="primary", disabled=export_state != "ready", icon=":material/rocket_launch:")
        if generate_clicked:
            if not content_cols and not template_shape_column_map:
                st.error("Cần chọn ít nhất 1 cột nội dung hoặc map ít nhất 1 text shape.")
            elif title_col not in df.columns:
                st.error("Cột tiêu đề không tồn tại trong dữ liệu.")
            else:
                try:
                    options = _make_deck_options(deck_title=deck_title.strip() or "Generated Deck", slide_title_column=title_col, slide_content_columns=content_cols, subtitle_column=None if subtitle_selected == "(Không dùng)" else subtitle_selected, theme_name=theme_name, layout_mode=layout_mode, background_style=background_style, template_pptx_bytes=template_bytes, template_cover_layout_index=int(template_cover_layout_index), template_body_layout_index=int(template_body_layout_index), template_shape_column_map=template_shape_column_map, template_shape_value_separator=template_shape_value_separator, template_shape_font_size_map=template_shape_font_size_map, template_text_font_name=template_text_font_name, template_group_rows_per_slide=int(template_group_rows_per_slide), auto_advance_seconds=auto_advance_value, reveal_template_shapes=reveal_template_shapes, logo_image_bytes=logo_image_bytes, logo_position=logo_position, logo_width_inches=float(logo_width_inches), max_slides=max_slides_value)
                    pptx_bytes = create_pptx_bytes(df, options)
                    st.session_state.generated_pptx = pptx_bytes
                    st.session_state.generated_output_name = download_name
                    st.session_state.slideshow_index = 0
                    st.success("Đã tạo file PowerPoint thành công.")
                    st.download_button("Tải file .pptx", data=pptx_bytes, file_name=download_name, mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
                except Exception as ex:
                    st.error(f"Lỗi khi tạo PPTX: {ex}")
                    st.exception(ex)
    if st.session_state.generated_pptx:
        with st.container(border=True, key="generated-preview-panel"):
            st.markdown("### Xem trước bản trình chiếu")
            st.caption("Review the rendered slides before sharing the file.")
            st.download_button(
                "Tải lại file .pptx",
                data=st.session_state.generated_pptx,
                file_name=download_name,
                mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            )
            previews = _cached_generated_slide_previews(st.session_state.generated_pptx)
            if previews:
                total_preview_slides = len(previews)
                st.session_state.slideshow_index = min(st.session_state.slideshow_index, total_preview_slides - 1)
                current = st.session_state.slideshow_index
                prev_col, page_col, next_col = st.columns([1, 2, 1])
                with prev_col:
                    if st.button("Slide trước", disabled=current <= 0):
                        st.session_state.slideshow_index = max(0, current - 1)
                        st.rerun()
                with page_col:
                    selected_slide = st.slider("Slide", min_value=1, max_value=total_preview_slides, value=current + 1, step=1)
                    if selected_slide - 1 != current:
                        st.session_state.slideshow_index = selected_slide - 1
                        st.rerun()
                with next_col:
                    if st.button("Slide tiếp", disabled=current >= total_preview_slides - 1):
                        st.session_state.slideshow_index = min(total_preview_slides - 1, current + 1)
                        st.rerun()
                st.image(previews[st.session_state.slideshow_index], caption=f"Slide {st.session_state.slideshow_index + 1}/{total_preview_slides}", width="stretch")
    active_step = 3 if st.session_state.generated_pptx else 2 if template_shape_column_map else 1 if template_bytes else 0
    complete_through = 3 if st.session_state.generated_pptx else 2 if template_shape_column_map else 1 if template_bytes else 0
    _render_progress_header(active_step=active_step, complete_through=complete_through, target=progress_slot)
else:
    _render_progress_header(active_step=0, complete_through=0, target=progress_slot)
    st.info("Hãy tải file Excel hoặc nhập Google Sheets để bắt đầu.")
