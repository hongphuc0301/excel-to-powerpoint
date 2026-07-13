from __future__ import annotations

import io
import inspect
import zipfile
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st

try:
    from src import data_loader as _data_loader
    from src.generator import (
        available_background_styles,
        DeckOptions,
        available_layout_modes,
        available_theme_names,
        create_pptx_bytes,
        preview_template_slides,
        preview_template_text_shapes,
        render_pptx_slide_previews,
        suggest_columns,
    )
except ImportError:
    import data_loader as _data_loader
    from generator import (
        available_background_styles,
        DeckOptions,
        available_layout_modes,
        available_theme_names,
        create_pptx_bytes,
        preview_template_slides,
        preview_template_text_shapes,
        render_pptx_slide_previews,
        suggest_columns,
    )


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


st.set_page_config(page_title="Excel/Sheets to PowerPoint", page_icon="🧩", layout="wide")

st.title("PowerPoint Generator")
st.caption("Nhap Excel hoac Google Sheets, app se tu dong tao file .pptx")

source = st.radio("Nguon du lieu", ["Excel", "Google Sheets"], horizontal=True)


DEFAULT_TEMPLATE_PATH = Path(__file__).resolve().parents[1] / "samples" / "template.pptx"
DEFAULT_LOGO_PATH = Path(__file__).resolve().parents[1] / "assets" / "logo_nhinhi.png"


def _sanitize_output_name(value: str, fallback: str) -> str:
    cleaned = (value or "").strip()
    if not cleaned:
        cleaned = fallback
    for ch in ["\\", "/", ":", "*", "?", '"', "<", ">", "|"]:
        cleaned = cleaned.replace(ch, "_")
    return cleaned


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


@st.cache_data(show_spinner=False)
def _read_default_template(path_str: str) -> bytes | None:
    p = Path(path_str)
    if p.exists() and p.is_file():
        return p.read_bytes()
    return None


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
def _cached_generated_slide_previews(pptx_bytes: bytes) -> list[bytes]:
    return render_pptx_slide_previews(pptx_bytes)


def load_df_from_excel() -> tuple[pd.DataFrame | None, bytes | None, list[str]]:
    uploaded = st.file_uploader("Tai len file Excel", type=["xlsx", "xls"])
    if not uploaded:
        return None, None, []

    file_bytes = uploaded.getvalue()
    sheet_names = list_excel_sheets(file_bytes)
    if not sheet_names:
        return None, file_bytes, []

    sheet_name = st.selectbox("Chon Sheet de preview", sheet_names, index=0)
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
    auto_advance_seconds: float | None,
    reveal_template_shapes: bool,
    logo_image_bytes: bytes | None,
    logo_position: str,
    logo_width_inches: float,
    max_slides: int,
) -> bytes:
    sheet_map = read_excel_all_sheets(file_bytes)
    if not sheet_map:
        raise ValueError("Khong co sheet nao co du lieu de export.")

    zip_buffer = io.BytesIO()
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
                auto_advance_seconds=auto_advance_seconds,
                reveal_template_shapes=reveal_template_shapes,
                logo_image_bytes=logo_image_bytes,
                logo_position=logo_position,
                logo_width_inches=logo_width_inches,
                max_slides=max_slides,
            )
            pptx_data = create_pptx_bytes(df, options)
            safe_sheet = _sanitize_output_name(sheet_name, "sheet")
            zf.writestr(f"{safe_sheet}.pptx", pptx_data)

    return zip_buffer.getvalue()


def load_df_from_google_sheets() -> pd.DataFrame | None:
    value = st.text_input("Dien URL hoac Sheet ID")
    if not value:
        return None

    if st.button("Tai du lieu Google Sheets"):
        with st.spinner("Dang tai du lieu..."):
            return read_google_sheet(value)
    return None


if "df" not in st.session_state:
    st.session_state.df = None
if "excel_bytes" not in st.session_state:
    st.session_state.excel_bytes = None
if "excel_sheets" not in st.session_state:
    st.session_state.excel_sheets = []
if "generated_pptx" not in st.session_state:
    st.session_state.generated_pptx = None
if "slideshow_index" not in st.session_state:
    st.session_state.slideshow_index = 0

try:
    if source == "Excel":
        df, excel_bytes, excel_sheets = load_df_from_excel()
        if df is not None:
            st.session_state.df = df
            st.session_state.excel_bytes = excel_bytes
            st.session_state.excel_sheets = excel_sheets
    else:
        df = load_df_from_google_sheets()
        if df is not None:
            st.session_state.df = df
except Exception as ex:
    st.error(f"Khong the doc du lieu: {ex}")


df = st.session_state.df
if df is not None:
    st.subheader("Pro Settings")
    p1, p2, p3, p4 = st.columns(4)
    with p1:
        theme_name = st.selectbox("Theme", options=available_theme_names(), index=0)
    with p2:
        layout_mode = st.selectbox("Layout mode", options=available_layout_modes(), index=0)
    with p3:
        max_slides = st.number_input("Max slides (0 = all)", min_value=0, value=0, step=1)
    with p4:
        background_style = st.selectbox("Background", options=available_background_styles(), index=1)

    st.subheader("Slideshow")
    s1, s2 = st.columns(2)
    with s1:
        enable_auto_advance = st.checkbox("Tu dong chuyen slide trong PPTX", value=False)
    with s2:
        auto_advance_seconds = st.number_input("So giay moi slide", min_value=1.0, max_value=60.0, value=5.0, step=0.5)
    auto_advance_value = float(auto_advance_seconds) if enable_auto_advance else None

    st.subheader("Logo")
    logo_file = st.file_uploader("Logo tren moi slide", type=["png", "jpg", "jpeg", "webp"])
    uploaded_logo_bytes = logo_file.getvalue() if logo_file else None
    default_logo_bytes = _read_default_logo(str(DEFAULT_LOGO_PATH))
    logo_image_bytes = uploaded_logo_bytes if uploaded_logo_bytes else default_logo_bytes
    if uploaded_logo_bytes:
        st.caption("Dang dung logo da upload.")
    elif default_logo_bytes:
        st.caption(f"Dang dung logo mac dinh: {DEFAULT_LOGO_PATH.name}")
    else:
        st.caption("Chua co logo mac dinh, file xuat ra se khong chen logo.")
    logo_positions = {
        "Goc tren phai": "top_right",
        "Goc tren trai": "top_left",
        "Goc duoi phai": "bottom_right",
        "Goc duoi trai": "bottom_left",
        "Giua slide": "center",
    }
    l1, l2 = st.columns(2)
    with l1:
        logo_position_label = st.selectbox("Vi tri logo", options=list(logo_positions.keys()), index=0)
    with l2:
        logo_width_inches = st.number_input("Chieu rong logo (inch)", min_value=0.2, max_value=4.0, value=1.0, step=0.1)
    logo_position = logo_positions[logo_position_label]

    st.subheader("Template Mode (optional)")
    st.caption("Upload PPTX mau de clone style truc tiep tu cac slide trong file mau.")
    t1 = st.columns(1)[0]
    with t1:
        template_file = st.file_uploader("Template PPTX", type=["pptx"])
    uploaded_template_bytes = template_file.getvalue() if template_file else None
    default_template_bytes = _read_default_template(str(DEFAULT_TEMPLATE_PATH))
    template_bytes = uploaded_template_bytes if uploaded_template_bytes else default_template_bytes

    if uploaded_template_bytes:
        st.caption("Dang dung template da upload.")
    elif default_template_bytes:
        st.caption(f"Dang dung template mac dinh: {DEFAULT_TEMPLATE_PATH.name}")
    else:
        st.caption("Chua co template mac dinh, se dung style generator noi bo.")

    template_cover_layout_index = 0
    template_body_layout_index = 1
    if template_bytes:
        previews = _cached_template_previews(template_bytes)
        if previews:
            st.caption(f"Template co {len(previews)} slide preview.")

            def _slide_label(idx: int) -> str:
                for item in previews:
                    if item["index"] == idx:
                        return f"{idx}: {item['title']}"
                return str(idx)

            slide_indices = [item["index"] for item in previews]
            c1, c2 = st.columns(2)
            with c1:
                cover_default = 0 if 0 in slide_indices else slide_indices[0]
                template_cover_layout_index = st.selectbox(
                    "Cover template slide",
                    options=slide_indices,
                    index=slide_indices.index(cover_default),
                    format_func=_slide_label,
                )
            with c2:
                body_default = 1 if 1 in slide_indices else slide_indices[0]
                template_body_layout_index = st.selectbox(
                    "Body template slide",
                    options=slide_indices,
                    index=slide_indices.index(body_default),
                    format_func=_slide_label,
                )

            with st.expander("Danh sach slide template + thumbnail", expanded=False):
                gallery_cols = st.columns(3)
                for idx, item in enumerate(previews):
                    with gallery_cols[idx % 3]:
                        st.image(item["thumbnail"], caption=f"{item['index']}: {item['title']}", width="stretch")
        else:
            st.warning("Khong doc duoc preview tu template. Hay thu file PPTX khac.")

    max_slides_value = None if int(max_slides) == 0 else int(max_slides)

    st.subheader("Preview")
    st.dataframe(_arrow_safe_preview(df.head(20)), width="stretch")

    default_title, default_content, default_subtitle = suggest_columns(df)

    st.subheader("Cau hinh slide")
    col1, col2 = st.columns(2)

    with col1:
        deck_title = st.text_input("Ten bo slide", value="Vocabulary Deck")
        title_col = st.selectbox(
            "Cot tieu de slide",
            options=list(df.columns),
            index=list(df.columns).index(default_title),
        )
        subtitle_col_options = ["(Khong dung)"] + list(df.columns)
        subtitle_selected = st.selectbox(
            "Cot subtitle (optional)",
            options=subtitle_col_options,
            index=(subtitle_col_options.index(default_subtitle) if default_subtitle else 0),
        )

    with col2:
        suggested = [c for c in default_content if c in df.columns and c != title_col]
        content_cols = st.multiselect(
            "Cot noi dung bullet (chon nhieu cot)",
            options=[c for c in df.columns if c != title_col],
            default=suggested,
        )
        output_name = st.text_input(
            "Ten file output",
            value=f"slides_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx",
        )

    template_shape_column_map: dict[int, list[str]] | None = None
    separator_options = {
        "Xuong dong": "\n",
        "Cach trang": " ",
        "Dau gach ngang": " - ",
        "Dau phay": ", ",
    }
    template_shape_value_separator = "\n"
    template_shape_font_size_map: dict[int, float] | None = None
    template_text_font_name: str | None = "Arial"
    reveal_template_shapes = False
    if template_bytes:
        st.subheader("Map cot vao text shape")
        st.caption("Chon mot hoac nhieu cot Excel se ghi vao tung text shape cua Body template slide. Shape khong map se duoc xoa, rieng label ngan nhu 'VD:' duoc giu lai.")
        map_setting_col, font_setting_col = st.columns(2)
        with map_setting_col:
            separator_label = st.selectbox("Cach noi nhieu cot trong cung shape", options=list(separator_options.keys()), index=0)
        with font_setting_col:
            font_options = ["Arial", "Calibri", "Aptos", "Yu Gothic", "Meiryo", "Giu font template"]
            selected_font = st.selectbox("Font chu output", options=font_options, index=0)
        template_text_font_name = None if selected_font == "Giu font template" else selected_font
        template_shape_value_separator = separator_options[separator_label]

        text_shapes = _cached_template_text_shapes(template_bytes, int(template_body_layout_index))
        if text_shapes:
            column_options = list(df.columns)
            mapped: dict[int, list[str]] = {}
            font_sizes: dict[int, float] = {}
            for shape in text_shapes:
                shape_index = int(shape["index"])
                sample_text = str(shape.get("text", "")).replace("\n", " / ")[:80]
                font_size = shape.get("font_size")
                font_size_label = f"font {font_size}pt" if font_size else "font unknown"
                label_prefix = "Label" if shape.get("is_label") else "Text"
                label = f"{label_prefix} shape {shape_index} ({font_size_label}): {sample_text or '(rong)'}"
                default_cols: list[str] = []
                lower_sample = sample_text.lower()
                for col in df.columns:
                    if str(col).lower() in lower_sample:
                        default_cols = [col]
                        break
                map_col, size_col = st.columns([3, 1])
                with map_col:
                    selected = st.multiselect(
                        label,
                        options=column_options,
                        default=default_cols,
                        key=f"shape_map_{template_body_layout_index}_{shape_index}",
                    )
                with size_col:
                    size_value = st.number_input(
                        "Font size override",
                        min_value=0.0,
                        max_value=120.0,
                        value=0.0,
                        step=1.0,
                        key=f"shape_font_size_{template_body_layout_index}_{shape_index}",
                        help="0 = giu nguyen size font cua template",
                    )
                if selected:
                    mapped[shape_index] = selected
                if size_value > 0:
                    font_sizes[shape_index] = float(size_value)

            template_shape_column_map = mapped or None
            template_shape_font_size_map = font_sizes or None
            reveal_template_shapes = st.checkbox(
                "Hieu ung xuat hien lan luot cac text shape da map",
                value=False,
                disabled=not bool(template_shape_column_map),
            )
        else:
            st.info("Body template slide khong co text shape de map.")

    if source == "Excel" and st.session_state.excel_bytes and len(st.session_state.excel_sheets) > 1:
        st.subheader("Batch Export")
        st.caption("Tao 1 file ZIP, moi sheet la 1 file PPTX (auto mapping cot).")
        zip_name = st.text_input(
            "Ten file ZIP",
            value=f"slides_batch_{datetime.now().strftime('%Y%m%d_%H%M%S')}.zip",
        )
        if st.button("Generate ZIP from all sheets"):
            try:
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
                    auto_advance_seconds=auto_advance_value,
                    reveal_template_shapes=reveal_template_shapes,
                    logo_image_bytes=logo_image_bytes,
                    logo_position=logo_position,
                    logo_width_inches=float(logo_width_inches),
                    max_slides=(0 if max_slides_value is None else max_slides_value),
                )
                st.success("Da tao ZIP thanh cong.")
                st.download_button(
                    label="Tai file ZIP",
                    data=zip_bytes,
                    file_name=zip_name if zip_name.lower().endswith(".zip") else f"{zip_name}.zip",
                    mime="application/zip",
                )
            except Exception as ex:
                st.error(f"Loi khi tao ZIP: {ex}")
                st.exception(ex)

    if st.button("Generate .pptx", type="primary"):
        if not content_cols and not template_shape_column_map:
            st.error("Can chon it nhat 1 cot noi dung hoac map it nhat 1 text shape.")
        else:
            try:
                options = _make_deck_options(
                    deck_title=deck_title.strip() or "Generated Deck",
                    slide_title_column=title_col,
                    slide_content_columns=content_cols,
                    subtitle_column=None if subtitle_selected == "(Khong dung)" else subtitle_selected,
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
                    auto_advance_seconds=auto_advance_value,
                    reveal_template_shapes=reveal_template_shapes,
                    logo_image_bytes=logo_image_bytes,
                    logo_position=logo_position,
                    logo_width_inches=float(logo_width_inches),
                    max_slides=max_slides_value,
                )
                pptx_bytes = create_pptx_bytes(df, options)
                st.session_state.generated_pptx = pptx_bytes
                st.session_state.slideshow_index = 0
                st.success("Da tao file PowerPoint thanh cong.")
                st.download_button(
                    label="Tai file .pptx",
                    data=pptx_bytes,
                    file_name=output_name if output_name.lower().endswith(".pptx") else f"{output_name}.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                )
            except Exception as ex:
                st.error(f"Loi khi tao PPTX: {ex}")
                st.exception(ex)

    if st.session_state.generated_pptx:
        st.subheader("Trinh chieu preview")
        previews = _cached_generated_slide_previews(st.session_state.generated_pptx)
        if previews:
            total_preview_slides = len(previews)
            st.session_state.slideshow_index = min(st.session_state.slideshow_index, total_preview_slides - 1)
            current = st.session_state.slideshow_index

            prev_col, page_col, next_col = st.columns([1, 2, 1])
            with prev_col:
                if st.button("Previous slide", disabled=current <= 0):
                    st.session_state.slideshow_index = max(0, current - 1)
                    st.rerun()
            with page_col:
                selected_slide = st.slider(
                    "Slide",
                    min_value=1,
                    max_value=total_preview_slides,
                    value=current + 1,
                    step=1,
                )
                if selected_slide - 1 != current:
                    st.session_state.slideshow_index = selected_slide - 1
                    st.rerun()
            with next_col:
                if st.button("Next slide", disabled=current >= total_preview_slides - 1):
                    st.session_state.slideshow_index = min(total_preview_slides - 1, current + 1)
                    st.rerun()

            st.image(previews[st.session_state.slideshow_index], caption=f"Slide {st.session_state.slideshow_index + 1}/{total_preview_slides}", width="stretch")
else:
    st.info("Hay tai file Excel hoac nhap Google Sheets de bat dau.")
