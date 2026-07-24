from __future__ import annotations

import io
import inspect
import re
import zipfile
from datetime import datetime
from pathlib import Path

import pandas as pd
import streamlit as st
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


st.set_page_config(page_title="Excel/Sheets to PowerPoint", page_icon="🧩", layout="wide")

header_col, source_col = st.columns([3, 2])
with header_col:
    st.title("PowerPoint Generator")
    st.caption("Nhập Excel hoặc Google Sheets, app sẽ tự động tạo file .pptx")
with source_col:
    source = st.radio("Nguồn dữ liệu", ["Excel", "Google Sheets"], horizontal=True)


DEFAULT_LOGO_PATH = Path(__file__).resolve().parents[1] / "assets" / "logo_nhinhi.png"
USER_TEMPLATE_DIR = Path(__file__).resolve().parents[1] / "templates"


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
    if not USER_TEMPLATE_DIR.exists():
        return []
    return sorted(USER_TEMPLATE_DIR.glob("*.pptx"), key=lambda p: p.stat().st_mtime, reverse=True)


def _save_user_template(file_name: str, file_bytes: bytes) -> Path:
    _validate_template_bytes(file_bytes)
    USER_TEMPLATE_DIR.mkdir(parents=True, exist_ok=True)
    target = USER_TEMPLATE_DIR / _sanitize_template_file_name(file_name)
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
def _cached_template_slide_detail(template_pptx_bytes: bytes, slide_index: int) -> bytes:
    return preview_template_slide_detail(template_pptx_bytes, slide_index)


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


SHAPE_PICKER_WIDTH = 400
SHAPE_PICKER_HEIGHT = 225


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

    sheet_name = st.selectbox("Chọn Sheet để preview", sheet_names, index=0)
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
if "generated_pptx" not in st.session_state:
    st.session_state.generated_pptx = None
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
    st.session_state.slideshow_index = 0

try:
    if source == "Excel":
        df, excel_bytes, excel_sheets = load_df_from_excel()
        if df is not None:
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

    with st.expander("Cài đặt trình bày", expanded=False):
        p1, p2, p3, p4 = st.columns(4)
        with p1:
            theme_name = st.selectbox("Theme", options=available_theme_names(), index=0)
        with p2:
            layout_mode = st.selectbox("Layout mode", options=available_layout_modes(), index=0)
        with p3:
            max_slides = st.number_input("Max slides (0 = all)", min_value=0, value=0, step=1)
        with p4:
            background_style = st.selectbox("Background", options=available_background_styles(), index=1)

        enable_auto_advance = st.checkbox("Tự động chuyển slide trong PPTX", value=False)
        auto_advance_seconds = 5.0
        if enable_auto_advance:
            auto_advance_seconds = st.number_input(
                "Số giây mỗi slide", min_value=1.0, max_value=60.0, value=5.0, step=0.5
            )

        logo_positions = {
            "Góc trên phải": "top_right",
            "Góc trên trái": "top_left",
            "Góc dưới phải": "bottom_right",
            "Góc dưới trái": "bottom_left",
            "Giữa slide": "center",
        }
        l1, l2, l3 = st.columns(3)
        with l1:
            logo_file = st.file_uploader("Logo trên mỗi slide", type=["png", "jpg", "jpeg", "webp"])
        with l2:
            logo_position_label = st.selectbox("Vị trí logo", options=list(logo_positions.keys()), index=0)
        with l3:
            logo_width_inches = st.number_input("Chiều rộng logo (inch)", min_value=0.2, max_value=4.0, value=1.0, step=0.1)

    uploaded_logo_bytes = logo_file.getvalue() if logo_file else None
    default_logo_bytes = _read_default_logo(str(DEFAULT_LOGO_PATH))
    logo_image_bytes = uploaded_logo_bytes if uploaded_logo_bytes else default_logo_bytes
    logo_position = logo_positions[logo_position_label]
    if uploaded_logo_bytes:
        st.caption("Logo: file đã upload")
    elif default_logo_bytes:
        st.caption(f"Logo: mặc định ({DEFAULT_LOGO_PATH.name})")
    else:
        st.caption("Logo: không sử dụng")
    auto_advance_value = float(auto_advance_seconds) if enable_auto_advance else None

    st.subheader("Template Mode (optional)")
    st.caption("Chọn template có sẵn, import template sưu tầm, hoặc upload tạm thời.")
    with st.expander("Import template vào thư viện", expanded=False):
        import_file = st.file_uploader("Import PPTX", type=["pptx"], key="import_template_file")
        import_name = st.text_input("Tên template lưu vào thư viện", value=(import_file.name if import_file else ""))
        if st.button("Lưu template vào thư viện", disabled=not import_file):
            try:
                saved_path = _save_user_template(import_name or import_file.name, import_file.getvalue())
                st.success(f"Đã lưu: {saved_path.name}")
            except ValueError as ex:
                st.error(str(ex))

    user_templates = _list_user_templates()
    template_sources = ["Upload PPTX"]
    if user_templates:
        template_sources.append("Template đã import")
    template_sources.extend(["Thư viện có sẵn", "Không dùng template"])
    template_mode = st.radio("Nguồn template", template_sources, horizontal=True, index=0)
    template_bytes = None
    template_download_name = None
    if template_mode == "Thư viện có sẵn":
        builtin_name = st.selectbox("Chọn phong cách", options=available_builtin_templates(), index=1)
        builtin_template = get_builtin_template_by_name(builtin_name)
        template_bytes = create_builtin_template_bytes(builtin_template.key)
        template_download_name = f"{builtin_template.key}.pptx"
        st.info(f"{builtin_template.name}: {builtin_template.description}")
        gallery_templates = [template for template in available_builtin_templates() if template != "Generator default"]
        with st.expander("Khám phá thư viện mẫu", expanded=False):
            gallery_cols = st.columns(2)
            for idx, name in enumerate(gallery_templates):
                item = get_builtin_template_by_name(name)
                item_bytes = create_builtin_template_bytes(item.key)
                with gallery_cols[idx % 2]:
                    with st.container(border=True):
                        if item_bytes:
                            previews = _cached_template_previews(item_bytes)
                            if previews:
                                st.image(previews[0]["thumbnail"], width="stretch")
                        st.markdown(f"**{item.name}**")
                        st.caption(item.description)
                        if item.name == builtin_name:
                            st.caption("Đang được chọn")
            st.caption("Chọn phong cách ở trên để áp dụng mẫu phù hợp cho bộ slide.")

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
        st.download_button(
            label="Download template để xem thử",
            data=template_bytes,
            file_name=template_download_name,
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
        )

    template_cover_layout_index = 0
    template_body_layout_index = 1
    if template_bytes:
        previews = _cached_template_previews(template_bytes)
        if previews:
            st.caption(f"Template có {len(previews)} slide preview.")

            def _slide_label(idx: int) -> str:
                for item in previews:
                    if item["index"] == idx:
                        return f"{idx}: {item['title']}"
                return str(idx)

            slide_indices = [item["index"] for item in previews]
            with st.expander("Chọn layout template", expanded=False):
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

            with st.expander("Danh sách slide template + thumbnail", expanded=False):
                gallery_cols = st.columns(3)
                for idx, item in enumerate(previews):
                    with gallery_cols[idx % 3]:
                        st.image(item["thumbnail"], caption=f"{item['index']}: {item['title']}", width="stretch")
        else:
            st.warning("Không đọc được preview từ template. Hãy thử file PPTX khác.")

    max_slides_value = None if int(max_slides) == 0 else int(max_slides)

    with st.expander("Xem trước dữ liệu", expanded=False):
        st.dataframe(_arrow_safe_preview(df.head(20)), width="stretch", height=260)

    default_title, default_content, default_subtitle = suggest_columns(df)

    st.subheader("Cấu hình slide")
    col1, col2 = st.columns(2)

    with col1:
        deck_title = st.text_input("Tên bộ slide", value="Vocabulary Deck")
        title_col = st.selectbox(
            "Cột tiêu đề slide",
            options=list(df.columns),
            index=list(df.columns).index(default_title),
        )
        subtitle_col_options = ["(Không dùng)"] + list(df.columns)
        subtitle_selected = st.selectbox(
            "Cột subtitle (optional)",
            options=subtitle_col_options,
            index=(subtitle_col_options.index(default_subtitle) if default_subtitle else 0),
        )

    with col2:
        suggested = [c for c in default_content if c in df.columns and c != title_col]
        content_cols = st.multiselect(
            "Cột nội dung bullet (chọn nhiều cột)",
            options=[c for c in df.columns if c != title_col],
            default=suggested,
        )
        output_name = st.text_input(
            "Tên file output",
            value=f"slides_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pptx",
        )

    template_shape_column_map: dict[int, list[str]] | None = None
    separator_options = {
        "Xuống dòng": "\n",
        "Dấu cách": " ",
        "Dấu gạch ngang": " - ",
        "Dấu phẩy": ", ",
    }
    template_shape_value_separator = "\n"
    template_shape_font_size_map: dict[int, float] | None = None
    template_text_font_name: str | None = "Arial"
    template_group_rows_per_slide = 1
    reveal_template_shapes = False
    if template_bytes:
        st.subheader("Gán cột Excel vào vùng văn bản trên slide mẫu")
        st.caption("Chọn các cột Excel sẽ hiển thị trong từng vùng văn bản của slide mẫu. Khi gom nhiều dòng trên một slide, dùng TênCột.1, TênCột.2... để lấy giá trị từ dòng tương ứng trong nhóm. Vùng văn bản không được gán sẽ bị xóa, trừ nhãn ngắn như 'VD:'.")
        map_setting_col, font_setting_col = st.columns(2)
        with map_setting_col:
            separator_label = st.selectbox("Cách nối nhiều cột trong cùng shape", options=list(separator_options.keys()), index=0)
        with font_setting_col:
            font_options = ["Arial", "Calibri", "Aptos", "Yu Gothic", "Meiryo", "Giữ font template"]
            selected_font = st.selectbox("Font chữ output", options=font_options, index=0)
        template_text_font_name = None if selected_font == "Giữ font template" else selected_font
        template_shape_value_separator = separator_options[separator_label]

        text_shapes = _cached_template_text_shapes(template_bytes, int(template_body_layout_index))
        if text_shapes:
            shape_selection_key = f"selected_template_shape_{hash(template_bytes)}_{template_body_layout_index}"
            shape_ids = [int(shape["shape_id"]) for shape in text_shapes]
            if st.session_state.get(shape_selection_key) not in shape_ids:
                st.session_state[shape_selection_key] = shape_ids[0]
            mapping_col, preview_col = st.columns([3, 2])

            with preview_col:
                st.caption("Bấm trực tiếp vào khung text trên slide để chọn shape cần map.")
                slide_detail_bytes = _cached_template_slide_detail(template_bytes, int(template_body_layout_index))
                if slide_detail_bytes:
                    try:
                        from streamlit_image_coordinates import streamlit_image_coordinates
                    except ImportError:
                        st.warning("Chưa cài streamlit-image-coordinates. Chạy: pip install -r requirements.txt")
                        st.image(slide_detail_bytes, width="stretch")
                    else:
                        slide_image = Image.open(io.BytesIO(slide_detail_bytes)).convert("RGB")
                        slide_image = slide_image.resize((SHAPE_PICKER_WIDTH, SHAPE_PICKER_HEIGHT))
                        click = streamlit_image_coordinates(
                            slide_image,
                            key=f"template_slide_click_{hash(template_bytes)}_{template_body_layout_index}",
                        )
                        if click and click.get("x") is not None and click.get("y") is not None:
                            click_coordinates = (int(click["x"]), int(click["y"]))
                            click_state_key = f"{shape_selection_key}_click"
                            if st.session_state.get(click_state_key) != click_coordinates:
                                st.session_state[click_state_key] = click_coordinates
                                selected_shape = _shape_at_preview_coordinates(
                                    text_shapes,
                                    click_coordinates[0],
                                    click_coordinates[1],
                                    preview_width=SHAPE_PICKER_WIDTH,
                                    preview_height=SHAPE_PICKER_HEIGHT,
                                )
                                if selected_shape:
                                    st.session_state[shape_selection_key] = int(selected_shape["shape_id"])
                                else:
                                    st.caption("Hãy bấm vào một khung text có đánh số.")
                else:
                    st.info("Không render được ảnh slide mẫu.")

            with mapping_col:
                template_group_rows_per_slide = st.number_input(
                    "Số dòng dữ liệu Excel trên mỗi slide",
                    min_value=1,
                    max_value=20,
                    value=1,
                    step=1,
                    help="Mỗi slide lấy liên tiếp số dòng này từ Excel. Ví dụ: chọn 4 thì mỗi slide lấy 4 dòng; TênCột.1, TênCột.2... lần lượt là giá trị ở dòng 1, dòng 2... trong nhóm.",
                )
                mapping_source_columns = list(df.columns)
                column_options: list[str]
                if template_group_rows_per_slide > 1:
                    column_options = [
                        f"{col}.{row_number}"
                        for row_number in range(1, int(template_group_rows_per_slide) + 1)
                        for col in mapping_source_columns
                    ]
                else:
                    column_options = mapping_source_columns
                st.caption(f"Có {len(mapping_source_columns)} cột Excel × {int(template_group_rows_per_slide)} dòng/slide = {len(column_options)} mục có thể gán.")
                if template_group_rows_per_slide > 1:
                    with st.expander("Xem trước nhóm dòng và cột được gán", expanded=False):
                        grouped_overview = _grouped_slide_overview(df, int(template_group_rows_per_slide))
                        st.caption("Mỗi slide lấy các dòng Excel liên tiếp. Hậu tố .1, .2, .3... là thứ tự dòng trong cùng một slide, không phải số dòng Excel tuyệt đối.")
                        st.dataframe(_arrow_safe_preview(grouped_overview), width="stretch", hide_index=True)

                # Map cot theo `shape_id` (id on dinh cua python-pptx), khong
                # dung vi tri (index) trong slide.shapes de tranh map sai
                # shape khi template bi sua doi thu tu/them/xoa shape sau nay.
                mapping_mode = st.radio(
                    "Cách gán cột vào vùng văn bản",
                    options=["Kéo thả cột", "Chọn cột thủ công"],
                    index=0,
                    horizontal=True,
                )
                mapped: dict[int, list[str]] = {}
                font_sizes: dict[int, float] = {}
                shape_id_to_index: dict[int, int] = {}
                for shape in (text_shapes if mapping_mode == "Chọn cột thủ công" else []):
                    shape_id = int(shape["shape_id"])
                    shape_index = int(shape["index"])
                    shape_id_to_index[shape_id] = shape_index
                    sample_text = str(shape.get("text", "")).replace("\n", " / ")[:80]
                    font_size = shape.get("font_size")
                    font_size_label = f"font {font_size}pt" if font_size else "font unknown"
                    label_prefix = "Label" if shape.get("is_label") else "Text"
                    selected_marker = " [DANG CHON]" if shape_id == st.session_state.get(shape_selection_key) else ""
                    label = f"{label_prefix} shape id {shape_id} (vi tri {shape_index}, {font_size_label}){selected_marker}: {sample_text or '(rong)'}"
                    default_cols: list[str] = []
                    lower_sample = sample_text.lower()
                    for col in df.columns:
                        matching_options = [
                            option for option in column_options
                            if option == col or option.startswith(f"{col}.")
                        ]
                        if str(col).lower() in lower_sample and matching_options:
                            default_cols = [matching_options[0]]
                            break
                    thumb_col, map_col, size_col = st.columns([1, 3, 1])
                    with thumb_col:
                        highlight_bytes = _cached_shape_highlight(template_bytes, int(template_body_layout_index), shape_index)
                        if highlight_bytes:
                            st.image(highlight_bytes, width="stretch")
                    with map_col:
                        shape_map_key = f"shape_map_{template_body_layout_index}_{shape_id}"
                        current_shape_mapping = st.session_state.get(shape_map_key)
                        if isinstance(current_shape_mapping, list):
                            st.session_state[shape_map_key] = [
                                column for column in current_shape_mapping if column in column_options
                            ]
                        selected = st.multiselect(
                            label,
                            options=column_options,
                            default=default_cols,
                            key=shape_map_key,
                        )
                    with size_col:
                        size_value = st.number_input(
                            "Font size override",
                            min_value=0.0,
                            max_value=120.0,
                            value=0.0,
                            step=1.0,
                            key=f"shape_font_size_{template_body_layout_index}_{shape_id}",
                            help="0 = giữ nguyên size font của template",
                        )
                    if selected:
                        mapped[shape_id] = selected
                    if size_value > 0:
                        font_sizes[shape_id] = float(size_value)

                if mapping_mode == "Kéo thả cột":
                    try:
                        from streamlit_sortables import sort_items
                    except ImportError:
                        st.warning("Chưa cài streamlit-sortables. Chạy: pip install streamlit-sortables")
                    else:
                        st.caption("Chọn vùng văn bản cần cấu hình, sau đó kéo các cột Excel vào vùng đó. Mỗi cột chỉ được gán cho một vùng văn bản.")
                        shape_ids = [int(shape["shape_id"]) for shape in text_shapes]
                        shape_by_id = {int(shape["shape_id"]): shape for shape in text_shapes}
                        template_state_id = abs(hash(template_bytes))
                        drag_mapping_key = f"drag_shape_mapping_{template_state_id}_{template_body_layout_index}"
                        if drag_mapping_key not in st.session_state:
                            st.session_state[drag_mapping_key] = {shape_id: list(columns) for shape_id, columns in mapped.items()}
                        persisted_mapping = st.session_state[drag_mapping_key]
                        mapped = {
                            shape_id: [column for column in columns if column in column_options]
                            for shape_id, columns in persisted_mapping.items()
                            if shape_id in shape_by_id
                        }

                        def _drag_shape_label(shape_id: int) -> str:
                            shape = shape_by_id[shape_id]
                            shape_index = int(shape["index"])
                            sample_text = str(shape.get("text", "")).replace("\n", " / ")[:50]
                            return f"Shape {shape_index}: {sample_text or '(rong)'}"

                        drag_target_key = f"drag_target_shape_{template_state_id}_{template_body_layout_index}"
                        if st.session_state.get(drag_target_key) not in shape_by_id:
                            st.session_state[drag_target_key] = shape_ids[0]
                        selected_shape_id = st.selectbox(
                            "Vùng văn bản đang cấu hình",
                            options=shape_ids,
                            format_func=_drag_shape_label,
                            key=drag_target_key,
                        )

                        def _select_drag_shape(shape_id: int) -> None:
                            st.session_state[drag_target_key] = shape_id

                        selected_shape = shape_by_id[selected_shape_id]
                        selected_shape_index = int(selected_shape["index"])
                        selected_cols = mapped.get(selected_shape_id, [])
                        used_by_other_shapes = {
                            col
                            for shape_id, columns in mapped.items()
                            if shape_id != selected_shape_id
                            for col in columns
                        }
                        unused_columns = [col for col in column_options if col not in used_by_other_shapes and col not in selected_cols]
                        target_header = f"{_drag_shape_label(selected_shape_id)} ({len(selected_cols)} cột đã gán)"
                        drag_containers: list[dict[str, object]] = [
                            {"header": f"Cột Excel chưa được gán ({len(unused_columns)})", "items": unused_columns},
                            {"header": target_header, "items": selected_cols},
                        ]
                        drag_style = """
                            .sortable-component.vertical {
                                display: grid;
                                grid-template-columns: minmax(220px, 1fr) minmax(260px, 1.2fr);
                                gap: 16px;
                            }
                            .sortable-component.vertical .sortable-container {
                                min-width: 0;
                                padding: 0;
                            }
                            .sortable-container-header {
                                border-radius: 6px 6px 0 0;
                                font-weight: 700;
                                padding: 10px 12px;
                            }
                            .sortable-container-body {
                                box-sizing: border-box;
                                min-height: 180px;
                                max-height: 360px;
                                overflow-y: auto;
                                padding: 8px;
                            }
                            .sortable-item, .sortable-item:hover {
                                border-radius: 5px;
                                margin: 5px 0;
                                padding: 6px 10px;
                            }
                        """
                        drag_col, highlight_col = st.columns([3, 2])
                        with drag_col:
                            sorted_containers = sort_items(
                                drag_containers,
                                multi_containers=True,
                                direction="vertical",
                                custom_style=drag_style,
                                key=(
                                    f"drag_drop_{template_state_id}_{template_body_layout_index}_"
                                    f"{selected_shape_id}"
                                ),
                            )
                        with highlight_col:
                            st.caption(f"Vị trí Shape {selected_shape_index} trên slide mẫu")
                            highlight_bytes = _cached_shape_highlight(
                                template_bytes, int(template_body_layout_index), selected_shape_index
                            )
                            if highlight_bytes:
                                st.image(highlight_bytes, width="stretch")
                            st.caption("Click shape bên dưới để chọn shape đang map")
                            positioned_shapes = sorted(
                                text_shapes,
                                key=lambda shape: (int(shape.get("top", 0)), int(shape.get("left", 0))),
                            )
                            tallest_shape = max(int(shape.get("height", 0)) for shape in positioned_shapes)
                            row_tolerance = max(150000, tallest_shape // 2)
                            shape_rows: list[list[dict[str, object]]] = []
                            for shape in positioned_shapes:
                                if not shape_rows or int(shape["top"]) - int(shape_rows[-1][0]["top"]) > row_tolerance:
                                    shape_rows.append([shape])
                                else:
                                    shape_rows[-1].append(shape)

                            shape_centers = [int(shape["left"]) + int(shape["width"]) // 2 for shape in positioned_shapes]
                            leftmost_center = min(shape_centers)
                            center_span = max(shape_centers) - leftmost_center
                            for shape_row in shape_rows:
                                shape_button_cols = st.columns(3)
                                for shape in shape_row:
                                    shape_id = int(shape["shape_id"])
                                    shape_index = int(shape["index"])
                                    sample_text = str(shape.get("text", "")).replace("\n", " / ")[:24]
                                    shape_center = int(shape["left"]) + int(shape["width"]) // 2
                                    column_index = 1 if center_span == 0 else round((shape_center - leftmost_center) * 2 / center_span)
                                    with shape_button_cols[column_index]:
                                     st.button(
                                            f"Shape {shape_index}",
                                            key=f"select_drag_shape_{template_state_id}_{template_body_layout_index}_{shape_id}",
                                            type="primary" if shape_id == selected_shape_id else "secondary",
                                            use_container_width=True,
                                            help=sample_text or "Shape trống",
                                            on_click=_select_drag_shape,
                                            args=(shape_id,),
                                        )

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
                            mapping_overview.append(
                                {
                                    "Shape": f"Shape {int(shape['index'])}",
                                    "Nội dung mẫu": str(shape.get("text", "")).replace("\n", " / ")[:80] or "(rỗng)",
                                    "Cột Excel được gán": ", ".join(mapped_columns) if mapped_columns else "Chưa gán",
                                }
                            )
                        st.caption("Tổng quan các cột đã gán")
                        st.dataframe(pd.DataFrame(mapping_overview), width="stretch", hide_index=True)

                template_shape_column_map = mapped or None
                template_shape_font_size_map = font_sizes or None
                reveal_template_shapes = st.checkbox(
                    "Hiệu ứng xuất hiện lần lượt các vùng văn bản đã gán (chỉ dùng khi slide mẫu có animation).",
                    value=False,
                    disabled=not bool(template_shape_column_map),
                )
        else:
            st.info("Body template slide không có text shape để map.")

    if source == "Excel" and st.session_state.excel_bytes and len(st.session_state.excel_sheets) > 1:
        st.subheader("Batch Export")
        st.caption("Tạo 1 file ZIP, mỗi sheet là 1 file PPTX (auto mapping cột).")
        zip_name = st.text_input(
            "Tên file ZIP",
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
                    template_group_rows_per_slide=int(template_group_rows_per_slide),
                    auto_advance_seconds=auto_advance_value,
                    reveal_template_shapes=reveal_template_shapes,
                    logo_image_bytes=logo_image_bytes,
                    logo_position=logo_position,
                    logo_width_inches=float(logo_width_inches),
                    max_slides=(0 if max_slides_value is None else max_slides_value),
                )
                st.success("Đã tạo ZIP thành công.")
                st.download_button(
                    label="Tải file ZIP",
                    data=zip_bytes,
                    file_name=zip_name if zip_name.lower().endswith(".zip") else f"{zip_name}.zip",
                    mime="application/zip",
                )
            except Exception as ex:
                st.error(f"Lỗi khi tạo ZIP: {ex}")
                st.exception(ex)

    if st.button("Generate .pptx", type="primary"):
        if not content_cols and not template_shape_column_map:
            st.error("Cần chọn ít nhất 1 cột nội dung hoặc map ít nhất 1 text shape.")
        elif title_col not in df.columns:
            st.error("Cột tiêu đề không tồn tại trong dữ liệu.")
        else:
            try:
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
                st.session_state.slideshow_index = 0
                st.success("Đã tạo file PowerPoint thành công.")
                st.download_button(
                    label="Tải file .pptx",
                    data=pptx_bytes,
                    file_name=output_name if output_name.lower().endswith(".pptx") else f"{output_name}.pptx",
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                )
            except Exception as ex:
                st.error(f"Lỗi khi tạo PPTX: {ex}")
                st.exception(ex)

    if st.session_state.generated_pptx:
        st.subheader("Trình chiếu preview")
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
    st.info("Hãy tải file Excel hoặc nhập Google Sheets để bắt đầu.")
