from __future__ import annotations

import hashlib
import io
import threading
import xml.etree.ElementTree as ET
import zipfile
from collections import OrderedDict
from copy import deepcopy
from dataclasses import dataclass
from datetime import datetime
from functools import lru_cache
from pathlib import Path
from typing import Iterable

import pandas as pd
import requests
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE, MSO_SHAPE_TYPE
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.text.text import TextFrame
from pptx.util import Inches, Pt


REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
EAST_ASIAN_FONT = "Yu Gothic"
_SHAPE_XML_TAGS = frozenset({qn("p:sp"), qn("p:pic"), qn("p:grpSp"), qn("p:graphicFrame"), qn("p:cxnSp")})
_REL_ATTR_KEYS = (
    f"{{{REL_NS}}}id",
    f"{{{REL_NS}}}embed",
    f"{{{REL_NS}}}link",
)
_PREVIEW_PRESENTATION_CACHE_MAX = 4
_PREVIEW_PRESENTATION_CACHE: OrderedDict[str, Presentation] = OrderedDict()
_PREVIEW_CACHE_LOCK = threading.Lock()


def _load_readonly_presentation(pptx_bytes: bytes) -> Presentation:
    """Cache parsed Presentation objects for read-only previews to avoid re-unzipping."""
    digest = hashlib.sha256(pptx_bytes).hexdigest()
    with _PREVIEW_CACHE_LOCK:
        cached = _PREVIEW_PRESENTATION_CACHE.get(digest)
        if cached is not None:
            _PREVIEW_PRESENTATION_CACHE.move_to_end(digest)
            return cached

    presentation = Presentation(io.BytesIO(pptx_bytes))
    with _PREVIEW_CACHE_LOCK:
        _PREVIEW_PRESENTATION_CACHE[digest] = presentation
        _PREVIEW_PRESENTATION_CACHE.move_to_end(digest)
        while len(_PREVIEW_PRESENTATION_CACHE) > _PREVIEW_PRESENTATION_CACHE_MAX:
            _PREVIEW_PRESENTATION_CACHE.popitem(last=False)
    return presentation


def _set_run_east_asian_font(run) -> None:
    run_properties = run._r.get_or_add_rPr()
    east_asian = run_properties.find(qn("a:ea"))
    if east_asian is None:
        east_asian = OxmlElement("a:ea")
        run_properties.append(east_asian)
    east_asian.set("typeface", EAST_ASIAN_FONT)


def _set_paragraph_font(paragraph, font_name: str) -> None:
    for run in paragraph.runs:
        run.font.name = font_name
        _set_run_east_asian_font(run)


def _set_text_frame_east_asian_font(text_frame) -> None:
    for paragraph in text_frame.paragraphs:
        for run in paragraph.runs:
            _set_run_east_asian_font(run)


@lru_cache(maxsize=None)
def _thumbnail_font(size: int = 14, bold: bool = False):
    font_paths = (
        (
            "C:\\Windows\\Fonts\\segoeuib.ttf",
            "C:\\Windows\\Fonts\\arialbd.ttf",
            "C:\\Windows\\Fonts\\calibrib.ttf",
            "/usr/share/fonts/truetype/noto/NotoSans-Bold.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
            "/usr/share/fonts/truetype/liberation2/LiberationSans-Bold.ttf",
        )
        if bold
        else (
            "C:\\Windows\\Fonts\\segoeui.ttf",
            "C:\\Windows\\Fonts\\arial.ttf",
            "C:\\Windows\\Fonts\\calibri.ttf",
            "/usr/share/fonts/truetype/noto/NotoSans-Regular.ttf",
            "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
            "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
        )
    )
    for font_path in font_paths:
        if Path(font_path).is_file():
            return ImageFont.truetype(font_path, size=size)
    return ImageFont.load_default()


@lru_cache(maxsize=None)
def _thumbnail_cjk_font(size: int = 14, bold: bool = False):
    font_paths = (
        (
            "C:\\Windows\\Fonts\\YuGothB.ttc",
            "C:\\Windows\\Fonts\\YuGothM.ttc",
            "C:\\Windows\\Fonts\\msgothic.ttc",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/truetype/noto/NotoSansCJK-Bold.ttc",
        )
        if bold
        else (
            "C:\\Windows\\Fonts\\YuGothM.ttc",
            "C:\\Windows\\Fonts\\YuGothR.ttc",
            "C:\\Windows\\Fonts\\msgothic.ttc",
            "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
            "/usr/share/fonts/truetype/noto/NotoSansCJK-Regular.ttc",
        )
    )
    for font_path in font_paths:
        if Path(font_path).is_file():
            return ImageFont.truetype(font_path, size=size)
    return _thumbnail_font(size, bold=bold)


def _is_cjk_character(character: str) -> bool:
    codepoint = ord(character)
    return (
        0x3000 <= codepoint <= 0x30FF
        or 0x3400 <= codepoint <= 0x4DBF
        or 0x4E00 <= codepoint <= 0x9FFF
        or 0xAC00 <= codepoint <= 0xD7AF
    )


def _draw_thumbnail_text(
    draw,
    position: tuple[int, int],
    text: str,
    fill: tuple[int, int, int] | tuple[int, int, int, int],
    size: int = 14,
    bold: bool = False,
) -> None:
    if not text:
        return
    x, y = position
    latin_font = _thumbnail_font(size, bold=bold)
    cjk_font = _thumbnail_cjk_font(size, bold=bold)
    run_start = 0
    current_is_cjk = _is_cjk_character(text[0])
    for idx in range(1, len(text)):
        char_is_cjk = _is_cjk_character(text[idx])
        if char_is_cjk != current_is_cjk:
            segment = text[run_start:idx]
            font = cjk_font if current_is_cjk else latin_font
            draw.text((x, y), segment, fill=fill, font=font)
            x += int(draw.textlength(segment, font=font))
            run_start = idx
            current_is_cjk = char_is_cjk
    segment = text[run_start:]
    font = cjk_font if current_is_cjk else latin_font
    draw.text((x, y), segment, fill=fill, font=font)


@dataclass(frozen=True)
class DeckTheme:
    name: str
    background_rgb: tuple[int, int, int]
    title_rgb: tuple[int, int, int]
    body_rgb: tuple[int, int, int]
    accent_rgb: tuple[int, int, int]
    title_font: str
    body_font: str
    surface_rgb: tuple[int, int, int] = (255, 255, 255)
    border_rgb: tuple[int, int, int] = (218, 227, 241)
    muted_rgb: tuple[int, int, int] = (100, 116, 139)
    soft_rgb: tuple[int, int, int] = (235, 242, 254)


THEMES: dict[str, DeckTheme] = {
    "Ocean": DeckTheme(
        name="Ocean",
        background_rgb=(245, 248, 252),
        title_rgb=(12, 43, 84),
        body_rgb=(33, 41, 52),
        accent_rgb=(37, 99, 235),
        title_font="Aptos Display",
        body_font="Aptos",
        surface_rgb=(255, 255, 255),
        border_rgb=(218, 227, 241),
        muted_rgb=(96, 112, 136),
        soft_rgb=(235, 242, 254),
    ),
    "Sakura": DeckTheme(
        name="Sakura",
        background_rgb=(255, 249, 247),
        title_rgb=(30, 41, 59),
        body_rgb=(51, 65, 85),
        accent_rgb=(190, 24, 93),
        title_font="Aptos Display",
        body_font="Aptos",
        surface_rgb=(255, 255, 255),
        border_rgb=(244, 214, 224),
        muted_rgb=(136, 96, 114),
        soft_rgb=(253, 241, 245),
    ),
    "Midnight": DeckTheme(
        name="Midnight",
        background_rgb=(15, 23, 42),
        title_rgb=(248, 250, 252),
        body_rgb=(218, 226, 238),
        accent_rgb=(129, 140, 248),
        title_font="Aptos Display",
        body_font="Aptos",
        surface_rgb=(30, 41, 59),
        border_rgb=(51, 65, 85),
        muted_rgb=(148, 163, 184),
        soft_rgb=(37, 49, 77),
    ),
    "Forest": DeckTheme(
        name="Forest",
        background_rgb=(244, 248, 245),
        title_rgb=(18, 61, 44),
        body_rgb=(37, 56, 46),
        accent_rgb=(16, 152, 102),
        title_font="Aptos Display",
        body_font="Calibri",
        surface_rgb=(255, 255, 255),
        border_rgb=(209, 233, 223),
        muted_rgb=(92, 123, 110),
        soft_rgb=(228, 246, 238),
    ),
    "Sunset": DeckTheme(
        name="Sunset",
        background_rgb=(253, 248, 242),
        title_rgb=(74, 37, 17),
        body_rgb=(84, 58, 44),
        accent_rgb=(234, 106, 43),
        title_font="Aptos Display",
        body_font="Calibri",
        surface_rgb=(255, 255, 255),
        border_rgb=(241, 223, 201),
        muted_rgb=(140, 107, 84),
        soft_rgb=(252, 236, 220),
    ),
}


@dataclass
class DeckOptions:
    deck_title: str
    slide_title_column: str
    slide_content_columns: list[str]
    subtitle_column: str | None = None
    theme_name: str = "Ocean"
    layout_mode: str = "auto"
    max_slides: int | None = None
    background_style: str = "soft_shapes"
    template_pptx_bytes: bytes | None = None
    template_cover_layout_index: int = 0
    template_body_layout_index: int = 1
    # Keys are the target shape's stable `shape.shape_id` (from python-pptx),
    # not its positional index in `slide.shapes`. This keeps the mapping valid
    # even if shapes are reordered/added/removed in the source template later.
    template_shape_column_map: dict[int, str | list[str]] | None = None
    template_shape_value_separator: str = "\n"
    template_shape_font_size_map: dict[int, float] | None = None
    template_text_font_name: str | None = "Arial"
    template_group_rows_per_slide: int = 1
    auto_advance_seconds: float | None = None
    reveal_template_shapes: bool = False
    logo_image_bytes: bytes | None = None
    logo_position: str = "top_right"
    logo_width_inches: float = 1.0
    image_column: str | None = None
    image_position: str = "right_panel"


def _safe_value(value: object) -> str:
    if value is None:
        return ""
    text = str(value).strip()
    if text.lower() == "nan":
        return ""
    return text


def _split_cell_value(value: object) -> list[str]:
    text = _safe_value(value)
    if not text:
        return []

    for separator in ["\r\n", "\n", ";", "、", "，", ",", "|"]:
        if separator in text:
            return [part.strip() for part in text.split(separator) if part.strip()]

    return [text]


def _safe_column_value(row: pd.Series, column: str) -> str:
    if column in row.index:
        return _safe_value(row.get(column, ""))

    base_column, dot, part_number = column.rpartition(".")
    if not dot or not base_column or not part_number.isdigit() or base_column not in row.index:
        return ""

    parts = _split_cell_value(row.get(base_column, ""))
    part_index = int(part_number) - 1
    if part_index < 0 or part_index >= len(parts):
        return ""
    return parts[part_index]


def _build_bullets(row: pd.Series, content_columns: Iterable[str]) -> list[str]:
    bullets: list[str] = []
    for col in content_columns:
        v = _safe_value(row.get(col, ""))
        if v:
            bullets.append(v)
    return bullets


def _build_labeled_items(row: pd.Series, content_columns: Iterable[str]) -> list[tuple[str, str]]:
    items: list[tuple[str, str]] = []
    for col in content_columns:
        v = _safe_value(row.get(col, ""))
        if v:
            items.append((str(col), v))
    return items


def _build_shape_values(
    row: pd.Series,
    shape_column_map: dict[int, str | list[str]],
    separator: str,
) -> dict[int, str]:
    """Build shape text values. Keys of `shape_column_map` are stable
    `shape.shape_id` values (see DeckOptions.template_shape_column_map), not
    positional indices, so the result dict is also keyed by shape_id."""
    values: dict[int, str] = {}
    for shape_id, columns in shape_column_map.items():
        selected_columns = [columns] if isinstance(columns, str) else list(columns)
        parts = [_safe_column_value(row, column) for column in selected_columns]
        parts = [part for part in parts if part]
        values[shape_id] = separator.join(parts)
    return values


def _build_group_shape_values(
    rows: pd.DataFrame,
    shape_column_map: dict[int, str | list[str]],
    separator: str,
) -> dict[int, str]:
    """Same as `_build_shape_values` but for grouped rows; keys are shape_id."""
    values: dict[int, str] = {}
    for shape_id, columns in shape_column_map.items():
        selected_columns = [columns] if isinstance(columns, str) else list(columns)
        parts = [_safe_group_column_value(rows, column) for column in selected_columns]
        parts = [part for part in parts if part]
        values[shape_id] = separator.join(parts)
    return values


def _safe_group_column_value(rows: pd.DataFrame, column: str) -> str:
    if rows.empty:
        return ""

    base_column, dot, row_number = column.rpartition(".")
    if dot and base_column and row_number.isdigit() and base_column in rows.columns:
        row_index = int(row_number) - 1
        if 0 <= row_index < len(rows):
            return _safe_value(rows.iloc[row_index].get(base_column, ""))
        return ""

    if column in rows.columns:
        return _safe_value(rows.iloc[0].get(column, ""))

    return ""


def available_theme_names() -> list[str]:
    return list(THEMES.keys())


def available_layout_modes() -> list[str]:
    return ["auto", "cards", "bullets", "two_columns", "quote"]


def available_background_styles() -> list[str]:
    return ["solid", "soft_shapes", "diagonal_band"]


def _rgb(value: tuple[int, int, int]) -> RGBColor:
    return RGBColor(value[0], value[1], value[2])


def _resolve_theme(theme_name: str) -> DeckTheme:
    if theme_name in THEMES:
        return THEMES[theme_name]
    return THEMES["Ocean"]


def _style_background(slide, theme: DeckTheme) -> None:
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = _rgb(theme.background_rgb)


def _disable_shape_shadow(shape) -> None:
    shape.shadow.inherit = False
    sp_pr = shape._element.spPr
    existing = sp_pr.find(qn("a:effectLst"))
    if existing is not None:
        sp_pr.remove(existing)
    sp_pr.append(OxmlElement("a:effectLst"))


def _set_shape_fill_alpha(shape, alpha_percent: int) -> None:
    """Set real OOXML alpha transparency (0-100, where 100 = fully opaque)."""
    srgb = shape._element.spPr.find(f".//{qn('a:srgbClr')}")
    if srgb is None:
        return
    for old in list(srgb.findall(qn("a:alpha"))):
        srgb.remove(old)
    alpha = OxmlElement("a:alpha")
    alpha.set("val", str(max(0, min(100, int(alpha_percent))) * 1000))
    srgb.append(alpha)


def _add_background_decorations(slide, theme: DeckTheme, background_style: str) -> None:
    if background_style == "solid":
        return

    if background_style == "diagonal_band":
        band = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE,
            Inches(10.6),
            Inches(0),
            Inches(2.733),
            Inches(7.5),
        )
        band.fill.solid()
        band.fill.fore_color.rgb = _rgb(theme.accent_rgb)
        _set_shape_fill_alpha(band, 8)
        band.line.fill.background()
        _disable_shape_shadow(band)

        side = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE,
            Inches(13.15),
            Inches(0),
            Inches(0.183),
            Inches(7.5),
        )
        side.fill.solid()
        side.fill.fore_color.rgb = _rgb(theme.accent_rgb)
        _set_shape_fill_alpha(side, 28)
        side.line.fill.background()
        _disable_shape_shadow(side)
        return

    # Subtle modern soft accent corner strictly within slide bounds
    soft_panel = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(0),
        Inches(6.72),
        Inches(13.333),
        Inches(0.78),
    )
    soft_panel.fill.solid()
    soft_panel.fill.fore_color.rgb = _rgb(theme.accent_rgb)
    _set_shape_fill_alpha(soft_panel, 6)
    soft_panel.line.fill.background()
    _disable_shape_shadow(soft_panel)


def _add_accent_bar(slide, theme: DeckTheme) -> None:
    bar = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(0),
        Inches(0),
        Inches(13.333),
        Inches(0.09),
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = _rgb(theme.accent_rgb)
    bar.line.fill.background()
    _disable_shape_shadow(bar)


def _add_default_card_shape(
    slide,
    left: float,
    top: float,
    width: float,
    height: float,
    theme: DeckTheme,
    use_soft_fill: bool = False,
    radius: float = 0.04,
):
    card = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Inches(left),
        Inches(top),
        Inches(width),
        Inches(height),
    )
    if len(card.adjustments) > 0:
        card.adjustments[0] = radius
    card.fill.solid()
    card.fill.fore_color.rgb = _rgb(theme.soft_rgb if use_soft_fill else theme.surface_rgb)
    card.line.color.rgb = _rgb(theme.border_rgb)
    card.line.width = Pt(1.0)
    _disable_shape_shadow(card)
    return card


def _add_default_cover(slide, deck_title: str, item_count: int, total_slides: int, theme: DeckTheme, background_style: str) -> None:
    _style_background(slide, theme)
    _add_background_decorations(slide, theme, background_style)

    left_bar = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0), Inches(0), Inches(0.24), Inches(7.5))
    left_bar.fill.solid()
    left_bar.fill.fore_color.rgb = _rgb(theme.accent_rgb)
    left_bar.line.fill.background()
    _disable_shape_shadow(left_bar)

    right_panel = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(9.55), Inches(0), Inches(3.783), Inches(7.5))
    right_panel.fill.solid()
    right_panel.fill.fore_color.rgb = _rgb(theme.soft_rgb)
    right_panel.line.fill.background()
    _disable_shape_shadow(right_panel)

    divider = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(9.55), Inches(0), Inches(0.025), Inches(7.5))
    divider.fill.solid()
    divider.fill.fore_color.rgb = _rgb(theme.border_rgb)
    divider.line.fill.background()
    _disable_shape_shadow(divider)

    title_box = slide.shapes.add_textbox(Inches(0.95), Inches(2.05), Inches(8.15), Inches(1.85))
    tf = title_box.text_frame
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = deck_title
    _set_paragraph_font(p, theme.title_font)
    p.font.bold = True
    p.font.size = Pt(44)
    p.font.color.rgb = _rgb(theme.title_rgb)

    sub_box = slide.shapes.add_textbox(Inches(0.98), Inches(4.02), Inches(7.9), Inches(0.65))
    stf = sub_box.text_frame
    stf.clear()
    stf.word_wrap = True
    sp = stf.paragraphs[0]
    sp.text = f"{item_count} mục nội dung  ·  Tạo ngày {datetime.now().strftime('%d/%m/%Y')}"
    _set_paragraph_font(sp, theme.body_font)
    sp.font.size = Pt(19)
    sp.font.color.rgb = _rgb(theme.muted_rgb)

    accent_rule = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0.98), Inches(4.92), Inches(1.45), Inches(0.07))
    accent_rule.fill.solid()
    accent_rule.fill.fore_color.rgb = _rgb(theme.accent_rgb)
    accent_rule.line.fill.background()
    _disable_shape_shadow(accent_rule)

    _add_footer(slide, deck_title, 1, total_slides, theme)
    add_slide_transition(slide, kind="fade", speed="med")


def _add_title(slide, title: str, theme: DeckTheme) -> None:
    title_box = slide.shapes.add_textbox(Inches(0.65), Inches(0.32), Inches(10.65), Inches(0.85))
    tf = title_box.text_frame
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title
    _set_paragraph_font(p, theme.title_font)
    p.font.bold = True
    p.font.size = Pt(34)
    p.font.color.rgb = _rgb(theme.title_rgb)


def _add_subtitle(slide, subtitle: str, theme: DeckTheme) -> None:
    if not subtitle:
        return
    subtitle_box = slide.shapes.add_textbox(Inches(0.67), Inches(1.16), Inches(10.5), Inches(0.46))
    tf = subtitle_box.text_frame
    tf.clear()
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = subtitle
    _set_paragraph_font(p, theme.body_font)
    p.font.bold = True
    p.font.size = Pt(18)
    p.font.color.rgb = _rgb(theme.accent_rgb)


def _add_header_divider(slide, theme: DeckTheme, top: float = 1.72) -> None:
    line = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0.65), Inches(top), Inches(12.03), Inches(0.018))
    line.fill.solid()
    line.fill.fore_color.rgb = _rgb(theme.border_rgb)
    line.line.fill.background()
    _disable_shape_shadow(line)


def _add_footer(slide, deck_title: str, index: int, total: int, theme: DeckTheme) -> None:
    footer = slide.shapes.add_textbox(Inches(0.65), Inches(7.02), Inches(12.0), Inches(0.32))
    tf = footer.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = f"{deck_title}    |    {index}/{total}"
    _set_paragraph_font(p, theme.body_font)
    p.font.size = Pt(11)
    p.font.color.rgb = _rgb(theme.muted_rgb)


def _choose_layout_mode(bullets: list[str], requested: str) -> str:
    if requested in {"cards", "bullets", "two_columns", "quote"}:
        return requested

    if not bullets:
        return "cards"

    long_items = [b for b in bullets if len(b) > 130]
    if len(long_items) >= 1 and len(bullets) <= 2:
        return "quote"

    if len(bullets) <= 6:
        return "cards"

    return "two_columns"


def _add_cards_layout(
    slide,
    items: list[tuple[str, str]],
    theme: DeckTheme,
    max_width: float = 12.03,
    top_start: float = 1.98,
) -> list[list[int]]:
    if not items:
        items = [("Nội dung", "Chưa có dữ liệu")]

    left_start = 0.65
    avail_h = 4.82
    gap_x = 0.30
    gap_y = 0.28
    count = len(items)
    reveal_groups: list[list[int]] = []

    if count == 1:
        boxes = [(left_start, top_start, max_width, avail_h)]
    elif count == 2:
        if max_width < 8.0:
            each_h = (avail_h - gap_y) / 2
            boxes = [
                (left_start, top_start, max_width, each_h),
                (left_start, top_start + each_h + gap_y, max_width, each_h),
            ]
        else:
            each_w = (max_width - gap_x) / 2
            boxes = [
                (left_start, top_start, each_w, avail_h),
                (left_start + each_w + gap_x, top_start, each_w, avail_h),
            ]
    elif count == 3:
        if max_width < 8.0:
            each_h = (avail_h - 2 * gap_y) / 3
            boxes = [(left_start, top_start + i * (each_h + gap_y), max_width, each_h) for i in range(3)]
        else:
            top_h = 2.05
            bot_h = avail_h - top_h - gap_y
            half_w = (max_width - gap_x) / 2
            boxes = [
                (left_start, top_start, max_width, top_h),
                (left_start, top_start + top_h + gap_y, half_w, bot_h),
                (left_start + half_w + gap_x, top_start + top_h + gap_y, half_w, bot_h),
            ]
    elif count == 4:
        each_w = (max_width - gap_x) / 2
        each_h = (avail_h - gap_y) / 2
        boxes = [
            (left_start + (i % 2) * (each_w + gap_x), top_start + (i // 2) * (each_h + gap_y), each_w, each_h)
            for i in range(4)
        ]
    else:
        cols = 2 if max_width < 8.0 else 3
        shown = items[:6]
        rows = (len(shown) + cols - 1) // cols
        each_w = (max_width - (cols - 1) * gap_x) / cols
        each_h = (avail_h - (rows - 1) * gap_y) / rows
        boxes = [
            (left_start + (i % cols) * (each_w + gap_x), top_start + (i // cols) * (each_h + gap_y), each_w, each_h)
            for i in range(len(shown))
        ]
        items = shown

    for idx, ((label, value), (x, y, w, h)) in enumerate(zip(items, boxes)):
        card = _add_default_card_shape(slide, x, y, w, h, theme, use_soft_fill=(idx == 0 and count >= 2), radius=0.045)
        bar = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE,
            Inches(x + 0.28),
            Inches(y + 0.20),
            Inches(0.58),
            Inches(0.055),
        )
        bar.fill.solid()
        bar.fill.fore_color.rgb = _rgb(theme.accent_rgb)
        bar.line.fill.background()
        _disable_shape_shadow(bar)

        lbl_box = slide.shapes.add_textbox(Inches(x + 0.28), Inches(y + 0.34), Inches(w - 0.56), Inches(0.36))
        ltf = lbl_box.text_frame
        ltf.clear()
        ltf.word_wrap = True
        lp = ltf.paragraphs[0]
        lp.text = label
        _set_paragraph_font(lp, theme.body_font)
        lp.font.bold = True
        lp.font.size = Pt(13)
        lp.font.color.rgb = _rgb(theme.accent_rgb)

        val_box = slide.shapes.add_textbox(Inches(x + 0.28), Inches(y + 0.74), Inches(w - 0.56), Inches(max(0.6, h - 0.92)))
        vtf = val_box.text_frame
        vtf.clear()
        vtf.word_wrap = True
        val_size = 26 if count == 1 else (23 if count <= 2 else (20 if count <= 4 else 17))
        if len(value) > 90:
            val_size = max(15, val_size - 4)
        for line_i, line in enumerate(value.splitlines() or [value]):
            vp = vtf.paragraphs[0] if line_i == 0 else vtf.add_paragraph()
            vp.text = line
            vp.line_spacing = 1.25
            _set_paragraph_font(vp, theme.body_font)
            vp.font.bold = (idx == 0 and len(value) <= 60)
            vp.font.size = Pt(val_size)
            vp.font.color.rgb = _rgb(theme.title_rgb if idx == 0 else theme.body_rgb)

        reveal_groups.append([int(card.shape_id), int(bar.shape_id), int(lbl_box.shape_id), int(val_box.shape_id)])

    return reveal_groups


def _add_bullet_layout(
    slide,
    bullets: list[str],
    theme: DeckTheme,
    max_width: float = 12.03,
    top_start: float = 1.98,
    labeled_items: list[tuple[str, str]] | None = None,
) -> list[list[int]]:
    card = _add_default_card_shape(slide, 0.65, top_start, max_width, 4.82, theme, radius=0.035)
    body = slide.shapes.add_textbox(Inches(1.0), Inches(top_start + 0.30), Inches(max_width - 0.7), Inches(4.25))
    tf = body.text_frame
    tf.clear()
    tf.word_wrap = True

    entries = (
        [f"•  {lbl}: {val}" for lbl, val in labeled_items]
        if labeled_items
        else [f"•  {b}" for b in (bullets or ["No content"])]
    )
    font_pt = 20 if len(entries) <= 4 else 17
    for i, text in enumerate(entries):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = text
        p.space_after = Pt(10)
        p.line_spacing = 1.22
        _set_paragraph_font(p, theme.body_font)
        p.font.size = Pt(font_pt)
        p.font.color.rgb = _rgb(theme.body_rgb)

    return [[int(card.shape_id), int(body.shape_id)]]


def _add_two_columns_layout(
    slide,
    bullets: list[str],
    theme: DeckTheme,
    max_width: float = 12.03,
    top_start: float = 1.98,
    labeled_items: list[tuple[str, str]] | None = None,
) -> list[list[int]]:
    entries = (
        [f"•  {lbl}: {val}" for lbl, val in labeled_items]
        if labeled_items
        else [f"•  {b}" for b in (bullets or ["No content"])]
    )
    midpoint = (len(entries) + 1) // 2
    col_groups = [entries[:midpoint], entries[midpoint:] or ["-"]]
    gap_x = 0.33
    each_w = (max_width - gap_x) / 2
    reveal_groups: list[list[int]] = []

    for idx, items in enumerate(col_groups):
        x = 0.65 + idx * (each_w + gap_x)
        card = _add_default_card_shape(slide, x, top_start, each_w, 4.82, theme, use_soft_fill=(idx == 0), radius=0.04)
        bar = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(x + 0.28), Inches(top_start + 0.22), Inches(0.65), Inches(0.06))
        bar.fill.solid()
        bar.fill.fore_color.rgb = _rgb(theme.accent_rgb)
        bar.line.fill.background()
        _disable_shape_shadow(bar)

        box = slide.shapes.add_textbox(Inches(x + 0.28), Inches(top_start + 0.48), Inches(each_w - 0.56), Inches(4.05))
        tf = box.text_frame
        tf.clear()
        tf.word_wrap = True
        for i, item in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = item
            p.space_after = Pt(10)
            p.line_spacing = 1.22
            _set_paragraph_font(p, theme.body_font)
            p.font.size = Pt(18)
            p.font.color.rgb = _rgb(theme.body_rgb)
        reveal_groups.append([int(card.shape_id), int(bar.shape_id), int(box.shape_id)])

    return reveal_groups


def _add_quote_layout(
    slide,
    bullets: list[str],
    theme: DeckTheme,
    max_width: float = 12.03,
    top_start: float = 1.98,
) -> list[list[int]]:
    if not bullets:
        bullets = ["No content"]

    quote = max(bullets, key=len)
    rest = [b for b in bullets if b != quote]
    reveal_groups: list[list[int]] = []

    q_h = 2.85 if rest else 4.65
    q_card = _add_default_card_shape(slide, 0.65, top_start, max_width, q_h, theme, use_soft_fill=True, radius=0.045)
    q_bar = slide.shapes.add_shape(MSO_AUTO_SHAPE_TYPE.RECTANGLE, Inches(0.65), Inches(top_start), Inches(0.14), Inches(q_h))
    q_bar.fill.solid()
    q_bar.fill.fore_color.rgb = _rgb(theme.accent_rgb)
    q_bar.line.fill.background()
    _disable_shape_shadow(q_bar)

    quote_box = slide.shapes.add_textbox(Inches(1.05), Inches(top_start + 0.30), Inches(max_width - 0.7), Inches(q_h - 0.55))
    quote_tf = quote_box.text_frame
    quote_tf.clear()
    quote_tf.word_wrap = True
    p = quote_tf.paragraphs[0]
    p.text = f'"{quote}"'
    p.line_spacing = 1.25
    _set_paragraph_font(p, theme.title_font)
    p.font.size = Pt(26 if len(quote) <= 140 else 21)
    p.font.bold = True
    p.font.color.rgb = _rgb(theme.title_rgb)
    reveal_groups.append([int(q_card.shape_id), int(q_bar.shape_id), int(quote_box.shape_id)])

    if rest:
        d_top = top_start + q_h + 0.25
        d_h = max(1.4, 4.82 - q_h - 0.25)
        d_card = _add_default_card_shape(slide, 0.65, d_top, max_width, d_h, theme, radius=0.05)
        details = slide.shapes.add_textbox(Inches(1.0), Inches(d_top + 0.22), Inches(max_width - 0.65), Inches(d_h - 0.4))
        details_tf = details.text_frame
        details_tf.clear()
        details_tf.word_wrap = True
        for i, item in enumerate(rest[:3]):
            rp = details_tf.paragraphs[0] if i == 0 else details_tf.add_paragraph()
            rp.text = item
            rp.space_after = Pt(6)
            _set_paragraph_font(rp, theme.body_font)
            rp.font.size = Pt(17)
            rp.font.color.rgb = _rgb(theme.body_rgb)
        reveal_groups.append([int(d_card.shape_id), int(details.shape_id)])

    return reveal_groups


def _add_grouped_default_rows_layout(
    slide,
    rows: pd.DataFrame,
    title_col: str,
    subtitle_col: str | None,
    content_cols: list[str],
    theme: DeckTheme,
    start_row_number: int,
    top_start: float = 1.62,
) -> list[list[int]]:
    """Render multiple Excel rows cleanly onto one 16:9 default slide (2..20 rows)."""
    row_list = [row for _, row in rows.iterrows()]
    count = len(row_list)
    if count == 0:
        return []

    left_start = 0.65
    max_width = 12.03
    avail_h = 5.20
    reveal_groups: list[list[int]] = []

    if count <= 6:
        cols = 2 if count in (2, 4) else 3
        grid_rows = (count + cols - 1) // cols
        gap_x = 0.28
        gap_y = 0.26
        card_w = (max_width - (cols - 1) * gap_x) / cols
        card_h = (avail_h - (grid_rows - 1) * gap_y) / grid_rows

        for idx, row in enumerate(row_list):
            r = idx // cols
            c = idx % cols
            x = left_start + c * (card_w + gap_x)
            y = top_start + r * (card_h + gap_y)

            card = _add_default_card_shape(slide, x, y, card_w, card_h, theme, use_soft_fill=False, radius=0.05)
            bar = slide.shapes.add_shape(
                MSO_AUTO_SHAPE_TYPE.RECTANGLE,
                Inches(x + 0.22),
                Inches(y + 0.16),
                Inches(0.50),
                Inches(0.05),
            )
            bar.fill.solid()
            bar.fill.fore_color.rgb = _rgb(theme.accent_rgb)
            bar.line.fill.background()
            _disable_shape_shadow(bar)

            num_box = slide.shapes.add_textbox(Inches(x + card_w - 0.78), Inches(y + 0.10), Inches(0.58), Inches(0.30))
            ntf = num_box.text_frame
            ntf.clear()
            np = ntf.paragraphs[0]
            np.text = f"{start_row_number + idx:02d}"
            _set_paragraph_font(np, theme.body_font)
            np.font.bold = True
            np.font.size = Pt(12)
            np.font.color.rgb = _rgb(theme.accent_rgb)

            title_text = _safe_value(row.get(title_col, "")) or "Untitled"
            sub_text = _safe_value(row.get(subtitle_col, "")) if subtitle_col else ""
            body_parts = _build_bullets(row, content_cols)

            body_box = slide.shapes.add_textbox(
                Inches(x + 0.22),
                Inches(y + 0.38),
                Inches(card_w - 0.44),
                Inches(max(0.8, card_h - 0.50)),
            )
            btf = body_box.text_frame
            btf.clear()
            btf.word_wrap = True

            tp = btf.paragraphs[0]
            tp.text = title_text
            tp.space_after = Pt(4)
            _set_paragraph_font(tp, theme.title_font)
            tp.font.bold = True
            tp.font.size = Pt(22 if count <= 4 else 19)
            tp.font.color.rgb = _rgb(theme.title_rgb)

            if sub_text:
                sp = btf.add_paragraph()
                sp.text = sub_text
                sp.space_after = Pt(4)
                _set_paragraph_font(sp, theme.body_font)
                sp.font.bold = True
                sp.font.size = Pt(14 if count <= 4 else 13)
                sp.font.color.rgb = _rgb(theme.accent_rgb)

            if body_parts:
                bp = btf.add_paragraph()
                bp.text = " · ".join(body_parts) if count >= 5 else "\n".join(body_parts[:3])
                bp.line_spacing = 1.2
                _set_paragraph_font(bp, theme.body_font)
                bp.font.size = Pt(15 if count <= 4 else 13.5)
                bp.font.color.rgb = _rgb(theme.body_rgb)

            reveal_groups.append([int(card.shape_id), int(bar.shape_id), int(num_box.shape_id), int(body_box.shape_id)])

        return reveal_groups

    # 7..20 rows: crisp 2-column compact strip layout
    cols = 2
    per_col = (count + 1) // 2
    gap_x = 0.28
    gap_y = 0.10
    col_w = (max_width - gap_x) / cols
    row_h = max(0.40, (avail_h - (per_col - 1) * gap_y) / max(per_col, 1))
    font_pt = 13 if per_col <= 6 else (11.5 if per_col <= 8 else 10.5)

    for idx, row in enumerate(row_list):
        c = 0 if idx < per_col else 1
        r = idx if idx < per_col else idx - per_col
        x = left_start + c * (col_w + gap_x)
        y = top_start + r * (row_h + gap_y)

        strip = _add_default_card_shape(slide, x, y, col_w, row_h, theme, use_soft_fill=(r % 2 == 0), radius=0.08)
        text_box = slide.shapes.add_textbox(Inches(x + 0.16), Inches(y + 0.04), Inches(col_w - 0.30), Inches(max(0.30, row_h - 0.08)))
        tf = text_box.text_frame
        tf.clear()
        tf.word_wrap = True
        p = tf.paragraphs[0]

        title_text = _safe_value(row.get(title_col, "")) or "Untitled"
        sub_text = _safe_value(row.get(subtitle_col, "")) if subtitle_col else ""
        parts = [title_text]
        if sub_text:
            parts.append(f"({sub_text})")
        body_parts = _build_bullets(row, content_cols)
        if body_parts:
            parts.append("— " + " · ".join(body_parts[:2]))
        p.text = f"{start_row_number + idx:02d}. " + " ".join(parts)
        _set_paragraph_font(p, theme.body_font)
        p.font.size = Pt(font_pt)
        p.font.color.rgb = _rgb(theme.body_rgb)
        reveal_groups.append([int(strip.shape_id), int(text_box.shape_id)])

    return reveal_groups


def _add_rel_safe(rels, reltype: str, target_ref, is_external: bool) -> str | None:
    # python-pptx 1.x exposes relationship creation as a private API.
    if hasattr(rels, "_add_relationship"):
        try:
            return rels._add_relationship(reltype, target_ref, is_external)  # type: ignore[attr-defined]
        except TypeError:
            try:
                return rels._add_relationship(reltype, target_ref)  # type: ignore[attr-defined]
            except Exception:
                pass
        except Exception:
            pass

    if hasattr(rels, "get_or_add"):
        try:
            return rels.get_or_add(reltype, target_ref)  # type: ignore[attr-defined]
        except Exception:
            pass

    return None


def _remap_rel_ids_in_element(element, rel_id_map: dict[str, str]) -> None:
    if not rel_id_map:
        return
    for node in element.iter():
        attrib = node.attrib
        for key in _REL_ATTR_KEYS:
            old_rid = attrib.get(key)
            if old_rid and old_rid in rel_id_map:
                attrib[key] = rel_id_map[old_rid]


def _clear_slide_sp_tree_shapes(target_slide) -> None:
    sp_tree = target_slide.shapes._spTree
    for child in list(sp_tree):
        if child.tag in _SHAPE_XML_TAGS:
            sp_tree.remove(child)


def _replace_txbody_text(
    tx_body,
    text: str,
    paragraph_properties,
    run_properties,
    font_size_points: float | None = None,
    font_name: str | None = None,
) -> None:
    tf = TextFrame(tx_body, None)
    tf.clear()
    tf.word_wrap = True
    if not text:
        return

    lines = text.splitlines() or [text]
    for line_index, line in enumerate(lines):
        paragraph = tf.paragraphs[0] if line_index == 0 else tf.add_paragraph()
        if paragraph_properties is not None:
            current_ppr = paragraph._p.pPr
            if current_ppr is not None:
                paragraph._p.remove(current_ppr)
            paragraph._p.insert(0, deepcopy(paragraph_properties))
        paragraph.text = line
        if run_properties is None:
            if font_size_points is not None and font_size_points > 0:
                for run in paragraph.runs:
                    run.font.size = Pt(font_size_points)
            if font_name:
                _set_paragraph_font(paragraph, font_name)
            else:
                for run in paragraph.runs:
                    _set_run_east_asian_font(run)
            continue

        for run in paragraph.runs:
            current = run._r.rPr
            if current is not None:
                run._r.remove(current)
            run._r.insert(0, deepcopy(run_properties))
            if font_size_points is not None and font_size_points > 0:
                run.font.size = Pt(font_size_points)
            if font_name:
                run.font.name = font_name
            _set_run_east_asian_font(run)


class _TemplateSlidePrototype:
    """Precomputed template slide blueprint for fast repeated cloning."""

    def __init__(self, source_slide, mapped_shape_ids: set[int] | None = None) -> None:
        self.slide_layout = source_slide.slide_layout
        self.rels: list[tuple[str, str, object, bool]] = []
        for rel in source_slide.part.rels.values():
            if "notesSlide" in rel.reltype or "slideLayout" in rel.reltype:
                continue
            target_ref = rel.target_ref if rel.is_external else rel.target_part
            self.rels.append((rel.rId, rel.reltype, target_ref, rel.is_external))

        source_bg = source_slide._element.cSld.bg
        self.bg_element = deepcopy(source_bg) if source_bg is not None else None
        self.transition_elements = [
            deepcopy(child) for child in source_slide._element if child.tag.endswith("}transition")
        ]
        self.timing_elements = [
            deepcopy(child) for child in source_slide._element if child.tag.endswith("}timing")
        ]
        self.has_timing = bool(self.timing_elements)

        self.shape_elements: list[tuple[object, int | None]] = []
        self.shape_styles: dict[int, tuple[object, object]] = {}

        for shape in source_slide.shapes:
            shape_copy = deepcopy(shape.element)
            shape_id = int(shape.shape_id) if hasattr(shape, "shape_id") else None
            if mapped_shape_ids is not None and hasattr(shape, "text_frame") and shape_id is not None:
                if shape_id in mapped_shape_ids:
                    self.shape_styles[shape_id] = (
                        _first_paragraph_properties(shape),
                        _first_run_properties(shape),
                    )
                    self.shape_elements.append((shape_copy, shape_id))
                    continue
                if not _is_template_label_shape(shape):
                    tx_body = shape_copy.find(qn("p:txBody"))
                    if tx_body is not None:
                        TextFrame(tx_body, None).clear()
            self.shape_elements.append((shape_copy, None))

    def clone_into(
        self,
        presentation: Presentation,
        shape_values: dict[int, str] | None = None,
        font_size_map: dict[int, float] | None = None,
        font_name: str | None = None,
    ):
        target = presentation.slides.add_slide(self.slide_layout)
        _clear_slide_sp_tree_shapes(target)

        rel_id_map: dict[str, str] = {}
        for old_rid, reltype, target_ref, is_external in self.rels:
            new_rid = _add_rel_safe(target.part.rels, reltype, target_ref, is_external)
            if new_rid and new_rid != old_rid:
                rel_id_map[old_rid] = new_rid

        if self.bg_element is not None:
            bg_copy = deepcopy(self.bg_element)
            if rel_id_map:
                _remap_rel_ids_in_element(bg_copy, rel_id_map)
            target_bg = target._element.cSld.bg
            if target_bg is not None:
                target._element.cSld.remove(target_bg)
            target._element.cSld.insert(0, bg_copy)

        sp_tree = target.shapes._spTree
        for proto_el, mapped_shape_id in self.shape_elements:
            shape_copy = deepcopy(proto_el)
            if rel_id_map:
                _remap_rel_ids_in_element(shape_copy, rel_id_map)
            if shape_values is not None and mapped_shape_id is not None and mapped_shape_id in shape_values:
                tx_body = shape_copy.find(qn("p:txBody"))
                if tx_body is not None:
                    p_pr, r_pr = self.shape_styles.get(mapped_shape_id, (None, None))
                    _replace_txbody_text(
                        tx_body,
                        shape_values[mapped_shape_id],
                        p_pr,
                        r_pr,
                        (font_size_map or {}).get(mapped_shape_id),
                        font_name,
                    )
            sp_tree.insert_element_before(shape_copy, "p:extLst")

        target_el = target._element
        ext_lst = next((child for child in target_el if child.tag.endswith("}extLst")), None)
        for trans_el in self.transition_elements:
            trans_copy = deepcopy(trans_el)
            if ext_lst is not None:
                target_el.insert(list(target_el).index(ext_lst), trans_copy)
            else:
                target_el.append(trans_copy)

        for timing_el in self.timing_elements:
            timing_copy = deepcopy(timing_el)
            if ext_lst is not None:
                target_el.insert(list(target_el).index(ext_lst), timing_copy)
            else:
                target_el.append(timing_copy)

        return target


def _clone_slide_from_template(presentation: Presentation, source_slide):
    """Clone a template slide within the same presentation to preserve design."""
    return _TemplateSlidePrototype(source_slide).clone_into(presentation)


def _remove_slide_at(presentation: Presentation, index: int) -> None:
    sld_id_lst = presentation.slides._sldIdLst
    slide_id = list(sld_id_lst)[index]
    rel_id = slide_id.rId
    presentation.part.drop_rel(rel_id)
    sld_id_lst.remove(slide_id)


def _set_slide_auto_advance(slide, seconds: float | None) -> None:
    if seconds is None or seconds <= 0:
        return

    slide_element = slide._element
    existing = next((child for child in slide_element if child.tag.endswith("}transition")), None)
    if existing is not None:
        existing.set("advClick", "0")
        existing.set("advTm", str(int(seconds * 1000)))
        return

    transition = OxmlElement("p:transition")
    transition.set("advClick", "0")
    transition.set("advTm", str(int(seconds * 1000)))
    transition.append(OxmlElement("p:fade"))
    insert_before = next(
        (child for child in slide_element if child.tag.endswith("}timing") or child.tag.endswith("}extLst")),
        None,
    )
    if insert_before is not None:
        slide_element.insert(list(slide_element).index(insert_before), transition)
    else:
        slide_element.append(transition)


def add_slide_transition(slide, kind: str = "fade", speed: str = "med") -> None:
    """Attach a clean OOXML slide transition (fade, push, wipe, uncover) to a slide."""
    slide_element = slide._element
    for child in list(slide_element):
        if child.tag.endswith("}transition"):
            slide_element.remove(child)

    transition = OxmlElement("p:transition")
    transition.set("spd", speed)
    if kind == "push":
        effect = OxmlElement("p:push")
        effect.set("dir", "l")
    elif kind == "wipe":
        effect = OxmlElement("p:wipe")
        effect.set("dir", "l")
    elif kind == "cover":
        effect = OxmlElement("p:cover")
        effect.set("dir", "l")
    else:
        effect = OxmlElement("p:fade")
    transition.append(effect)

    insert_before = next(
        (child for child in slide_element if child.tag.endswith("}timing") or child.tag.endswith("}extLst")),
        None,
    )
    if insert_before is not None:
        slide_element.insert(list(slide_element).index(insert_before), transition)
    else:
        slide_element.append(transition)


def add_click_reveal_groups(slide, shape_id_groups: list[list[int]], duration_ms: int = 400) -> None:
    """Add native PowerPoint click-to-reveal Entrance Fade animations.

    Each inner list in `shape_id_groups` reveals simultaneously on one click
    (e.g. a card background + its title + its body text together), starting
    hidden until clicked via `<p:set>` (`style.visibility = visible`).
    """
    slide_element = slide._element
    for child in list(slide_element):
        if child.tag.endswith("}timing"):
            slide_element.remove(child)

    valid_ids = {int(shape.shape_id) for shape in slide.shapes}
    cleaned_groups: list[list[str]] = []
    all_animated_ids: list[str] = []
    seen_ids: set[str] = set()
    for group in shape_id_groups:
        ids = [str(int(sid)) for sid in group if int(sid) in valid_ids and str(int(sid)) not in seen_ids]
        if ids:
            cleaned_groups.append(ids)
            for sid in ids:
                seen_ids.add(sid)
                all_animated_ids.append(sid)

    if not cleaned_groups:
        return

    next_id = 1

    def _ctn(**attrs):
        nonlocal next_id
        element = OxmlElement("p:cTn")
        element.set("id", str(next_id))
        next_id += 1
        for key, value in attrs.items():
            element.set(key, value)
        return element

    timing = OxmlElement("p:timing")
    tn_lst = OxmlElement("p:tnLst")
    root_par = OxmlElement("p:par")
    root_ctn = _ctn(dur="indefinite", restart="never", nodeType="tmRoot")
    root_children = OxmlElement("p:childTnLst")
    main_seq = OxmlElement("p:seq")
    main_seq.set("concurrent", "1")
    main_seq.set("nextAc", "seek")
    main_ctn = _ctn(dur="indefinite", nodeType="mainSeq")
    main_children = OxmlElement("p:childTnLst")

    for group_ids in cleaned_groups:
        click_par = OxmlElement("p:par")
        click_ctn = _ctn(fill="hold")
        st_cond_lst = OxmlElement("p:stCondLst")
        cond = OxmlElement("p:cond")
        cond.set("delay", "indefinite")
        st_cond_lst.append(cond)
        click_children = OxmlElement("p:childTnLst")

        group_par = OxmlElement("p:par")
        group_ctn = _ctn(fill="hold")
        group_st = OxmlElement("p:stCondLst")
        group_cond = OxmlElement("p:cond")
        group_cond.set("delay", "0")
        group_st.append(group_cond)
        group_children = OxmlElement("p:childTnLst")

        for idx_in_group, shape_id in enumerate(group_ids):
            effect_par = OxmlElement("p:par")
            effect_ctn = _ctn(
                fill="hold",
                presetID="10",
                presetClass="entr",
                presetSubtype="0",
                nodeType=("clickEffect" if idx_in_group == 0 else "withEffect"),
                grpId="0",
            )
            effect_st_cond_lst = OxmlElement("p:stCondLst")
            effect_cond = OxmlElement("p:cond")
            effect_cond.set("delay", "0")
            effect_st_cond_lst.append(effect_cond)
            effect_children = OxmlElement("p:childTnLst")

            # Set visibility = visible on click so PowerPoint starts the shape hidden
            vis_set = OxmlElement("p:set")
            vis_bhvr = OxmlElement("p:cBhvr")
            vis_ctn = _ctn(dur="1", fill="hold")
            vis_st = OxmlElement("p:stCondLst")
            vis_cond = OxmlElement("p:cond")
            vis_cond.set("delay", "0")
            vis_st.append(vis_cond)
            vis_ctn.append(vis_st)
            vis_bhvr.append(vis_ctn)
            vis_tgt = OxmlElement("p:tgtEl")
            vis_sp = OxmlElement("p:spTgt")
            vis_sp.set("spid", shape_id)
            vis_tgt.append(vis_sp)
            vis_bhvr.append(vis_tgt)
            vis_attr_lst = OxmlElement("p:attrNameLst")
            vis_attr = OxmlElement("p:attrName")
            vis_attr.text = "style.visibility"
            vis_attr_lst.append(vis_attr)
            vis_bhvr.append(vis_attr_lst)
            vis_set.append(vis_bhvr)
            vis_to = OxmlElement("p:to")
            vis_str = OxmlElement("p:strVal")
            vis_str.set("val", "visible")
            vis_to.append(vis_str)
            vis_set.append(vis_to)
            effect_children.append(vis_set)

            effect = OxmlElement("p:animEffect")
            effect.set("transition", "in")
            effect.set("filter", "fade")
            behavior = OxmlElement("p:cBhvr")
            behavior.append(_ctn(dur=str(duration_ms), fill="hold"))
            target = OxmlElement("p:tgtEl")
            shape_target = OxmlElement("p:spTgt")
            shape_target.set("spid", shape_id)
            target.append(shape_target)
            behavior.append(target)
            effect.append(behavior)
            effect_children.append(effect)

            effect_ctn.append(effect_st_cond_lst)
            effect_ctn.append(effect_children)
            effect_par.append(effect_ctn)
            group_children.append(effect_par)

        group_ctn.append(group_st)
        group_ctn.append(group_children)
        group_par.append(group_ctn)
        click_children.append(group_par)
        click_ctn.append(st_cond_lst)
        click_ctn.append(click_children)
        click_par.append(click_ctn)
        main_children.append(click_par)

    main_ctn.append(main_children)
    main_seq.append(main_ctn)

    for list_tag, evt in (("p:prevCondLst", "onPrev"), ("p:nextCondLst", "onNext")):
        cond_lst = OxmlElement(list_tag)
        cond = OxmlElement("p:cond")
        cond.set("evt", evt)
        cond.set("delay", "0")
        target = OxmlElement("p:tgtEl")
        target.append(OxmlElement("p:sldTgt"))
        cond.append(target)
        cond_lst.append(cond)
        main_seq.append(cond_lst)

    root_children.append(main_seq)
    root_ctn.append(root_children)
    root_par.append(root_ctn)
    tn_lst.append(root_par)
    timing.append(tn_lst)

    build_list = OxmlElement("p:bldLst")
    for shape_id in all_animated_ids:
        build = OxmlElement("p:bldP")
        build.set("spid", shape_id)
        build.set("grpId", "0")
        build_list.append(build)
    timing.append(build_list)

    ext_lst = next((child for child in slide_element if child.tag.endswith("}extLst")), None)
    if ext_lst is not None:
        slide_element.insert(list(slide_element).index(ext_lst), timing)
    else:
        slide_element.append(timing)


def _add_reveal_animations(slide, shape_ids_to_reveal: list[int]) -> None:
    """Add click-to-reveal animations for the given shapes."""
    wanted_ids = set(shape_ids_to_reveal)
    groups = [
        [int(shape.shape_id)]
        for shape in slide.shapes
        if int(shape.shape_id) in wanted_ids and hasattr(shape, "text_frame")
    ]
    add_click_reveal_groups(slide, groups)


@lru_cache(maxsize=128)
def _load_illustration_bytes(source: str, max_dimension: int = 1000) -> bytes | None:
    """Load an illustration image from an HTTP(S) URL or local file path and optimize size."""
    cleaned = (source or "").strip()
    if not cleaned:
        return None
    raw_bytes: bytes | None = None
    try:
        if cleaned.lower().startswith(("http://", "https://")):
            resp = requests.get(cleaned, timeout=8)
            if resp.status_code == 200 and resp.content:
                raw_bytes = resp.content
        else:
            candidate = Path(cleaned)
            if not candidate.is_absolute():
                candidate = Path.cwd() / candidate
            if candidate.exists() and candidate.is_file():
                raw_bytes = candidate.read_bytes()
    except Exception:
        return None

    if not raw_bytes:
        return None
    try:
        with Image.open(io.BytesIO(raw_bytes)) as img:
            width, height = img.size
            if max(width, height) > max_dimension:
                working = img.convert("RGBA") if img.mode in ("RGBA", "LA", "P") else img.convert("RGB")
                working.thumbnail((max_dimension, max_dimension), Image.Resampling.LANCZOS)
                out = io.BytesIO()
                fmt = "PNG" if working.mode == "RGBA" else "JPEG"
                if fmt == "JPEG":
                    working.save(out, format="JPEG", quality=88, optimize=True)
                else:
                    working.save(out, format="PNG", optimize=True)
                return out.getvalue()
            # Ensure format is supported by python-pptx (convert WebP -> PNG)
            if (img.format or "").upper() not in {"PNG", "JPEG", "JPG", "GIF", "BMP", "TIFF"}:
                working = img.convert("RGBA") if img.mode in ("RGBA", "LA", "P") else img.convert("RGB")
                out = io.BytesIO()
                working.save(out, format="PNG", optimize=True)
                return out.getvalue()
            return raw_bytes
    except Exception:
        return None


def _add_illustration_to_slide(
    slide,
    slide_width: int,
    slide_height: int,
    image_bytes: bytes,
    position: str = "right_panel",
) -> None:
    """Place an illustration image fitted proportionally inside a clean slide zone."""
    try:
        with Image.open(io.BytesIO(image_bytes)) as img:
            img_w, img_h = img.size
    except Exception:
        return
    if img_w <= 0 or img_h <= 0:
        return

    # Define bounding box in fraction of slide width/height
    zones: dict[str, tuple[float, float, float, float]] = {
        "right_panel": (0.545, 0.275, 0.40, 0.62),
        "bottom_right": (0.64, 0.50, 0.30, 0.40),
        "top_right": (0.66, 0.14, 0.28, 0.34),
        "bottom_left": (0.06, 0.50, 0.30, 0.40),
        "center": (0.28, 0.24, 0.44, 0.52),
    }
    fx, fy, fw, fh = zones.get(position, zones["right_panel"])
    box_left = int(slide_width * fx)
    box_top = int(slide_height * fy)
    box_w = int(slide_width * fw)
    box_h = int(slide_height * fh)

    scale = min(box_w / img_w, box_h / img_h)
    target_w = max(1, int(round(img_w * scale)))
    target_h = max(1, int(round(img_h * scale)))
    left = box_left + (box_w - target_w) // 2
    top = box_top + (box_h - target_h) // 2
    slide.shapes.add_picture(io.BytesIO(image_bytes), left, top, width=target_w, height=target_h)


def _add_logo_to_slide(slide, slide_width, slide_height, logo_image_bytes: bytes, position: str, width_inches: float):
    margin = Inches(0.25)
    width = Inches(max(width_inches, 0.1))
    logo = slide.shapes.add_picture(io.BytesIO(logo_image_bytes), 0, 0, width=width)

    if position == "top_left":
        logo.left = margin
        logo.top = margin
    elif position == "bottom_left":
        logo.left = margin
        logo.top = slide_height - logo.height - margin
    elif position == "bottom_right":
        logo.left = slide_width - logo.width - margin
        logo.top = slide_height - logo.height - margin
    elif position == "center":
        logo.left = int((slide_width - logo.width) / 2)
        logo.top = int((slide_height - logo.height) / 2)
    else:
        logo.left = slide_width - logo.width - margin
        logo.top = margin
    return logo


@lru_cache(maxsize=8)
def _optimize_logo_bytes(logo_image_bytes: bytes, max_dimension: int = 800, size_threshold: int = 200_000) -> bytes:
    """Downscale oversized logo images while preserving crisp print quality and alpha."""
    if not logo_image_bytes:
        return logo_image_bytes
    try:
        with Image.open(io.BytesIO(logo_image_bytes)) as img:
            width, height = img.size
            needs_resize = max(width, height) > max_dimension
            if not needs_resize and len(logo_image_bytes) <= size_threshold:
                return logo_image_bytes
            working = img.convert("RGBA") if img.mode in ("RGBA", "LA", "P") else img.convert("RGB")
            if needs_resize:
                working.thumbnail((max_dimension, max_dimension), Image.Resampling.LANCZOS)
            out = io.BytesIO()
            working.save(out, format="PNG", optimize=True)
            optimized = out.getvalue()
            return optimized if len(optimized) < len(logo_image_bytes) else logo_image_bytes
    except Exception:
        return logo_image_bytes


def _add_logo_to_all_slides(
    presentation: Presentation,
    logo_image_bytes: bytes,
    position: str,
    width_inches: float,
) -> None:
    slides = list(presentation.slides)
    if not slides:
        return

    optimized_logo = _optimize_logo_bytes(logo_image_bytes)
    first_slide = slides[0]
    first_logo = _add_logo_to_slide(
        first_slide,
        presentation.slide_width,
        presentation.slide_height,
        optimized_logo,
        position,
        width_inches,
    )
    if len(slides) == 1:
        return

    embed_attr = f"{{{REL_NS}}}embed"
    blip = first_logo._element.find(f".//{qn('a:blip')}")
    first_rid = blip.get(embed_attr) if blip is not None else None
    image_part = first_slide.part.rels[first_rid].target_part if first_rid and first_rid in first_slide.part.rels else None
    if image_part is None:
        for slide in slides[1:]:
            _add_logo_to_slide(
                slide,
                presentation.slide_width,
                presentation.slide_height,
                optimized_logo,
                position,
                width_inches,
            )
        return

    logo_xml_template = deepcopy(first_logo._element)
    for slide in slides[1:]:
        new_rid = slide.part.relate_to(image_part, RT.IMAGE)
        pic_copy = deepcopy(logo_xml_template)
        pic_blip = pic_copy.find(f".//{qn('a:blip')}")
        if pic_blip is not None:
            pic_blip.set(embed_attr, new_rid)
        c_nv_pr = pic_copy.find(f"./{qn('p:nvPicPr')}/{qn('p:cNvPr')}")
        if c_nv_pr is not None:
            c_nv_pr.set("id", str(slide.shapes._next_shape_id))
        slide.shapes._spTree.insert_element_before(pic_copy, "p:extLst")


def _populate_template_cover(slide, deck_title: str) -> None:
    if slide.shapes.title is not None:
        slide.shapes.title.text = deck_title
        _set_text_frame_east_asian_font(slide.shapes.title.text_frame)
        return

    shapes = _template_text_shapes(slide)
    if shapes:
        _replace_shape_text(shapes[0], deck_title)
        for shape in shapes[1:]:
            _replace_shape_text(shape, "")


def _replace_shape_text(
    shape,
    text: str,
    font_size_points: float | None = None,
    font_name: str | None = None,
) -> None:
    paragraph_properties = _first_paragraph_properties(shape)
    run_properties = _first_run_properties(shape)
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    if not text:
        return

    lines = text.splitlines() or [text]
    for line_index, line in enumerate(lines):
        paragraph = tf.paragraphs[0] if line_index == 0 else tf.add_paragraph()
        if paragraph_properties is not None:
            current_ppr = paragraph._p.pPr
            if current_ppr is not None:
                paragraph._p.remove(current_ppr)
            paragraph._p.insert(0, deepcopy(paragraph_properties))
        paragraph.text = line
        if run_properties is None:
            if font_size_points is not None and font_size_points > 0:
                for run in paragraph.runs:
                    run.font.size = Pt(font_size_points)
            if font_name:
                _set_paragraph_font(paragraph, font_name)
            else:
                _set_text_frame_east_asian_font(tf)
            continue

        for run in paragraph.runs:
            current = run._r.rPr
            if current is not None:
                run._r.remove(current)
            run._r.insert(0, deepcopy(run_properties))
            if font_size_points is not None and font_size_points > 0:
                run.font.size = Pt(font_size_points)
            if font_name:
                run.font.name = font_name
            _set_run_east_asian_font(run)


def _first_paragraph_properties(shape):
    if not hasattr(shape, "text_frame"):
        return None

    for paragraph in shape.text_frame.paragraphs:
        if paragraph._p.pPr is not None:
            return deepcopy(paragraph._p.pPr)
    return None


def _first_run_properties(shape):
    if not hasattr(shape, "text_frame"):
        return None

    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if run._r.rPr is not None:
                return deepcopy(run._r.rPr)
    return None


def _first_font_size_points(shape) -> float | None:
    if not hasattr(shape, "text_frame"):
        return None

    for paragraph in shape.text_frame.paragraphs:
        for run in paragraph.runs:
            if run.font.size is not None:
                return round(float(run.font.size.pt), 1)
            if run._r.rPr is not None and run._r.rPr.get("sz"):
                return round(int(run._r.rPr.get("sz")) / 100, 1)
        if paragraph.font.size is not None:
            return round(float(paragraph.font.size.pt), 1)
    return None


def _is_decorative_empty_autoshape(shape) -> bool:
    """Return True for empty non-placeholder AutoShapes (cards, accent bars, dividers)."""
    if getattr(shape, "is_placeholder", False):
        return False
    if getattr(shape, "shape_type", None) != MSO_SHAPE_TYPE.AUTO_SHAPE:
        return False
    return not getattr(shape, "text", "").strip()


def _template_text_shapes(slide) -> list[object]:
    shapes = []
    for shape_index, shape in enumerate(slide.shapes):
        if not hasattr(shape, "text_frame"):
            continue
        if _is_template_label_shape(shape):
            continue
        if _is_decorative_empty_autoshape(shape):
            continue
        shapes.append(shape)

    return shapes


def _is_template_label_shape(shape) -> bool:
    text = getattr(shape, "text", "").strip()
    return text.endswith(":") and len(text) <= 12


def _populate_template_body(
    slide,
    title: str,
    subtitle: str,
    bullets: list[str],
    shape_values: dict[int, str] | None = None,
    font_size_map: dict[int, float] | None = None,
    font_name: str | None = None,
) -> None:
    if slide.shapes.title is not None:
        slide.shapes.title.text = title
        _set_text_frame_east_asian_font(slide.shapes.title.text_frame)

    if shape_values is not None:
        # `shape_values` / `font_size_map` are keyed by the shape's stable
        # `shape_id`, not its positional index, so the mapping survives
        # template edits that reorder/insert/remove shapes.
        mapped_ids = set(shape_values.keys())
        for shape in slide.shapes:
            if not hasattr(shape, "text_frame"):
                continue
            shape_id = int(shape.shape_id)
            if shape_id in shape_values:
                _replace_shape_text(shape, shape_values[shape_id], (font_size_map or {}).get(shape_id), font_name)
            elif shape_id not in mapped_ids and not _is_template_label_shape(shape):
                _replace_shape_text(shape, "")
        return

    text_shapes = _template_text_shapes(slide)
    if slide.shapes.title is not None:
        text_shapes = [shape for shape in text_shapes if shape != slide.shapes.title]

    if not text_shapes:
        return

    if slide.shapes.title is None:
        _replace_shape_text(text_shapes[0], title, font_name=font_name)
        content_shapes = text_shapes[1:]
    else:
        content_shapes = text_shapes

    values = []
    if subtitle:
        values.append(subtitle)
    values.extend(bullets if bullets else ["No content"])

    if not content_shapes:
        return

    if len(values) > len(content_shapes):
        values = values[: len(content_shapes) - 1] + ["\n".join(values[len(content_shapes) - 1 :])]

    empty_count = len(content_shapes) - len(values)
    assigned_values = ([""] * max(empty_count, 0)) + values

    for shape, value in zip(content_shapes, assigned_values):
        _replace_shape_text(shape, value, font_name=font_name)


def _first_text_in_slide(slide) -> str:
    if slide.shapes.title is not None and getattr(slide.shapes.title, "text", "").strip():
        return slide.shapes.title.text.strip()

    for shape_index, shape in enumerate(slide.shapes):
        if hasattr(shape, "text"):
            text = str(shape.text).strip()
            if text:
                return text.splitlines()[0][:80]
    return "(No title)"


def _extract_solid_rgb(fill) -> tuple[int, int, int] | None:
    try:
        if fill is None or fill.type != 1:  # MSO_FILL.SOLID == 1
            return None
        rgb = fill.fore_color.rgb
        if rgb is not None:
            return (rgb[0], rgb[1], rgb[2])
    except Exception:
        return None
    return None


def _extract_line_rgb(line) -> tuple[int, int, int] | None:
    try:
        if line is None or line.fill is None or line.fill.type != 1:
            return None
        rgb = line.color.rgb
        if rgb is not None:
            return (rgb[0], rgb[1], rgb[2])
    except Exception:
        return None
    return None


def _tokenize_for_wrap(text: str) -> list[str]:
    tokens: list[str] = []
    buf = ""
    for ch in text:
        if _is_cjk_character(ch):
            if buf:
                tokens.append(buf)
                buf = ""
            tokens.append(ch)
        elif ch.isspace():
            buf += ch
            tokens.append(buf)
            buf = ""
        else:
            buf += ch
    if buf:
        tokens.append(buf)
    return tokens


def _extract_solid_rgba(shape_or_fill) -> tuple[int, int, int, int] | None:
    fill = getattr(shape_or_fill, "fill", shape_or_fill)
    rgb = _extract_solid_rgb(fill)
    if rgb is None:
        return None
    alpha = 255
    try:
        element = getattr(shape_or_fill, "_element", None)
        if element is not None:
            alpha_el = element.find(f".//{qn('a:solidFill')}/{qn('a:srgbClr')}/{qn('a:alpha')}")
            if alpha_el is not None and alpha_el.get("val"):
                alpha = max(0, min(255, int(round(int(alpha_el.get("val")) / 100000 * 255))))
    except Exception:
        pass
    return (rgb[0], rgb[1], rgb[2], alpha)


def _extract_slide_bg_image(slide) -> Image.Image | None:
    try:
        bg = slide._element.cSld.bg
        if bg is None:
            return None
        blip = bg.find(f".//{qn('a:blip')}")
        if blip is None:
            return None
        rid = blip.get(f"{{{REL_NS}}}embed")
        if rid and rid in slide.part.rels:
            blob = slide.part.rels[rid].target_part.blob
            return Image.open(io.BytesIO(blob)).convert("RGBA")
    except Exception:
        return None
    return None


def _extract_paragraph_style(paragraph, shape_default_pt: float, default_rgb: tuple[int, int, int]):
    bold = False
    pt = shape_default_pt
    color = default_rgb
    try:
        if paragraph.font.bold:
            bold = True
        if paragraph.font.size is not None:
            pt = float(paragraph.font.size.pt)
        if paragraph.font.color is not None and paragraph.font.color.type == 1 and paragraph.font.color.rgb is not None:
            c = paragraph.font.color.rgb
            color = (c[0], c[1], c[2])
        for run in paragraph.runs:
            if run.font.bold:
                bold = True
            elif run._r.rPr is not None and run._r.rPr.get("b") == "1":
                bold = True
            if run.font.size is not None:
                pt = float(run.font.size.pt)
            elif run._r.rPr is not None and run._r.rPr.get("sz"):
                pt = int(run._r.rPr.get("sz")) / 100.0
            if run.font.color is not None and run.font.color.type == 1 and run.font.color.rgb is not None:
                c = run.font.color.rgb
                color = (c[0], c[1], c[2])
            break
    except Exception:
        pass

    align = "left"
    try:
        raw_align = paragraph.alignment
        if raw_align is not None:
            align_name = str(raw_align).upper()
            if "CENTER" in align_name:
                align = "center"
            elif "RIGHT" in align_name:
                align = "right"
    except Exception:
        pass
    return bold, pt, color, align


def _draw_shape_geometry(
    draw,
    shape,
    coords: tuple[int, int, int, int],
    fill,
    outline,
    outline_width: int = 1,
) -> None:
    x1, y1, x2, y2 = coords
    auto_type = None
    try:
        if getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.AUTO_SHAPE:
            auto_type = shape.auto_shape_type
    except Exception:
        auto_type = None

    if auto_type == MSO_AUTO_SHAPE_TYPE.OVAL:
        draw.ellipse((x1, y1, x2, y2), fill=fill, outline=outline, width=outline_width)
        return

    if auto_type == MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE:
        adj = 0.08
        try:
            if len(shape.adjustments) > 0:
                adj = float(shape.adjustments[0])
        except Exception:
            adj = 0.08
        min_side = max(1, min(x2 - x1, y2 - y1))
        radius = max(2, int(round(min_side * max(0.0, min(0.5, adj)))))
        draw.rounded_rectangle((x1, y1, x2, y2), radius=radius, fill=fill, outline=outline, width=outline_width)
        return

    draw.rectangle((x1, y1, x2, y2), fill=fill, outline=outline, width=outline_width)


def _draw_shape_text_paragraphs(
    draw,
    shape,
    box: tuple[int, int, int, int],
    scale_x: float,
    scale_y: float,
    default_rgb: tuple[int, int, int],
) -> None:
    x1, y1, x2, y2 = box
    tf = shape.text_frame
    try:
        ml = int(round((tf.margin_left or 0) * scale_x))
        mr = int(round((tf.margin_right or 0) * scale_x))
        mt = int(round((tf.margin_top or 0) * scale_y))
        mb = int(round((tf.margin_bottom or 0) * scale_y))
    except Exception:
        ml, mr, mt, mb = 4, 4, 4, 4

    inner_x1 = x1 + max(4, ml)
    inner_x2 = x2 - max(4, mr)
    inner_y1 = y1 + max(3, mt)
    inner_y2 = y2 - max(3, mb)
    max_width = max(20, inner_x2 - inner_x1)

    shape_default_pt = _first_font_size_points(shape) or 18.0
    # Convert PowerPoint pt -> px using slide height (7.5in = 540pt standard)
    pt_to_px = (scale_y * 914400.0) / 72.0

    def _measure(segment: str, size: int, bold: bool) -> float:
        latin_font = _thumbnail_font(size, bold=bold)
        cjk_font = _thumbnail_cjk_font(size, bold=bold)
        total = 0.0
        for ch in segment:
            font = cjk_font if _is_cjk_character(ch) else latin_font
            total += draw.textlength(ch, font=font)
        return total

    laid_out: list[tuple[str, int, bool, tuple[int, int, int], str, int, float]] = []
    for paragraph in tf.paragraphs:
        raw_text = paragraph.text or ""
        bold, pt, color, align = _extract_paragraph_style(paragraph, shape_default_pt, default_rgb)
        px_size = max(10, min(64, int(round(pt * pt_to_px))))
        line_h = int(round(px_size * 1.32))
        if not raw_text.strip():
            laid_out.append(("", px_size, bold, color, align, int(round(line_h * 0.6)), 0.0))
            continue

        for sub_line in raw_text.splitlines():
            current = ""
            current_w = 0.0
            for token in _tokenize_for_wrap(sub_line):
                tok_w = _measure(token, px_size, bold)
                if current and current_w + tok_w > max_width:
                    trimmed = current.rstrip()
                    laid_out.append((trimmed, px_size, bold, color, align, line_h, _measure(trimmed, px_size, bold)))
                    current = token.lstrip()
                    current_w = _measure(current, px_size, bold)
                else:
                    current += token
                    current_w += tok_w
            trimmed = current.rstrip()
            if trimmed:
                laid_out.append((trimmed, px_size, bold, color, align, line_h, _measure(trimmed, px_size, bold)))

    if not laid_out:
        return

    total_height = sum(item[5] for item in laid_out)
    available_height = max(1, inner_y2 - inner_y1)
    y = inner_y1
    try:
        v_anchor = str(tf.vertical_anchor or "").upper()
        if "MIDDLE" in v_anchor and total_height < available_height:
            y = inner_y1 + (available_height - total_height) // 2
        elif "BOTTOM" in v_anchor and total_height < available_height:
            y = inner_y2 - total_height
    except Exception:
        pass

    for line_text, px_size, bold, color, align, line_h, line_w in laid_out:
        if y > inner_y2 + 2:
            break
        if line_text:
            if align == "center":
                draw_x = inner_x1 + max(0, int(round((max_width - line_w) / 2)))
            elif align == "right":
                draw_x = inner_x2 - int(round(line_w))
            else:
                draw_x = inner_x1
            _draw_thumbnail_text(
                draw,
                (draw_x, y),
                line_text,
                fill=(color[0], color[1], color[2], 255),
                size=px_size,
                bold=bold,
            )
        y += line_h


def _render_slide_thumbnail(
    slide,
    slide_width: int,
    slide_height: int,
    width: int = 360,
    height: int = 202,
    mark_text_shapes: bool = True,
    draw_text: bool = False,
    highlight_index: int | None = None,
) -> bytes:
    bg_rgb = _extract_solid_rgb(getattr(slide.background, "fill", None)) or (246, 248, 252)
    is_dark_bg = (bg_rgb[0] * 0.299 + bg_rgb[1] * 0.587 + bg_rgb[2] * 0.114) < 128
    default_text_rgb = (240, 244, 248) if is_dark_bg else (28, 37, 51)

    base = Image.new("RGBA", (width, height), (bg_rgb[0], bg_rgb[1], bg_rgb[2], 255))
    bg_img = _extract_slide_bg_image(slide)
    if bg_img is not None:
        resized_bg = bg_img.resize((width, height), Image.Resampling.LANCZOS)
        base = Image.alpha_composite(base, resized_bg)

    draw = ImageDraw.Draw(base)
    scale_x = width / max(slide_width, 1)
    scale_y = height / max(slide_height, 1)

    for shape_index, shape in enumerate(slide.shapes):
        try:
            x1 = int(round(shape.left * scale_x))
            y1 = int(round(shape.top * scale_y))
            x2 = int(round((shape.left + shape.width) * scale_x))
            y2 = int(round((shape.top + shape.height) * scale_y))
        except Exception:
            continue

        if x2 <= x1 + 1 or y2 <= y1 + 1:
            continue

        # Render picture shapes (e.g., logos or template graphics)
        if getattr(shape, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE:
            try:
                pic = Image.open(io.BytesIO(shape.image.blob)).convert("RGBA")
                pic_resized = pic.resize((max(1, x2 - x1), max(1, y2 - y1)), Image.Resampling.LANCZOS)
                base.alpha_composite(pic_resized, (x1, y1))
            except Exception:
                pass
            continue

        shape_fill_rgba = _extract_solid_rgba(shape)
        shape_line = _extract_line_rgb(getattr(shape, "line", None))
        shape_line_rgba = (shape_line[0], shape_line[1], shape_line[2], 255) if shape_line else None
        is_text_target = hasattr(shape, "text_frame") and not _is_decorative_empty_autoshape(shape)
        is_highlighted = highlight_index is not None and shape_index == highlight_index

        if draw_text:
            if shape_fill_rgba is not None or shape_line_rgba is not None:
                if shape_fill_rgba is not None and shape_fill_rgba[3] < 255:
                    overlay = Image.new("RGBA", (width, height), (0, 0, 0, 0))
                    overlay_draw = ImageDraw.Draw(overlay)
                    _draw_shape_geometry(overlay_draw, shape, (x1, y1, x2, y2), shape_fill_rgba, shape_line_rgba, 1)
                    base = Image.alpha_composite(base, overlay)
                    draw = ImageDraw.Draw(base)
                else:
                    _draw_shape_geometry(draw, shape, (x1, y1, x2, y2), shape_fill_rgba, shape_line_rgba, 1)
        else:
            if highlight_index is not None and not is_highlighted:
                fill = shape_fill_rgba or (234, 236, 240, 255)
                outline = shape_line_rgba or (206, 210, 217, 255)
                width_px = 1
            elif not is_text_target:
                fill = shape_fill_rgba
                outline = shape_line_rgba or (186, 198, 214, 255)
                width_px = 1
            else:
                fill = shape_fill_rgba or (233, 240, 249, 255)
                outline = (220, 76, 70, 255) if mark_text_shapes else (shape_line_rgba or (121, 146, 186, 255))
                width_px = 2 if mark_text_shapes else 1

            if is_highlighted:
                fill = (176, 205, 244, 255)
                outline = (55, 116, 220, 255)
                width_px = 3

            if fill is not None or outline is not None:
                _draw_shape_geometry(draw, shape, (x1, y1, x2, y2), fill, outline, width_px)

        if mark_text_shapes and is_text_target and highlight_index is None:
            badge_text = str(shape_index)
            badge_w = max(14, 7 * len(badge_text) + 6)
            badge_h = 14
            draw.rectangle((x1, y1, x1 + badge_w, y1 + badge_h), fill=(220, 76, 70, 255), outline=(220, 76, 70, 255))
            draw.text((x1 + 3, y1 + 1), badge_text, fill=(255, 255, 255, 255))

        if draw_text and hasattr(shape, "text_frame") and getattr(shape, "text", "").strip():
            _draw_shape_text_paragraphs(draw, shape, (x1, y1, x2, y2), scale_x, scale_y, default_text_rgb)

    draw.rectangle((0, 0, width - 1, height - 1), outline=(190, 198, 209, 255), width=1)
    output = io.BytesIO()
    base.convert("RGB").save(output, format="PNG")
    return output.getvalue()


def preview_template_slide_titles(template_pptx_bytes: bytes, max_items: int = 80) -> list[dict[str, object]]:
    """Return lightweight slide indices and titles without rendering PNG thumbnails."""
    presentation = _load_readonly_presentation(template_pptx_bytes)
    items: list[dict[str, object]] = []
    for idx, slide in enumerate(presentation.slides):
        if idx >= max_items:
            break
        items.append({"index": idx, "title": _first_text_in_slide(slide)})
    return items


def preview_template_slides(template_pptx_bytes: bytes, max_items: int = 60) -> list[dict[str, object]]:
    """Return lightweight previews of template slides with generated thumbnails."""
    presentation = _load_readonly_presentation(template_pptx_bytes)
    slide_width = int(presentation.slide_width)
    slide_height = int(presentation.slide_height)

    previews: list[dict[str, object]] = []
    for idx, slide in enumerate(presentation.slides):
        if idx >= max_items:
            break
        previews.append(
            {
                "index": idx,
                "title": _first_text_in_slide(slide),
                "thumbnail": _render_slide_thumbnail(slide, slide_width, slide_height),
            }
        )

    return previews


def preview_template_text_shapes(template_pptx_bytes: bytes, slide_index: int) -> list[dict[str, object]]:
    """Return text-bearing shapes from a template slide for column mapping."""
    presentation = _load_readonly_presentation(template_pptx_bytes)
    if not presentation.slides:
        return []

    safe_index = min(max(slide_index, 0), len(presentation.slides) - 1)
    slide = presentation.slides[safe_index]
    shapes: list[dict[str, object]] = []
    fallback_shapes: list[dict[str, object]] = []

    for index, shape in enumerate(slide.shapes):
        if not hasattr(shape, "text_frame"):
            continue
        text = getattr(shape, "text", "").strip()
        item = {
            "index": index,
            # `shape_id` is the stable identity python-pptx assigns per
            # shape (persists through reordering); used as the mapping
            # key so the column<->shape link stays explicit and does not
            # silently drift if the template's shape order changes.
            "shape_id": int(shape.shape_id),
            "name": getattr(shape, "name", f"Shape {index}"),
            "text": text,
            "is_label": _is_template_label_shape(shape),
            "left": int(getattr(shape, "left", 0)),
            "top": int(getattr(shape, "top", 0)),
            "width": int(getattr(shape, "width", 0)),
            "height": int(getattr(shape, "height", 0)),
            "slide_width": int(presentation.slide_width),
            "slide_height": int(presentation.slide_height),
            "font_size": _first_font_size_points(shape),
        }
        fallback_shapes.append(item)
        if _is_decorative_empty_autoshape(shape):
            continue
        shapes.append(item)

    return shapes if shapes else fallback_shapes


def preview_template_slide_detail(
    template_pptx_bytes: bytes,
    slide_index: int,
    width: int = 640,
    height: int | None = None,
    highlight_index: int | None = None,
) -> bytes:
    """Render one template slide with shape index badges, for side-by-side mapping UI."""
    presentation = _load_readonly_presentation(template_pptx_bytes)
    if not presentation.slides:
        return b""

    slide_width = int(presentation.slide_width)
    slide_height = int(presentation.slide_height)
    safe_index = min(max(slide_index, 0), len(presentation.slides) - 1)
    slide = presentation.slides[safe_index]
    resolved_height = (
        int(height)
        if height is not None
        else max(1, int(round(width * slide_height / max(slide_width, 1))))
    )

    return _render_slide_thumbnail(
        slide,
        slide_width,
        slide_height,
        width=width,
        height=resolved_height,
        mark_text_shapes=True,
        draw_text=False,
        highlight_index=highlight_index,
    )


def preview_template_shape_highlight(
    template_pptx_bytes: bytes,
    slide_index: int,
    shape_index: int,
    width: int = 220,
    height: int = 124,
) -> bytes:
    """Render a slide thumbnail highlighting a single shape, so a specific
    shape's position can be shown right next to its column-mapping control."""
    presentation = _load_readonly_presentation(template_pptx_bytes)
    if not presentation.slides:
        return b""

    slide_width = int(presentation.slide_width)
    slide_height = int(presentation.slide_height)
    safe_slide_index = min(max(slide_index, 0), len(presentation.slides) - 1)
    slide = presentation.slides[safe_slide_index]

    return _render_slide_thumbnail(
        slide,
        slide_width,
        slide_height,
        width=width,
        height=height,
        mark_text_shapes=True,
        draw_text=False,
        highlight_index=shape_index,
    )


def render_pptx_slide_preview(pptx_bytes: bytes, slide_index: int, width: int = 1280) -> bytes:
    """Render one slide on demand using the read-only presentation cache."""
    presentation = _load_readonly_presentation(pptx_bytes)
    if not presentation.slides:
        return b""

    safe_index = min(max(int(slide_index), 0), len(presentation.slides) - 1)
    slide_width = int(presentation.slide_width)
    slide_height = int(presentation.slide_height)
    preview_width = max(160, min(1920, int(width)))
    preview_height = max(1, int(round(preview_width * slide_height / max(slide_width, 1))))
    return _render_slide_thumbnail(
        presentation.slides[safe_index],
        slide_width,
        slide_height,
        width=preview_width,
        height=preview_height,
        mark_text_shapes=False,
        draw_text=True,
    )


def get_pptx_slide_count(pptx_bytes: bytes) -> int:
    """Return slide count quickly via ppt/presentation.xml without full deck parsing."""
    try:
        with zipfile.ZipFile(io.BytesIO(pptx_bytes)) as archive:
            if "ppt/presentation.xml" in archive.namelist():
                root = ET.fromstring(archive.read("ppt/presentation.xml"))
                sld_id_lst = next((el for el in root.iter() if el.tag.endswith("}sldIdLst")), None)
                if sld_id_lst is not None:
                    return sum(1 for el in sld_id_lst if el.tag.endswith("}sldId"))
    except Exception:
        pass
    return len(_load_readonly_presentation(pptx_bytes).slides)


def create_pptx_bytes(df: pd.DataFrame, options: DeckOptions) -> bytes:
    """Generate PowerPoint bytes from dataframe rows."""
    if df.empty:
        raise ValueError("Du lieu rong, khong the tao PowerPoint.")

    if options.template_pptx_bytes:
        presentation = Presentation(io.BytesIO(options.template_pptx_bytes))
        original_slide_count = len(presentation.slides)
    else:
        presentation = Presentation()
        presentation.slide_width = Inches(13.333)
        presentation.slide_height = Inches(7.5)
        blank_layout = presentation.slide_layouts[6]

    theme = _resolve_theme(options.theme_name)

    rows_per_slide = max(1, int(options.template_group_rows_per_slide or 1))
    working_df = df
    if options.max_slides is not None and options.max_slides > 0:
        row_limit = options.max_slides * rows_per_slide
        working_df = df.head(row_limit)

    slide_groups = [working_df.iloc[start : start + rows_per_slide] for start in range(0, len(working_df), rows_per_slide)]
    total_slides = len(slide_groups) + 1

    if options.template_pptx_bytes:
        cover_slide_index = min(max(options.template_cover_layout_index, 0), original_slide_count - 1)
        cover_source = presentation.slides[cover_slide_index]
        cover = _clone_slide_from_template(presentation, cover_source)
        _populate_template_cover(cover, options.deck_title)

        body_slide_index = min(max(options.template_body_layout_index, 0), original_slide_count - 1)
        body_source = presentation.slides[body_slide_index]
        mapped_ids = set(options.template_shape_column_map.keys()) if options.template_shape_column_map else None
        body_prototype = _TemplateSlidePrototype(body_source, mapped_shape_ids=mapped_ids)
    else:
        body_prototype = None
        cover = presentation.slides.add_slide(blank_layout)
        _add_default_cover(cover, options.deck_title, len(working_df), total_slides, theme, options.background_style)

    if options.template_pptx_bytes:
        row_iterable = [(index, group.iloc[0], group) for index, group in enumerate(slide_groups, start=2)]
    else:
        row_iterable = [(index, group.iloc[0], group) for index, group in enumerate(slide_groups, start=2)]

    for index, row, row_group in row_iterable:
        if options.template_pptx_bytes and body_prototype is not None:
            if options.template_shape_column_map:
                if row_group is not None and rows_per_slide > 1:
                    shape_values = _build_group_shape_values(
                        row_group,
                        options.template_shape_column_map,
                        options.template_shape_value_separator,
                    )
                else:
                    shape_values = _build_shape_values(
                        row,
                        options.template_shape_column_map,
                        options.template_shape_value_separator,
                    )
                slide = body_prototype.clone_into(
                    presentation,
                    shape_values=shape_values,
                    font_size_map=options.template_shape_font_size_map,
                    font_name=options.template_text_font_name,
                )
                if options.image_column:
                    img_src = _safe_value(row.get(options.image_column, ""))
                    img_bytes = _load_illustration_bytes(img_src)
                    if img_bytes:
                        _add_illustration_to_slide(
                            slide,
                            int(presentation.slide_width),
                            int(presentation.slide_height),
                            img_bytes,
                            options.image_position,
                        )
                if options.reveal_template_shapes and shape_values and not body_prototype.has_timing:
                    _add_reveal_animations(slide, sorted(shape_values.keys()))
                continue

            title = _safe_value(row.get(options.slide_title_column, "")) or "Untitled"
            subtitle = _safe_value(row.get(options.subtitle_column, "")) if options.subtitle_column else ""
            bullets = _build_bullets(row, options.slide_content_columns)
            slide = body_prototype.clone_into(presentation)
            _populate_template_body(
                slide,
                title,
                subtitle,
                bullets,
                None,
                options.template_shape_font_size_map,
                options.template_text_font_name,
            )
            if options.image_column:
                img_src = _safe_value(row.get(options.image_column, ""))
                img_bytes = _load_illustration_bytes(img_src)
                if img_bytes:
                    _add_illustration_to_slide(
                        slide,
                        int(presentation.slide_width),
                        int(presentation.slide_height),
                        img_bytes,
                        options.image_position,
                    )
            continue

        slide = presentation.slides.add_slide(blank_layout)
        _style_background(slide, theme)
        _add_background_decorations(slide, theme, options.background_style)
        _add_accent_bar(slide, theme)

        if rows_per_slide > 1 and row_group is not None and len(row_group) > 0:
            start_item_num = (index - 2) * rows_per_slide + 1
            end_item_num = start_item_num + len(row_group) - 1
            header_title = f"{options.deck_title}  ·  Mục {start_item_num}–{end_item_num}"
            _add_title(slide, header_title, theme)
            _add_header_divider(slide, theme, top=1.32)
            reveal_groups = _add_grouped_default_rows_layout(
                slide,
                row_group,
                options.slide_title_column,
                options.subtitle_column,
                options.slide_content_columns,
                theme,
                start_row_number=start_item_num,
                top_start=1.56,
            )
            _add_footer(slide, options.deck_title, index, total_slides, theme)
            add_slide_transition(slide, kind="fade", speed="med")
            if reveal_groups:
                add_click_reveal_groups(slide, reveal_groups)
            continue

        title = _safe_value(row.get(options.slide_title_column, "")) or "Untitled"
        subtitle = _safe_value(row.get(options.subtitle_column, "")) if options.subtitle_column else ""
        bullets = _build_bullets(row, options.slide_content_columns)
        labeled_items = _build_labeled_items(row, options.slide_content_columns)
        layout_mode = _choose_layout_mode(bullets, options.layout_mode)

        _add_title(slide, title, theme)
        if subtitle:
            _add_subtitle(slide, subtitle, theme)
        _add_header_divider(slide, theme, top=1.72 if subtitle else 1.38)

        img_bytes = (
            _load_illustration_bytes(_safe_value(row.get(options.image_column, "")))
            if options.image_column
            else None
        )
        content_width = 6.35 if (img_bytes and options.image_position == "right_panel") else 12.03
        top_start = 1.96 if subtitle else 1.66

        if layout_mode == "cards":
            reveal_groups = _add_cards_layout(slide, labeled_items, theme, max_width=content_width, top_start=top_start)
        elif layout_mode == "two_columns":
            reveal_groups = _add_two_columns_layout(
                slide, bullets, theme, max_width=content_width, top_start=top_start, labeled_items=labeled_items
            )
        elif layout_mode == "quote":
            reveal_groups = _add_quote_layout(slide, bullets, theme, max_width=content_width, top_start=top_start)
        else:
            reveal_groups = _add_bullet_layout(
                slide, bullets, theme, max_width=content_width, top_start=top_start, labeled_items=labeled_items
            )

        if img_bytes:
            _add_illustration_to_slide(
                slide,
                int(presentation.slide_width),
                int(presentation.slide_height),
                img_bytes,
                options.image_position,
            )

        _add_footer(slide, options.deck_title, index, total_slides, theme)
        add_slide_transition(slide, kind="fade", speed="med")
        if reveal_groups:
            add_click_reveal_groups(slide, reveal_groups)

    if options.template_pptx_bytes:
        for i in range(original_slide_count - 1, -1, -1):
            _remove_slide_at(presentation, i)

    if options.logo_image_bytes:
        _add_logo_to_all_slides(
            presentation,
            options.logo_image_bytes,
            options.logo_position,
            options.logo_width_inches,
        )

    if options.auto_advance_seconds is not None and options.auto_advance_seconds > 0:
        for slide in presentation.slides:
            _set_slide_auto_advance(slide, options.auto_advance_seconds)

    buffer = io.BytesIO()
    presentation.save(buffer)
    return buffer.getvalue()


def suggest_columns(df: pd.DataFrame) -> tuple[str, list[str], str | None]:
    """Suggest title/content/subtitle columns from common naming patterns."""
    columns = list(df.columns)
    if not columns:
        raise ValueError("Khong tim thay cot du lieu.")

    title_candidates = ["title", "tieu de", "term", "word", "tu vung", "tu"]
    subtitle_candidates = ["subtitle", "phonetic", "reading", "kana", "hanviet"]

    title_col = columns[0]
    for key in title_candidates:
        for c in columns:
            if key in c.lower():
                title_col = c
                break

    subtitle_col = None
    for key in subtitle_candidates:
        for c in columns:
            if key in c.lower() and c != title_col:
                subtitle_col = c
                break

    content_cols = [c for c in columns if c != title_col]
    if subtitle_col in content_cols:
        content_cols.remove(subtitle_col)

    content_cols = content_cols[:4] if len(content_cols) > 4 else content_cols
    return title_col, content_cols, subtitle_col
