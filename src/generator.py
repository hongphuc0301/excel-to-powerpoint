from __future__ import annotations

import io
from copy import deepcopy
from dataclasses import dataclass
from datetime import datetime
from functools import lru_cache
from pathlib import Path
from typing import Iterable

import pandas as pd
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_AUTO_SHAPE_TYPE
from pptx.oxml.ns import qn
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt


REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
EAST_ASIAN_FONT = "Yu Gothic"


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
def _thumbnail_font(size: int = 14):
    font_paths = (
        "C:\\Windows\\Fonts\\arial.ttf",
        "C:\\Windows\\Fonts\\calibri.ttf",
        "C:\\Windows\\Fonts\\segoeui.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf",
        "C:\\Windows\\Fonts\\YuGothR.ttc",
        "C:\\Windows\\Fonts\\msgothic.ttc",
    )
    for font_path in font_paths:
        if Path(font_path).is_file():
            return ImageFont.truetype(font_path, size=size)
    return ImageFont.load_default()


@lru_cache(maxsize=None)
def _thumbnail_cjk_font(size: int = 14):
    for font_path in ("C:\\Windows\\Fonts\\YuGothR.ttc", "C:\\Windows\\Fonts\\msgothic.ttc"):
        if Path(font_path).is_file():
            return ImageFont.truetype(font_path, size=size)
    return _thumbnail_font(size)


def _is_cjk_character(character: str) -> bool:
    codepoint = ord(character)
    return (
        0x3000 <= codepoint <= 0x30FF
        or 0x3400 <= codepoint <= 0x4DBF
        or 0x4E00 <= codepoint <= 0x9FFF
        or 0xAC00 <= codepoint <= 0xD7AF
    )


def _draw_thumbnail_text(draw, position: tuple[int, int], text: str, fill: tuple[int, int, int], size: int = 14) -> None:
    x, y = position
    latin_font = _thumbnail_font(size)
    cjk_font = _thumbnail_cjk_font(size)
    for character in text:
        font = cjk_font if _is_cjk_character(character) else latin_font
        draw.text((x, y), character, fill=fill, font=font)
        x += int(draw.textlength(character, font=font))


@dataclass(frozen=True)
class DeckTheme:
    name: str
    background_rgb: tuple[int, int, int]
    title_rgb: tuple[int, int, int]
    body_rgb: tuple[int, int, int]
    accent_rgb: tuple[int, int, int]
    title_font: str
    body_font: str


THEMES: dict[str, DeckTheme] = {
    "Ocean": DeckTheme(
        name="Ocean",
        background_rgb=(245, 248, 252),
        title_rgb=(12, 43, 84),
        body_rgb=(33, 41, 52),
        accent_rgb=(24, 119, 242),
        title_font="Aptos Display",
        body_font="Aptos",
    ),
    "Forest": DeckTheme(
        name="Forest",
        background_rgb=(244, 248, 242),
        title_rgb=(25, 68, 43),
        body_rgb=(37, 48, 40),
        accent_rgb=(61, 145, 64),
        title_font="Aptos Display",
        body_font="Calibri",
    ),
    "Sunset": DeckTheme(
        name="Sunset",
        background_rgb=(255, 247, 239),
        title_rgb=(109, 43, 24),
        body_rgb=(61, 40, 33),
        accent_rgb=(226, 110, 51),
        title_font="Aptos Display",
        body_font="Calibri",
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
    return ["auto", "bullets", "two_columns", "quote"]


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


def _add_background_decorations(slide, theme: DeckTheme, background_style: str) -> None:
    if background_style == "solid":
        return

    if background_style == "diagonal_band":
        band = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.PARALLELOGRAM,
            Inches(9.6),
            Inches(-0.2),
            Inches(4.3),
            Inches(8.0),
        )
        band.fill.solid()
        band.fill.fore_color.rgb = _rgb(theme.accent_rgb)
        band.fill.transparency = 0.87
        band.line.fill.background()

        side = slide.shapes.add_shape(
            MSO_AUTO_SHAPE_TYPE.RECTANGLE,
            Inches(12.85),
            Inches(0),
            Inches(0.5),
            Inches(7.5),
        )
        side.fill.solid()
        side.fill.fore_color.rgb = _rgb(theme.accent_rgb)
        side.fill.transparency = 0.7
        side.line.fill.background()
        return

    top_right = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.OVAL,
        Inches(10.8),
        Inches(-1.3),
        Inches(3.5),
        Inches(3.5),
    )
    top_right.fill.solid()
    top_right.fill.fore_color.rgb = _rgb(theme.accent_rgb)
    top_right.fill.transparency = 0.88
    top_right.line.fill.background()

    bottom_left = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.OVAL,
        Inches(-1.0),
        Inches(5.8),
        Inches(3.2),
        Inches(3.2),
    )
    bottom_left.fill.solid()
    bottom_left.fill.fore_color.rgb = _rgb(theme.accent_rgb)
    bottom_left.fill.transparency = 0.9
    bottom_left.line.fill.background()

    mid_wave = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.ROUNDED_RECTANGLE,
        Inches(7.8),
        Inches(5.9),
        Inches(4.6),
        Inches(1.2),
    )
    mid_wave.fill.solid()
    mid_wave.fill.fore_color.rgb = _rgb(theme.accent_rgb)
    mid_wave.fill.transparency = 0.93
    mid_wave.line.fill.background()


def _add_accent_bar(slide, theme: DeckTheme) -> None:
    bar = slide.shapes.add_shape(
        MSO_AUTO_SHAPE_TYPE.RECTANGLE,
        Inches(0),
        Inches(0),
        Inches(13.33),
        Inches(0.15),
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = _rgb(theme.accent_rgb)
    bar.line.fill.background()


def _add_title(slide, title: str, theme: DeckTheme) -> None:
    title_box = slide.shapes.add_textbox(Inches(0.6), Inches(0.4), Inches(12.1), Inches(0.9))
    tf = title_box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = title
    _set_paragraph_font(p, theme.title_font)
    p.font.bold = True
    p.font.size = Pt(36)
    p.font.color.rgb = _rgb(theme.title_rgb)


def _add_subtitle(slide, subtitle: str, theme: DeckTheme) -> None:
    if not subtitle:
        return
    subtitle_box = slide.shapes.add_textbox(Inches(0.65), Inches(1.3), Inches(11.8), Inches(0.6))
    tf = subtitle_box.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = subtitle
    _set_paragraph_font(p, theme.body_font)
    p.font.bold = True
    p.font.size = Pt(20)
    p.font.color.rgb = _rgb(theme.body_rgb)


def _add_footer(slide, deck_title: str, index: int, total: int, theme: DeckTheme) -> None:
    footer = slide.shapes.add_textbox(Inches(0.6), Inches(6.9), Inches(12.0), Inches(0.3))
    tf = footer.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = f"{deck_title}    |    {index}/{total}"
    _set_paragraph_font(p, theme.body_font)
    p.font.size = Pt(10)
    p.font.color.rgb = _rgb(theme.body_rgb)


def _choose_layout_mode(bullets: list[str], requested: str) -> str:
    if requested in {"bullets", "two_columns", "quote"}:
        return requested

    if not bullets:
        return "bullets"

    long_items = [b for b in bullets if len(b) > 120]
    if len(long_items) >= 1 and len(bullets) <= 2:
        return "quote"

    if len(bullets) >= 4:
        return "two_columns"

    return "bullets"


def _add_bullet_layout(slide, bullets: list[str], theme: DeckTheme) -> None:
    body = slide.shapes.add_textbox(Inches(0.8), Inches(2.0), Inches(11.9), Inches(4.6))
    tf = body.text_frame
    tf.clear()

    if not bullets:
        bullets = ["No content"]

    for i, bullet in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.text = bullet
        p.level = 0
        _set_paragraph_font(p, theme.body_font)
        p.font.size = Pt(20)
        p.font.color.rgb = _rgb(theme.body_rgb)


def _add_two_columns_layout(slide, bullets: list[str], theme: DeckTheme) -> None:
    if not bullets:
        bullets = ["No content"]

    midpoint = (len(bullets) + 1) // 2
    left_items = bullets[:midpoint]
    right_items = bullets[midpoint:]

    left = slide.shapes.add_textbox(Inches(0.8), Inches(2.0), Inches(5.8), Inches(4.6))
    right = slide.shapes.add_textbox(Inches(6.7), Inches(2.0), Inches(5.8), Inches(4.6))

    for idx, items in enumerate([left_items, right_items]):
        tf = left.text_frame if idx == 0 else right.text_frame
        tf.clear()
        if not items:
            items = ["-"]
        for i, bullet in enumerate(items):
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            p.text = bullet
            p.level = 0
            _set_paragraph_font(p, theme.body_font)
            p.font.size = Pt(18)
            p.font.color.rgb = _rgb(theme.body_rgb)


def _add_quote_layout(slide, bullets: list[str], theme: DeckTheme) -> None:
    if not bullets:
        bullets = ["No content"]

    quote = max(bullets, key=len)
    rest = [b for b in bullets if b != quote]

    quote_box = slide.shapes.add_textbox(Inches(1.1), Inches(2.1), Inches(11.0), Inches(2.3))
    quote_tf = quote_box.text_frame
    quote_tf.clear()
    p = quote_tf.paragraphs[0]
    p.text = f'"{quote}"'
    _set_paragraph_font(p, theme.title_font)
    p.font.size = Pt(30)
    p.font.bold = True
    p.font.color.rgb = _rgb(theme.title_rgb)

    if rest:
        details = slide.shapes.add_textbox(Inches(1.1), Inches(4.8), Inches(10.8), Inches(1.6))
        details_tf = details.text_frame
        details_tf.clear()
        for i, item in enumerate(rest[:3]):
            rp = details_tf.paragraphs[0] if i == 0 else details_tf.add_paragraph()
            rp.text = item
            _set_paragraph_font(rp, theme.body_font)
            rp.font.size = Pt(16)
            rp.font.color.rgb = _rgb(theme.body_rgb)


def _clone_slide_from_template(presentation: Presentation, source_slide):
    """Clone a template slide within the same presentation to preserve design."""
    target = presentation.slides.add_slide(source_slide.slide_layout)

    for shape in list(target.shapes):
        target.shapes._spTree.remove(shape.element)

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

    rel_id_map: dict[str, str] = {}
    for rel in source_slide.part.rels.values():
        if "notesSlide" in rel.reltype or "slideLayout" in rel.reltype:
            continue

        target_ref = rel.target_ref if rel.is_external else rel.target_part
        new_rid = _add_rel_safe(target.part.rels, rel.reltype, target_ref, rel.is_external)
        if new_rid:
            rel_id_map[rel.rId] = new_rid

    def _remap_rel_ids_in_element(element) -> None:
        rel_keys = {
            f"{{{REL_NS}}}id",
            f"{{{REL_NS}}}embed",
            f"{{{REL_NS}}}link",
        }
        for node in element.iter():
            for key in rel_keys:
                old_rid = node.attrib.get(key)
                if old_rid and old_rid in rel_id_map:
                    node.attrib[key] = rel_id_map[old_rid]

    source_bg = source_slide._element.cSld.bg
    target_bg = target._element.cSld.bg
    if source_bg is not None:
        bg_copy = deepcopy(source_bg)
        _remap_rel_ids_in_element(bg_copy)
        if target_bg is not None:
            target._element.cSld.remove(target_bg)
        target._element.cSld.insert(0, bg_copy)

    for shape in source_slide.shapes:
        shape_copy = deepcopy(shape.element)
        _remap_rel_ids_in_element(shape_copy)
        target.shapes._spTree.insert_element_before(shape_copy, "p:extLst")

    for child in source_slide._element:
        if child.tag.endswith("}timing"):
            target._element.append(deepcopy(child))

    return target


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
    for child in list(slide_element):
        if child.tag.endswith("}transition"):
            slide_element.remove(child)

    transition = OxmlElement("p:transition")
    transition.set("advClick", "0")
    transition.set("advTm", str(int(seconds * 1000)))
    transition.append(OxmlElement("p:fade"))
    timing = next((child for child in slide_element if child.tag.endswith("}timing")), None)
    if timing is not None:
        slide_element.insert(list(slide_element).index(timing), transition)
    else:
        slide_element.append(transition)


def _slide_has_timing(slide) -> bool:
    return any(child.tag.endswith("}timing") for child in slide._element)


def _add_reveal_animations(slide, shape_ids_to_reveal: list[int]) -> None:
    """Add click-to-reveal animations for the given shapes.

    `shape_ids_to_reveal` holds `shape.shape_id` values (stable identity),
    not positional indices, matching the keys used by `shape_values`.
    """
    slide_element = slide._element
    for child in list(slide_element):
        if child.tag.endswith("}timing"):
            slide_element.remove(child)

    wanted_ids = set(shape_ids_to_reveal)
    shape_ids: list[str] = []
    for shape in slide.shapes:
        if int(shape.shape_id) in wanted_ids and hasattr(shape, "text_frame"):
            shape_ids.append(str(shape.shape_id))

    if not shape_ids:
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

    for shape_id in shape_ids:
        click_par = OxmlElement("p:par")
        click_ctn = _ctn(fill="hold")
        st_cond_lst = OxmlElement("p:stCondLst")
        cond = OxmlElement("p:cond")
        cond.set("delay", "indefinite")
        st_cond_lst.append(cond)
        click_children = OxmlElement("p:childTnLst")

        effect_par = OxmlElement("p:par")
        effect_ctn = _ctn(
            fill="hold",
            presetID="10",
            presetClass="entr",
            presetSubtype="0",
            nodeType="clickEffect",
            grpId="0",
        )
        effect_st_cond_lst = OxmlElement("p:stCondLst")
        effect_cond = OxmlElement("p:cond")
        effect_cond.set("delay", "0")
        effect_st_cond_lst.append(effect_cond)
        effect_children = OxmlElement("p:childTnLst")

        effect = OxmlElement("p:animEffect")
        effect.set("transition", "in")
        effect.set("filter", "fade")
        behavior = OxmlElement("p:cBhvr")
        behavior.append(_ctn(dur="500", fill="hold"))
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

        click_children.append(effect_par)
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
    for shape_id in shape_ids:
        build = OxmlElement("p:bldP")
        build.set("spid", shape_id)
        build.set("grpId", "0")
        build_list.append(build)
    timing.append(build_list)
    slide_element.append(timing)


def _add_logo_to_slide(slide, slide_width, slide_height, logo_image_bytes: bytes, position: str, width_inches: float) -> None:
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
    run_properties = _first_run_properties(shape)
    tf = shape.text_frame
    tf.clear()
    if not text:
        return

    paragraph = tf.paragraphs[0]
    paragraph.text = text
    if run_properties is None:
        if font_size_points is not None and font_size_points > 0:
            for run in paragraph.runs:
                run.font.size = Pt(font_size_points)
        if font_name:
            _set_paragraph_font(paragraph, font_name)
        else:
            _set_text_frame_east_asian_font(tf)
        return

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


def _template_text_shapes(slide) -> list[object]:
    shapes = []
    for shape_index, shape in enumerate(slide.shapes):
        if not hasattr(shape, "text_frame"):
            continue
        if _is_template_label_shape(shape):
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
    image = Image.new("RGB", (width, height), (246, 248, 252))
    draw = ImageDraw.Draw(image)

    # Draw a subtle border around the slide thumbnail.
    draw.rectangle((0, 0, width - 1, height - 1), outline=(190, 198, 209), width=1)

    for shape_index, shape in enumerate(slide.shapes):
        try:
            x1 = int((shape.left / slide_width) * width)
            y1 = int((shape.top / slide_height) * height)
            x2 = int(((shape.left + shape.width) / slide_width) * width)
            y2 = int(((shape.top + shape.height) / slide_height) * height)
        except Exception:
            continue

        if x2 <= x1 + 1 or y2 <= y1 + 1:
            continue

        is_highlighted = highlight_index is not None and shape_index == highlight_index

        if highlight_index is not None and not is_highlighted:
            fill = (234, 236, 240)
            outline = (206, 210, 217)
            width_px = 1
        else:
            fill = (216, 228, 245)
            outline = (121, 146, 186)
            width_px = 1
            if getattr(shape, "is_placeholder", False):
                fill = (233, 240, 249)
                outline = (88, 115, 157)
            if mark_text_shapes and hasattr(shape, "text_frame"):
                outline = (220, 76, 70)
                width_px = 2

        if is_highlighted:
            fill = (176, 205, 244)
            outline = (55, 116, 220)
            width_px = 3

        draw.rectangle((x1, y1, x2, y2), fill=fill, outline=outline, width=width_px)
        if mark_text_shapes and hasattr(shape, "text_frame") and highlight_index is None:
            badge_text = str(shape_index)
            badge_w = max(14, 7 * len(badge_text) + 6)
            badge_h = 14
            draw.rectangle((x1, y1, x1 + badge_w, y1 + badge_h), fill=(220, 76, 70), outline=(220, 76, 70))
            draw.text((x1 + 3, y1 + 1), badge_text, fill=(255, 255, 255))
        if draw_text and hasattr(shape, "text"):
            text = str(shape.text).strip()
            if text:
                preview_text = text.replace("\n", " ")[:120]
                _draw_thumbnail_text(draw, (x1 + 4, y1 + 4), preview_text, fill=(33, 41, 52))

    output = io.BytesIO()
    image.save(output, format="PNG")
    return output.getvalue()


def preview_template_slides(template_pptx_bytes: bytes, max_items: int = 60) -> list[dict[str, object]]:
    """Return lightweight previews of template slides with generated thumbnails."""
    presentation = Presentation(io.BytesIO(template_pptx_bytes))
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
    presentation = Presentation(io.BytesIO(template_pptx_bytes))
    if not presentation.slides:
        return []

    safe_index = min(max(slide_index, 0), len(presentation.slides) - 1)
    slide = presentation.slides[safe_index]
    shapes: list[dict[str, object]] = []

    for index, shape in enumerate(slide.shapes):
        if not hasattr(shape, "text_frame"):
            continue
        text = getattr(shape, "text", "").strip()
        shapes.append(
            {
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
        )

    return shapes


def preview_template_slide_detail(
    template_pptx_bytes: bytes,
    slide_index: int,
    width: int = 640,
    height: int = 360,
    highlight_index: int | None = None,
) -> bytes:
    """Render one template slide with shape index badges, for side-by-side mapping UI."""
    presentation = Presentation(io.BytesIO(template_pptx_bytes))
    if not presentation.slides:
        return b""

    slide_width = int(presentation.slide_width)
    slide_height = int(presentation.slide_height)
    safe_index = min(max(slide_index, 0), len(presentation.slides) - 1)
    slide = presentation.slides[safe_index]

    return _render_slide_thumbnail(
        slide,
        slide_width,
        slide_height,
        width=width,
        height=height,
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
    presentation = Presentation(io.BytesIO(template_pptx_bytes))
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


def render_pptx_slide_previews(pptx_bytes: bytes, max_items: int = 120) -> list[bytes]:
    """Return lightweight generated slide previews for in-app slideshow."""
    presentation = Presentation(io.BytesIO(pptx_bytes))
    slide_width = int(presentation.slide_width)
    slide_height = int(presentation.slide_height)

    previews: list[bytes] = []
    for idx, slide in enumerate(presentation.slides):
        if idx >= max_items:
            break
        previews.append(
            _render_slide_thumbnail(
                slide,
                slide_width,
                slide_height,
                width=960,
                height=540,
                mark_text_shapes=False,
                draw_text=True,
            )
        )
    return previews


def create_pptx_bytes(df: pd.DataFrame, options: DeckOptions) -> bytes:
    """Generate PowerPoint bytes from dataframe rows."""
    if df.empty:
        raise ValueError("Du lieu rong, khong the tao PowerPoint.")

    if options.template_pptx_bytes:
        presentation = Presentation(io.BytesIO(options.template_pptx_bytes))
        original_slide_count = len(presentation.slides)
    else:
        presentation = Presentation()
        blank_layout = presentation.slide_layouts[6]

    theme = _resolve_theme(options.theme_name)

    rows_per_slide = max(1, int(options.template_group_rows_per_slide or 1)) if options.template_pptx_bytes else 1
    working_df = df
    if options.max_slides is not None and options.max_slides > 0:
        row_limit = options.max_slides * rows_per_slide
        working_df = df.head(row_limit)

    slide_groups = [working_df.iloc[start : start + rows_per_slide] for start in range(0, len(working_df), rows_per_slide)]
    total_slides = len(slide_groups) + 1 if options.template_pptx_bytes else len(working_df) + 1

    if options.template_pptx_bytes:
        cover_slide_index = min(max(options.template_cover_layout_index, 0), original_slide_count - 1)
        cover_source = presentation.slides[cover_slide_index]
        cover = _clone_slide_from_template(presentation, cover_source)
        _populate_template_cover(cover, options.deck_title)
    else:
        cover = presentation.slides.add_slide(blank_layout)
        _style_background(cover, theme)
        _add_background_decorations(cover, theme, options.background_style)
        _add_accent_bar(cover, theme)
        _add_title(cover, options.deck_title, theme)
        _add_subtitle(cover, f"Auto generated on {datetime.now().strftime('%Y-%m-%d %H:%M')}", theme)
        cover_msg = cover.shapes.add_textbox(Inches(0.8), Inches(2.5), Inches(11.8), Inches(2.5))
        cover_tf = cover_msg.text_frame
        cover_tf.clear()
        cp = cover_tf.paragraphs[0]
        cp.text = "Data-driven slides generated automatically"
        _set_paragraph_font(cp, theme.body_font)
        cp.font.size = Pt(28)
        cp.font.color.rgb = _rgb(theme.body_rgb)
        _add_footer(cover, options.deck_title, 1, total_slides, theme)

    if options.template_pptx_bytes:
        row_iterable = [(index, group.iloc[0], group) for index, group in enumerate(slide_groups, start=2)]
    else:
        row_iterable = [(index, row, None) for index, (_, row) in enumerate(working_df.iterrows(), start=2)]

    for index, row, row_group in row_iterable:
        title = _safe_value(row.get(options.slide_title_column, ""))
        if not title:
            title = "Untitled"

        subtitle = ""
        if options.subtitle_column:
            subtitle = _safe_value(row.get(options.subtitle_column, ""))

        bullets = _build_bullets(row, options.slide_content_columns)
        layout_mode = _choose_layout_mode(bullets, options.layout_mode)

        if options.template_pptx_bytes:
            body_slide_index = min(max(options.template_body_layout_index, 0), original_slide_count - 1)
            body_source = presentation.slides[body_slide_index]
            shape_values = None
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

            slide = _clone_slide_from_template(presentation, body_source)
            _populate_template_body(
                slide,
                title,
                subtitle,
                bullets,
                shape_values,
                options.template_shape_font_size_map,
                options.template_text_font_name,
            )
            if options.reveal_template_shapes and shape_values and not _slide_has_timing(slide):
                _add_reveal_animations(slide, sorted(shape_values.keys()))
            continue

        slide = presentation.slides.add_slide(blank_layout)
        _style_background(slide, theme)
        _add_background_decorations(slide, theme, options.background_style)
        _add_accent_bar(slide, theme)
        _add_title(slide, title, theme)

        if layout_mode == "two_columns":
            _add_two_columns_layout(slide, bullets, theme)
        elif layout_mode == "quote":
            _add_quote_layout(slide, bullets, theme)
        else:
            _add_bullet_layout(slide, bullets, theme)

        _add_footer(slide, options.deck_title, index, total_slides, theme)

    if options.template_pptx_bytes:
        for i in range(original_slide_count - 1, -1, -1):
            _remove_slide_at(presentation, i)

    if options.logo_image_bytes:
        for slide in presentation.slides:
            _add_logo_to_slide(
                slide,
                presentation.slide_width,
                presentation.slide_height,
                options.logo_image_bytes,
                options.logo_position,
                options.logo_width_inches,
            )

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
