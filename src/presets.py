from __future__ import annotations

import json
from typing import Any

PRESET_VERSION = 1


def build_mapping_preset(
    *,
    template_cover_layout_index: int = 0,
    template_body_layout_index: int = 1,
    template_shape_column_map: dict[int, list[str]] | None = None,
    template_shape_value_separator: str = "\n",
    template_shape_font_size_map: dict[int, float] | None = None,
    template_text_font_name: str | None = None,
    template_group_rows_per_slide: int = 1,
    reveal_template_shapes: bool = False,
    theme_name: str | None = None,
    layout_mode: str | None = None,
    background_style: str | None = None,
    auto_advance_seconds: float | None = None,
    logo_position: str | None = None,
    logo_width_inches: float | None = None,
    template_name: str | None = None,
) -> dict[str, Any]:
    """Create a portable JSON-serializable mapping preset dictionary."""
    shape_map_json = {
        str(int(shape_id)): [str(col) for col in cols if str(col).strip()]
        for shape_id, cols in (template_shape_column_map or {}).items()
        if cols
    }
    font_size_json = {
        str(int(shape_id)): float(size)
        for shape_id, size in (template_shape_font_size_map or {}).items()
        if size is not None and float(size) > 0
    }

    preset: dict[str, Any] = {
        "version": PRESET_VERSION,
        "template_name": template_name or "",
        "template_cover_layout_index": int(template_cover_layout_index),
        "template_body_layout_index": int(template_body_layout_index),
        "template_shape_column_map": shape_map_json,
        "template_shape_value_separator": str(template_shape_value_separator),
        "template_shape_font_size_map": font_size_json,
        "template_text_font_name": template_text_font_name,
        "template_group_rows_per_slide": max(1, int(template_group_rows_per_slide or 1)),
        "reveal_template_shapes": bool(reveal_template_shapes),
    }
    if theme_name:
        preset["theme_name"] = str(theme_name)
    if layout_mode:
        preset["layout_mode"] = str(layout_mode)
    if background_style:
        preset["background_style"] = str(background_style)
    if auto_advance_seconds is not None and float(auto_advance_seconds) > 0:
        preset["auto_advance_seconds"] = float(auto_advance_seconds)
    if logo_position:
        preset["logo_position"] = str(logo_position)
    if logo_width_inches is not None and float(logo_width_inches) > 0:
        preset["logo_width_inches"] = float(logo_width_inches)
    return preset


def serialize_preset_json(preset: dict[str, Any]) -> bytes:
    """Serialize preset dictionary to pretty UTF-8 JSON bytes."""
    return json.dumps(preset, ensure_ascii=False, indent=2).encode("utf-8")


def parse_preset_json(raw: bytes | str) -> dict[str, Any]:
    """Parse and validate a preset JSON payload into typed Python structures."""
    try:
        text = raw.decode("utf-8-sig") if isinstance(raw, bytes) else str(raw)
        data = json.loads(text)
    except Exception as ex:
        raise ValueError(f"File preset JSON không hợp lệ: {ex}") from ex

    if not isinstance(data, dict):
        raise ValueError("File preset phải là một JSON object.")

    raw_shape_map = data.get("template_shape_column_map") or {}
    if not isinstance(raw_shape_map, dict):
        raise ValueError("Trường 'template_shape_column_map' trong preset không hợp lệ.")

    shape_map: dict[int, list[str]] = {}
    for key, value in raw_shape_map.items():
        try:
            shape_id = int(key)
        except (TypeError, ValueError) as ex:
            raise ValueError(f"Shape ID không hợp lệ trong preset: {key}") from ex
        if isinstance(value, str):
            cols = [value] if value.strip() else []
        elif isinstance(value, list):
            cols = [str(item) for item in value if str(item).strip()]
        else:
            continue
        if cols:
            shape_map[shape_id] = cols

    raw_font_sizes = data.get("template_shape_font_size_map") or {}
    font_size_map: dict[int, float] = {}
    if isinstance(raw_font_sizes, dict):
        for key, value in raw_font_sizes.items():
            try:
                shape_id = int(key)
                size = float(value)
            except (TypeError, ValueError):
                continue
            if size > 0:
                font_size_map[shape_id] = size

    auto_advance_raw = data.get("auto_advance_seconds")
    auto_advance = float(auto_advance_raw) if auto_advance_raw is not None and float(auto_advance_raw) > 0 else None

    logo_width_raw = data.get("logo_width_inches")
    logo_width = float(logo_width_raw) if logo_width_raw is not None and float(logo_width_raw) > 0 else None

    text_font = data.get("template_text_font_name")
    text_font_name = str(text_font) if text_font else None

    return {
        "version": int(data.get("version", PRESET_VERSION)),
        "template_name": str(data.get("template_name") or ""),
        "template_cover_layout_index": max(0, int(data.get("template_cover_layout_index", 0))),
        "template_body_layout_index": max(0, int(data.get("template_body_layout_index", 1))),
        "template_shape_column_map": shape_map,
        "template_shape_value_separator": str(data.get("template_shape_value_separator", "\n")),
        "template_shape_font_size_map": font_size_map,
        "template_text_font_name": text_font_name,
        "template_group_rows_per_slide": max(1, min(20, int(data.get("template_group_rows_per_slide", 1)))),
        "reveal_template_shapes": bool(data.get("reveal_template_shapes", False)),
        "theme_name": str(data["theme_name"]) if data.get("theme_name") else None,
        "layout_mode": str(data["layout_mode"]) if data.get("layout_mode") else None,
        "background_style": str(data["background_style"]) if data.get("background_style") else None,
        "auto_advance_seconds": auto_advance,
        "logo_position": str(data["logo_position"]) if data.get("logo_position") else None,
        "logo_width_inches": logo_width,
    }
