from __future__ import annotations

import argparse
import zipfile
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path

try:
    from src import data_loader as _data_loader
    from src.generator import (
        DeckOptions,
        available_background_styles,
        available_layout_modes,
        available_theme_names,
        create_pptx_bytes,
        suggest_columns,
    )
    from src.presets import parse_preset_json
    from src.template_library import create_builtin_template_bytes
except ImportError:
    import data_loader as _data_loader
    from generator import (
        DeckOptions,
        available_background_styles,
        available_layout_modes,
        available_theme_names,
        create_pptx_bytes,
        suggest_columns,
    )
    from presets import parse_preset_json
    from template_library import create_builtin_template_bytes


read_excel_bytes = _data_loader.read_excel_bytes
read_csv_bytes = _data_loader.read_csv_bytes
read_google_sheet = _data_loader.read_google_sheet
read_excel_all_sheets = getattr(_data_loader, "read_excel_all_sheets", None)


if read_excel_all_sheets is None:
    def read_excel_all_sheets(file_bytes: bytes) -> dict[str, object]:
        result: dict[str, object] = {}
        for sheet in _data_loader.list_excel_sheets(file_bytes):
            df = read_excel_bytes(file_bytes, sheet_name=sheet)
            if not df.empty:
                result[sheet] = df
        return result


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate PPTX from Excel, CSV, or Google Sheets.")
    source_group = parser.add_mutually_exclusive_group(required=True)
    source_group.add_argument("--excel", help="Input Excel (.xlsx) or CSV file path")
    source_group.add_argument("--google-sheet", help="Public Google Sheets URL or Sheet ID")

    parser.add_argument("--output", required=True, help="Output PPTX path or ZIP path when --all-sheets")
    parser.add_argument("--sheet", default=None, help="Excel sheet name")
    parser.add_argument("--deck-title", default="Generated Deck", help="Deck title")
    parser.add_argument("--title-col", default=None, help="Column used as slide title")
    parser.add_argument(
        "--content-cols",
        nargs="*",
        default=None,
        help="Columns used as bullet points. If omitted, tool auto-selects.",
    )
    parser.add_argument("--subtitle-col", default=None, help="Optional subtitle column")
    parser.add_argument("--theme", default=None, choices=available_theme_names(), help="Theme preset")
    parser.add_argument("--layout-mode", default=None, choices=available_layout_modes(), help="Slide layout mode")
    parser.add_argument("--background-style", default=None, choices=available_background_styles(), help="Background style")
    parser.add_argument("--template", default=None, help="Path to template PPTX file")
    parser.add_argument("--builtin-template", default="modern_blue", help="Builtin template key, or none")
    parser.add_argument("--preset", default=None, help="Path to mapping preset JSON exported from the web UI")
    parser.add_argument("--template-cover-layout-index", type=int, default=None, help="Cover template slide index")
    parser.add_argument("--template-body-layout-index", type=int, default=None, help="Body template slide index")
    parser.add_argument("--rows-per-slide", type=int, default=None, help="Rows grouped per template slide")
    parser.add_argument("--logo", default=None, help="Optional logo image path")
    parser.add_argument(
        "--logo-position",
        default=None,
        choices=["top_right", "top_left", "bottom_right", "bottom_left", "center"],
        help="Logo position on slides",
    )
    parser.add_argument("--logo-width", type=float, default=None, help="Logo width in inches")
    parser.add_argument("--auto-advance", type=float, default=None, help="Auto-advance seconds per slide")
    parser.add_argument("--max-slides", type=int, default=0, help="Max data slides (0 = all)")
    parser.add_argument(
        "--all-sheets",
        action="store_true",
        help="Export all non-empty sheets to a ZIP (one PPTX per sheet).",
    )
    return parser.parse_args()


def _resolve_template_bytes(template_arg: str | None, builtin_template: str | None = "modern_blue") -> bytes | None:
    if template_arg:
        p = Path(template_arg)
        if not p.exists():
            raise FileNotFoundError(f"Template PPTX không tồn tại: {p}")
        return p.read_bytes()
    if builtin_template and builtin_template != "none":
        return create_builtin_template_bytes(builtin_template)
    return None


def _load_preset(preset_arg: str | None) -> dict[str, object]:
    if not preset_arg:
        return {}
    preset_path = Path(preset_arg)
    if not preset_path.exists():
        raise FileNotFoundError(f"Preset JSON không tồn tại: {preset_path}")
    return parse_preset_json(preset_path.read_bytes())


def _filter_shape_map(
    shape_map: dict[int, list[str]] | None,
    columns: list[str],
    rows_per_slide: int,
) -> dict[int, list[str]] | None:
    if not shape_map:
        return None
    valid = set(columns)
    filtered: dict[int, list[str]] = {}
    for shape_id, cols in shape_map.items():
        kept = []
        for col in cols:
            if col in valid:
                kept.append(col)
                continue
            base, dot, idx = col.rpartition(".")
            if dot and base in valid and idx.isdigit() and (rows_per_slide <= 1 or 1 <= int(idx) <= rows_per_slide):
                kept.append(col)
        if kept:
            filtered[shape_id] = kept
    return filtered or None


def _build_options_for_df(
    df,
    args: argparse.Namespace,
    preset: dict[str, object],
    template_bytes: bytes | None,
    logo_bytes: bytes | None,
    deck_title: str,
    use_explicit_cols: bool = True,
) -> DeckOptions:
    auto_title, auto_content, auto_subtitle = suggest_columns(df)
    title_col = (args.title_col if use_explicit_cols and args.title_col else auto_title)
    content_cols = (args.content_cols if use_explicit_cols and args.content_cols else auto_content)
    subtitle_col = (args.subtitle_col if use_explicit_cols and args.subtitle_col else auto_subtitle)

    rows_per_slide = (
        args.rows_per_slide
        if args.rows_per_slide is not None
        else int(preset.get("template_group_rows_per_slide", 1) or 1)
    )
    raw_shape_map = preset.get("template_shape_column_map")
    filtered_shape_map = _filter_shape_map(raw_shape_map, list(df.columns), rows_per_slide) if isinstance(raw_shape_map, dict) else None

    if not content_cols and not filtered_shape_map:
        raise ValueError("Không tìm thấy cột nội dung. Vui lòng truyền --content-cols hoặc --preset.")

    return DeckOptions(
        deck_title=deck_title,
        slide_title_column=title_col,
        slide_content_columns=content_cols,
        subtitle_column=subtitle_col,
        theme_name=args.theme or str(preset.get("theme_name") or "Ocean"),
        layout_mode=args.layout_mode or str(preset.get("layout_mode") or "auto"),
        background_style=args.background_style or str(preset.get("background_style") or "soft_shapes"),
        template_pptx_bytes=template_bytes,
        template_cover_layout_index=(
            args.template_cover_layout_index
            if args.template_cover_layout_index is not None
            else int(preset.get("template_cover_layout_index", 0))
        ),
        template_body_layout_index=(
            args.template_body_layout_index
            if args.template_body_layout_index is not None
            else int(preset.get("template_body_layout_index", 1))
        ),
        template_shape_column_map=filtered_shape_map,
        template_shape_value_separator=str(preset.get("template_shape_value_separator", "\n")),
        template_shape_font_size_map=(preset.get("template_shape_font_size_map") if filtered_shape_map else None),
        template_text_font_name=(preset.get("template_text_font_name") if preset else "Arial"),
        template_group_rows_per_slide=rows_per_slide,
        reveal_template_shapes=bool(preset.get("reveal_template_shapes", False)),
        auto_advance_seconds=(
            args.auto_advance
            if args.auto_advance is not None
            else preset.get("auto_advance_seconds")
        ),
        logo_image_bytes=logo_bytes,
        logo_position=args.logo_position or str(preset.get("logo_position") or "top_right"),
        logo_width_inches=(
            args.logo_width
            if args.logo_width is not None
            else float(preset.get("logo_width_inches") or 1.0)
        ),
        max_slides=(None if args.max_slides <= 0 else args.max_slides),
    )


def _batch_export_zip(
    file_bytes: bytes,
    output_path: Path,
    args: argparse.Namespace,
    preset: dict[str, object],
    template_bytes: bytes | None,
    logo_bytes: bytes | None,
) -> None:
    sheet_map = read_excel_all_sheets(file_bytes)
    if not sheet_map:
        raise ValueError("Không có sheet nào có dữ liệu để export.")

    def _build_sheet(item: tuple[str, object]) -> tuple[str, bytes] | None:
        sheet_name, sheet_df = item
        try:
            options = _build_options_for_df(
                sheet_df,
                args,
                preset,
                template_bytes,
                logo_bytes,
                deck_title=f"{args.deck_title} - {sheet_name}",
                use_explicit_cols=False,
            )
        except ValueError:
            return None
        return sheet_name, create_pptx_bytes(sheet_df, options)

    items = list(sheet_map.items())
    max_workers = min(4, max(1, len(items)))
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        results = list(executor.map(_build_sheet, items))

    with zipfile.ZipFile(output_path, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for entry in results:
            if entry is None:
                continue
            sheet_name, pptx_bytes = entry
            safe_name = sheet_name.replace("/", "_").replace("\\", "_")
            zf.writestr(f"{safe_name}.pptx", pptx_bytes)


def main() -> None:
    args = parse_args()
    preset = _load_preset(args.preset)
    template_bytes = _resolve_template_bytes(args.template, args.builtin_template)
    logo_bytes = Path(args.logo).read_bytes() if args.logo and Path(args.logo).exists() else None
    output_path = Path(args.output)

    if args.google_sheet:
        if args.all_sheets:
            raise ValueError("--all-sheets chỉ hỗ trợ với file Excel (.xlsx).")
        df = read_google_sheet(args.google_sheet)
        options = _build_options_for_df(df, args, preset, template_bytes, logo_bytes, args.deck_title)
        output_path.write_bytes(create_pptx_bytes(df, options))
        print(f"Đã tạo PPTX: {output_path}")
        return

    excel_path = Path(args.excel)
    if not excel_path.exists():
        raise FileNotFoundError(f"Input file không tồn tại: {excel_path}")

    file_bytes = excel_path.read_bytes()

    if args.all_sheets:
        _batch_export_zip(file_bytes, output_path, args, preset, template_bytes, logo_bytes)
        print(f"Đã tạo ZIP: {output_path}")
        return

    if excel_path.suffix.lower() == ".csv":
        df = read_csv_bytes(file_bytes)
    else:
        df = read_excel_bytes(file_bytes, sheet_name=args.sheet)

    options = _build_options_for_df(df, args, preset, template_bytes, logo_bytes, args.deck_title)
    output_path.write_bytes(create_pptx_bytes(df, options))
    print(f"Đã tạo PPTX: {output_path}")


if __name__ == "__main__":
    main()
