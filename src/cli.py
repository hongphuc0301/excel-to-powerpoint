from __future__ import annotations

import argparse
import io
import zipfile
from pathlib import Path

try:
    from src import data_loader as _data_loader
    from src.generator import (
        available_background_styles,
        DeckOptions,
        available_layout_modes,
        available_theme_names,
        create_pptx_bytes,
        suggest_columns,
    )
    from src.template_library import create_builtin_template_bytes
except ImportError:
    import data_loader as _data_loader
    from generator import (
        available_background_styles,
        DeckOptions,
        available_layout_modes,
        available_theme_names,
        create_pptx_bytes,
        suggest_columns,
    )
    from template_library import create_builtin_template_bytes


read_excel_bytes = _data_loader.read_excel_bytes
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
    parser = argparse.ArgumentParser(description="Generate PPTX from Excel.")
    parser.add_argument("--excel", required=True, help="Input Excel file path")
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
    parser.add_argument("--theme", default="Ocean", choices=available_theme_names(), help="Theme preset")
    parser.add_argument(
        "--layout-mode",
        default="auto",
        choices=available_layout_modes(),
        help="Slide layout mode",
    )
    parser.add_argument(
        "--background-style",
        default="soft_shapes",
        choices=available_background_styles(),
        help="Background style for slides",
    )
    parser.add_argument("--template", default=None, help="Path to template PPTX file")
    parser.add_argument("--builtin-template", default="modern_blue", help="Builtin template key, or none")
    parser.add_argument("--template-cover-layout-index", type=int, default=0, help="Cover template slide index")
    parser.add_argument("--template-body-layout-index", type=int, default=1, help="Body template slide index")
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
        return p.read_bytes() if p.exists() else None
    if builtin_template and builtin_template != "none":
        return create_builtin_template_bytes(builtin_template)
    return None


def _batch_export_zip(file_bytes: bytes, output_path: Path, args: argparse.Namespace) -> None:
    sheet_map = read_excel_all_sheets(file_bytes)
    if not sheet_map:
        raise ValueError("Khong co sheet nao co du lieu de export")

    template_bytes = _resolve_template_bytes(args.template, args.builtin_template)

    with zipfile.ZipFile(output_path, mode="w", compression=zipfile.ZIP_DEFLATED) as zf:
        for sheet_name, sheet_df in sheet_map.items():
            auto_title, auto_content, auto_subtitle = suggest_columns(sheet_df)
            if not auto_content:
                continue

            options = DeckOptions(
                deck_title=f"{args.deck_title} - {sheet_name}",
                slide_title_column=auto_title,
                slide_content_columns=auto_content,
                subtitle_column=auto_subtitle,
                theme_name=args.theme,
                layout_mode=args.layout_mode,
                background_style=args.background_style,
                template_pptx_bytes=template_bytes,
                template_cover_layout_index=args.template_cover_layout_index,
                template_body_layout_index=args.template_body_layout_index,
                max_slides=(None if args.max_slides <= 0 else args.max_slides),
            )
            pptx_bytes = create_pptx_bytes(sheet_df, options)
            safe_name = sheet_name.replace("/", "_").replace("\\", "_")
            zf.writestr(f"{safe_name}.pptx", pptx_bytes)


def main() -> None:
    args = parse_args()

    excel_path = Path(args.excel)
    if not excel_path.exists():
        raise FileNotFoundError(f"Input Excel khong ton tai: {excel_path}")

    file_bytes = excel_path.read_bytes()

    output_path = Path(args.output)

    if args.all_sheets:
        _batch_export_zip(file_bytes, output_path, args)
        print(f"Da tao ZIP: {output_path}")
        return

    df = read_excel_bytes(file_bytes, sheet_name=args.sheet)

    auto_title, auto_content, auto_subtitle = suggest_columns(df)

    title_col = args.title_col or auto_title
    content_cols = args.content_cols if args.content_cols else auto_content
    subtitle_col = args.subtitle_col if args.subtitle_col else auto_subtitle

    if not content_cols:
        raise ValueError("Khong tim thay content columns. Vui long truyen --content-cols")

    options = DeckOptions(
        deck_title=args.deck_title,
        slide_title_column=title_col,
        slide_content_columns=content_cols,
        subtitle_column=subtitle_col,
        theme_name=args.theme,
        layout_mode=args.layout_mode,
        background_style=args.background_style,
        template_pptx_bytes=_resolve_template_bytes(args.template, args.builtin_template),
        template_cover_layout_index=args.template_cover_layout_index,
        template_body_layout_index=args.template_body_layout_index,
        max_slides=(None if args.max_slides <= 0 else args.max_slides),
    )

    pptx_bytes = create_pptx_bytes(df, options)
    output_path.write_bytes(pptx_bytes)

    print(f"Da tao PPTX: {output_path}")


if __name__ == "__main__":
    main()
