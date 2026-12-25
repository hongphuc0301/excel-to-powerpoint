import io
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from openpyxl import Workbook
from pptx import Presentation

from src import cli
from src.generator import preview_template_text_shapes
from src.presets import build_mapping_preset, parse_preset_json, serialize_preset_json
from src.template_library import create_builtin_template_bytes


class PresetTests(unittest.TestCase):
    def test_preset_round_trip_preserves_shape_ids_and_options(self):
        preset = build_mapping_preset(
            template_cover_layout_index=0,
            template_body_layout_index=1,
            template_shape_column_map={12: ["Word", "Kana"], 15: ["Meaning"]},
            template_shape_value_separator=" - ",
            template_shape_font_size_map={12: 28.0},
            template_text_font_name="Yu Gothic",
            template_group_rows_per_slide=2,
            reveal_template_shapes=True,
            auto_advance_seconds=4.5,
            logo_position="bottom_right",
            logo_width_inches=1.2,
            template_name="vocab.pptx",
        )

        raw = serialize_preset_json(preset)
        parsed = parse_preset_json(raw)

        self.assertEqual(parsed["template_shape_column_map"], {12: ["Word", "Kana"], 15: ["Meaning"]})
        self.assertEqual(parsed["template_shape_font_size_map"], {12: 28.0})
        self.assertEqual(parsed["template_shape_value_separator"], " - ")
        self.assertEqual(parsed["template_text_font_name"], "Yu Gothic")
        self.assertEqual(parsed["template_group_rows_per_slide"], 2)
        self.assertTrue(parsed["reveal_template_shapes"])
        self.assertEqual(parsed["auto_advance_seconds"], 4.5)
        self.assertEqual(parsed["logo_position"], "bottom_right")
        self.assertEqual(parsed["logo_width_inches"], 1.2)

    def test_parse_preset_json_rejects_malformed_json(self):
        with self.assertRaises(ValueError):
            parse_preset_json(b"{not-valid-json")

    def test_cli_applies_mapping_preset_end_to_end(self):
        template_bytes = create_builtin_template_bytes("modern_blue")
        shapes = preview_template_text_shapes(template_bytes, 1)
        target_shape_id = int(shapes[0]["shape_id"])

        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp = Path(tmp_dir)
            excel_path = tmp / "input.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.title = "Vocab"
            ws.append(["Word", "Meaning"])
            ws.append(["日本語", "Japanese"])
            ws.append(["学校", "School"])
            wb.save(excel_path)

            tpl_path = tmp / "tpl.pptx"
            tpl_path.write_bytes(template_bytes)

            preset_path = tmp / "preset.json"
            preset = build_mapping_preset(
                template_cover_layout_index=0,
                template_body_layout_index=1,
                template_shape_column_map={target_shape_id: ["Word", "Meaning"]},
                template_shape_value_separator=" | ",
                template_group_rows_per_slide=1,
            )
            preset_path.write_bytes(serialize_preset_json(preset))

            out_path = tmp / "output.pptx"
            argv = [
                "cli.py",
                "--excel",
                str(excel_path),
                "--output",
                str(out_path),
                "--template",
                str(tpl_path),
                "--preset",
                str(preset_path),
            ]
            with patch.object(sys, "argv", argv):
                cli.main()

            self.assertTrue(out_path.exists())
            pres = Presentation(io.BytesIO(out_path.read_bytes()))
            self.assertEqual(len(pres.slides), 3)
            slide_texts = {
                int(shape.shape_id): shape.text_frame.text
                for shape in pres.slides[1].shapes
                if hasattr(shape, "text_frame")
            }
            self.assertEqual(slide_texts.get(target_shape_id), "日本語 | Japanese")


if __name__ == "__main__":
    unittest.main()
