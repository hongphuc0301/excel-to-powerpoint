import io
import unittest

import pandas as pd
from pptx import Presentation
from pptx.oxml.ns import qn

from src.generator import (
    DeckOptions,
    _build_group_shape_values,
    _build_shape_values,
    create_pptx_bytes,
    preview_template_text_shapes,
    suggest_columns,
)
from src.template_library import create_builtin_template_bytes


class GeneratorTests(unittest.TestCase):
    def test_suggest_columns_prefers_title_like_column(self):
        df = pd.DataFrame({"body": ["B"], "title": ["A"], "note": ["C"]})

        title_col, content_cols, subtitle_col = suggest_columns(df)

        self.assertEqual(title_col, "title")
        self.assertIn("body", content_cols)
        self.assertIsNone(subtitle_col)

    def test_create_pptx_bytes_returns_powerpoint_bytes(self):
        df = pd.DataFrame({"title": ["Slide 1"], "body": ["Content"]})
        options = DeckOptions(
            deck_title="Test Deck",
            slide_title_column="title",
            slide_content_columns=["body"],
        )

        result = create_pptx_bytes(df, options)

        self.assertTrue(result.startswith(b"PK"))

    def test_generated_text_sets_east_asian_font_without_changing_latin_font(self):
        df = pd.DataFrame({"title": ["日本語"], "body": ["Vietnamese and English"]})
        options = DeckOptions(
            deck_title="Test Deck",
            slide_title_column="title",
            slide_content_columns=["body"],
        )

        result = create_pptx_bytes(df, options)
        presentation = Presentation(io.BytesIO(result))
        run = next(
            run
            for shape in presentation.slides[1].shapes
            if hasattr(shape, "text_frame")
            for paragraph in shape.text_frame.paragraphs
            for run in paragraph.runs
            if run.text == "日本語"
        )

        self.assertEqual(run.font.name, "Aptos Display")
        self.assertEqual(run._r.rPr.find(qn("a:ea")).get("typeface"), "Yu Gothic")

    def test_build_shape_values_supports_split_column_parts(self):
        row = pd.Series({"1": "A1\nA2\nA3\nA4", "2": "B1, B2, B3, B4"})

        values = _build_shape_values(row, {0: "1.1", 1: "2.2", 2: ["1.4", "2.4"]}, "|")

        self.assertEqual(values[0], "A1")
        self.assertEqual(values[1], "B2")
        self.assertEqual(values[2], "A4|B4")

    def test_build_group_shape_values_supports_row_groups(self):
        rows = pd.DataFrame({"1": ["a", "e"], "2": ["b", "f"], "3": ["c", "g"], "4": ["d", "k"]})

        values = _build_group_shape_values(rows, {0: ["1.1", "2.1", "3.1", "4.1"], 1: ["1.2", "2.2", "3.2", "4.2"]}, ",")

        self.assertEqual(values[0], "a,b,c,d")
        self.assertEqual(values[1], "e,f,g,k")

    def test_max_slides_counts_grouped_template_slides(self):
        template_bytes = create_builtin_template_bytes("modern_blue")
        df = pd.DataFrame({"title": ["A", "B", "C", "D", "E"], "body": ["1", "2", "3", "4", "5"]})
        options = DeckOptions(
            deck_title="Deck",
            slide_title_column="title",
            slide_content_columns=["body"],
            template_pptx_bytes=template_bytes,
            template_group_rows_per_slide=2,
            max_slides=2,
        )

        result = create_pptx_bytes(df, options)

        self.assertEqual(len(Presentation(io.BytesIO(result)).slides), 3)

    def test_preview_template_text_shapes_returns_stable_shape_id(self):
        template_bytes = create_builtin_template_bytes("modern_blue")

        shapes = preview_template_text_shapes(template_bytes, 1)

        self.assertTrue(shapes)
        for shape in shapes:
            self.assertIn("shape_id", shape)
            self.assertIsInstance(shape["shape_id"], int)
        # shape_id must be unique per shape and independent of its index.
        shape_ids = [s["shape_id"] for s in shapes]
        self.assertEqual(len(shape_ids), len(set(shape_ids)))

    def test_create_pptx_bytes_maps_columns_by_shape_id_not_index(self):
        template_bytes = create_builtin_template_bytes("modern_blue")
        shapes = preview_template_text_shapes(template_bytes, 1)
        text_shapes = [s for s in shapes if not s["is_label"]]
        self.assertGreaterEqual(len(text_shapes), 2)

        # Map columns using shape_id keys (mirrors src/app.py's mapping dict).
        first_shape_id = int(text_shapes[0]["shape_id"])
        second_shape_id = int(text_shapes[1]["shape_id"])

        df = pd.DataFrame({"title": ["Deck"], "colA": ["Value A"], "colB": ["Value B"]})
        options = DeckOptions(
            deck_title="Deck",
            slide_title_column="title",
            slide_content_columns=["colA", "colB"],
            template_pptx_bytes=template_bytes,
            template_body_layout_index=1,
            template_shape_column_map={first_shape_id: "colA", second_shape_id: "colB"},
        )

        result = create_pptx_bytes(df, options)

        presentation = Presentation(io.BytesIO(result))
        body_slide = presentation.slides[1]
        found_values = {
            int(shape.shape_id): shape.text_frame.text
            for shape in body_slide.shapes
            if hasattr(shape, "text_frame")
        }
        self.assertEqual(found_values.get(first_shape_id), "Value A")
        self.assertEqual(found_values.get(second_shape_id), "Value B")


if __name__ == "__main__":
    unittest.main()
