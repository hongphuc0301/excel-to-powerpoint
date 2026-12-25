import io
import unittest

import pandas as pd
from PIL import Image
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.oxml.ns import qn
from pptx.util import Inches

from src.generator import (
    DeckOptions,
    _build_group_shape_values,
    _build_shape_values,
    _optimize_logo_bytes,
    create_pptx_bytes,
    get_pptx_slide_count,
    preview_template_slide_detail,
    preview_template_slide_titles,
    preview_template_text_shapes,
    render_pptx_slide_preview,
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

    def test_slide_preview_renders_only_requested_slide_without_deck_cap(self):
        df = pd.DataFrame({"title": [f"Slide {i}" for i in range(125)], "body": ["Content"] * 125})
        options = DeckOptions(
            deck_title="Large Deck",
            slide_title_column="title",
            slide_content_columns=["body"],
        )
        pptx_bytes = create_pptx_bytes(df, options)

        self.assertEqual(get_pptx_slide_count(pptx_bytes), 126)
        preview = render_pptx_slide_preview(pptx_bytes, 125)
        self.assertTrue(preview.startswith(bytes.fromhex("89504e470d0a1a0a")))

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

    def test_create_pptx_without_template_renders_subtitle_on_body_slide(self):
        df = pd.DataFrame({"title": ["Word"], "sub": ["Reading"], "body": ["Meaning"]})
        options = DeckOptions(
            deck_title="Deck",
            slide_title_column="title",
            slide_content_columns=["body"],
            subtitle_column="sub",
        )

        result = create_pptx_bytes(df, options)
        presentation = Presentation(io.BytesIO(result))
        texts = [
            shape.text_frame.text
            for shape in presentation.slides[1].shapes
            if hasattr(shape, "text_frame")
        ]

        self.assertIn("Reading", texts)

    def test_replace_shape_text_preserves_multiline_paragraphs_and_alignment(self):
        template = Presentation()
        template.slide_width = Inches(10)
        template.slide_height = Inches(7.5)
        slide = template.slides.add_slide(template.slide_layouts[6])
        box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(8), Inches(3))
        p = box.text_frame.paragraphs[0]
        p.alignment = PP_ALIGN.CENTER
        p.text = "Placeholder"
        target_shape_id = int(box.shape_id)

        tpl_buf = io.BytesIO()
        template.save(tpl_buf)
        template_bytes = tpl_buf.getvalue()

        df = pd.DataFrame({"title": ["T"], "col1": ["Line 1"], "col2": ["Line 2"]})
        options = DeckOptions(
            deck_title="Deck",
            slide_title_column="title",
            slide_content_columns=["col1", "col2"],
            template_pptx_bytes=template_bytes,
            template_cover_layout_index=0,
            template_body_layout_index=0,
            template_shape_column_map={target_shape_id: ["col1", "col2"]},
            template_shape_value_separator="\n",
        )

        result = create_pptx_bytes(df, options)
        out_pres = Presentation(io.BytesIO(result))
        out_shape = next(s for s in out_pres.slides[1].shapes if int(s.shape_id) == target_shape_id)

        self.assertEqual(len(out_shape.text_frame.paragraphs), 2)
        self.assertEqual(out_shape.text_frame.paragraphs[0].text, "Line 1")
        self.assertEqual(out_shape.text_frame.paragraphs[1].text, "Line 2")
        self.assertEqual(out_shape.text_frame.paragraphs[0].alignment, PP_ALIGN.CENTER)
        self.assertEqual(out_shape.text_frame.paragraphs[1].alignment, PP_ALIGN.CENTER)

    def test_preview_template_slide_detail_preserves_four_by_three_aspect_ratio(self):
        template = Presentation()
        template.slide_width = Inches(10)
        template.slide_height = Inches(7.5)
        template.slides.add_slide(template.slide_layouts[6])
        tpl_buf = io.BytesIO()
        template.save(tpl_buf)

        png_bytes = preview_template_slide_detail(tpl_buf.getvalue(), 0, width=640)
        img = Image.open(io.BytesIO(png_bytes))

        self.assertEqual(img.size, (640, 480))

    def test_preview_template_slide_titles_returns_indices_and_titles(self):
        template_bytes = create_builtin_template_bytes("modern_blue")

        titles = preview_template_slide_titles(template_bytes)

        self.assertEqual(len(titles), 2)
        self.assertEqual(titles[0]["index"], 0)
        self.assertEqual(titles[1]["index"], 1)
        self.assertTrue(str(titles[0]["title"]).strip())

    def test_logo_reused_across_all_slides_with_valid_image_parts(self):
        img_buf = io.BytesIO()
        Image.new("RGB", (64, 32), (24, 119, 242)).save(img_buf, format="PNG")
        logo_bytes = img_buf.getvalue()

        df = pd.DataFrame({"title": ["S1", "S2", "S3"], "body": ["B1", "B2", "B3"]})
        options = DeckOptions(
            deck_title="Logo Deck",
            slide_title_column="title",
            slide_content_columns=["body"],
            logo_image_bytes=logo_bytes,
            logo_position="top_right",
            logo_width_inches=1.0,
        )

        pptx_bytes = create_pptx_bytes(df, options)
        presentation = Presentation(io.BytesIO(pptx_bytes))

        self.assertEqual(len(presentation.slides), 4)
        for slide in presentation.slides:
            pics = [shape for shape in slide.shapes if shape.shape_type == 13]
            self.assertEqual(len(pics), 1)
            self.assertEqual(pics[0].image.blob, logo_bytes)
            shape_ids = [int(shape.shape_id) for shape in slide.shapes]
            self.assertEqual(len(shape_ids), len(set(shape_ids)))

    def test_optimize_logo_bytes_downscales_oversized_images(self):
        big_buf = io.BytesIO()
        img = Image.new("RGBA", (2000, 1200), (30, 120, 220, 200))
        img.save(big_buf, format="PNG")
        raw_bytes = big_buf.getvalue()

        optimized = _optimize_logo_bytes(raw_bytes, max_dimension=800, size_threshold=1)
        with Image.open(io.BytesIO(optimized)) as out_img:
            self.assertLessEqual(max(out_img.size), 800)
            self.assertEqual(out_img.mode, "RGBA")

    def test_teaching_templates_include_and_preserve_transitions_and_click_reveal_animations(self):
        teaching_keys = [
            "jp_sakura_flashcard",
            "jp_kanji_study",
            "en_flashcard_quiz",
            "vocab_grid_6",
            "classroom_quiz_4",
        ]
        for key in teaching_keys:
            tpl_bytes = create_builtin_template_bytes(key)
            self.assertIsNotNone(tpl_bytes)
            tpl_pres = Presentation(io.BytesIO(tpl_bytes))
            self.assertEqual(len(tpl_pres.slides), 2)
            body_el = tpl_pres.slides[1]._element
            self.assertTrue(any(child.tag.endswith("}transition") for child in body_el), f"{key} missing transition")
            self.assertTrue(any(child.tag.endswith("}timing") for child in body_el), f"{key} missing timing")
            self.assertIn("style.visibility", body_el.xml)

            shapes = preview_template_text_shapes(tpl_bytes, 1)
            self.assertTrue(len(shapes) >= 4, f"{key} expected at least 4 mappable text shapes")

        # Verify cloning preserves both transition and timing onto generated slides
        sakura_bytes = create_builtin_template_bytes("jp_sakura_flashcard")
        sakura_shapes = preview_template_text_shapes(sakura_bytes, 1)
        df = pd.DataFrame({"Word": ["郵便局", "学校"], "Meaning": ["Bưu điện", "Trường học"]})
        out_bytes = create_pptx_bytes(
            df,
            DeckOptions(
                deck_title="JP Lesson",
                slide_title_column="Word",
                slide_content_columns=["Meaning"],
                template_pptx_bytes=sakura_bytes,
                template_cover_layout_index=0,
                template_body_layout_index=1,
                template_shape_column_map={int(sakura_shapes[0]["shape_id"]): ["Word"]},
            ),
        )
        out_pres = Presentation(io.BytesIO(out_bytes))
        self.assertEqual(len(out_pres.slides), 3)
        for slide in list(out_pres.slides)[1:]:
            self.assertTrue(any(child.tag.endswith("}transition") for child in slide._element))
            self.assertTrue(any(child.tag.endswith("}timing") for child in slide._element))

    def test_image_column_embeds_illustration_on_picture_card_template(self):
        import tempfile
        from pathlib import Path

        with tempfile.TemporaryDirectory() as tmp:
            img_path = Path(tmp) / "apple.png"
            Image.new("RGB", (400, 300), (220, 48, 48)).save(img_path, format="PNG")

            tpl_bytes = create_builtin_template_bytes("vocab_picture_card")
            shapes = preview_template_text_shapes(tpl_bytes, 1)
            df = pd.DataFrame({"Word": ["りんご / Apple"], "Meaning": ["Quả táo"], "Image": [str(img_path)]})
            out_bytes = create_pptx_bytes(
                df,
                DeckOptions(
                    deck_title="Picture Vocab",
                    slide_title_column="Word",
                    slide_content_columns=["Meaning"],
                    template_pptx_bytes=tpl_bytes,
                    template_cover_layout_index=0,
                    template_body_layout_index=1,
                    template_shape_column_map={int(shapes[0]["shape_id"]): ["Word"]},
                    image_column="Image",
                    image_position="right_panel",
                ),
            )
            pres = Presentation(io.BytesIO(out_bytes))
            body_pics = [shape for shape in pres.slides[1].shapes if shape.shape_type == 13]
            self.assertEqual(len(body_pics), 1)

    def test_default_mode_uses_widescreen_cards_with_transitions_and_animations(self):
        df = pd.DataFrame(
            {
                "Word": ["郵便局"],
                "Reading": ["ゆうびんきょく"],
                "Meaning": ["Bưu điện"],
                "Example": ["郵便局で手紙を出します。"],
            }
        )
        options = DeckOptions(
            deck_title="Default Widescreen Deck",
            slide_title_column="Word",
            subtitle_column="Reading",
            slide_content_columns=["Meaning", "Example"],
            theme_name="Sakura",
            layout_mode="auto",
        )

        pptx_bytes = create_pptx_bytes(df, options)
        pres = Presentation(io.BytesIO(pptx_bytes))

        # 16:9 widescreen ratio
        ratio = pres.slide_width / pres.slide_height
        self.assertAlmostEqual(ratio, 13.333 / 7.5, places=2)
        self.assertEqual(len(pres.slides), 2)

        cover_el = pres.slides[0]._element
        body_el = pres.slides[1]._element
        self.assertTrue(any(child.tag.endswith("}transition") for child in cover_el))
        self.assertTrue(any(child.tag.endswith("}transition") for child in body_el))
        self.assertTrue(any(child.tag.endswith("}timing") for child in body_el))
        self.assertIn("style.visibility", body_el.xml)

    def test_default_mode_groups_multiple_rows_per_slide_with_animations(self):
        df = pd.DataFrame(
            {
                "Word": [f"Từ {i}" for i in range(1, 10)],
                "Reading": [f"đọc {i}" for i in range(1, 10)],
                "Meaning": [f"Nghĩa {i}" for i in range(1, 10)],
            }
        )
        options = DeckOptions(
            deck_title="Ôn tập nhanh",
            slide_title_column="Word",
            subtitle_column="Reading",
            slide_content_columns=["Meaning"],
            theme_name="Ocean",
            template_group_rows_per_slide=4,
        )

        pptx_bytes = create_pptx_bytes(df, options)
        pres = Presentation(io.BytesIO(pptx_bytes))

        # 9 rows / 4 per slide = 3 content slides + 1 cover = 4 slides
        self.assertEqual(len(pres.slides), 4)
        body_text = "\n".join(
            shape.text_frame.text
            for shape in pres.slides[1].shapes
            if hasattr(shape, "text_frame")
        )
        self.assertIn("Từ 1", body_text)
        self.assertIn("Từ 4", body_text)
        self.assertNotIn("Từ 5", body_text)
        self.assertTrue(any(child.tag.endswith("}timing") for child in pres.slides[1]._element))


if __name__ == "__main__":
    unittest.main()
