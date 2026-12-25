import io
import unittest
import zipfile

from fastapi.testclient import TestClient
from openpyxl import Workbook
from pptx import Presentation

from src.api import app


class FastAPIBackendTests(unittest.TestCase):
    def setUp(self) -> None:
        self.client = TestClient(app)

    def _sample_excel_bytes(self) -> bytes:
        wb = Workbook()
        ws1 = wb.active
        ws1.title = "Lesson1"
        ws1.append(["Word", "Reading", "Meaning"])
        ws1.append(["日本語", "にほんご", "Japanese"])
        ws1.append(["学校", "がっこう", "School"])

        ws2 = wb.create_sheet("Lesson2")
        ws2.append(["Word", "Meaning"])
        ws2.append(["先生", "Teacher"])

        buf = io.BytesIO()
        wb.save(buf)
        return buf.getvalue()

    def test_health_and_meta_endpoints(self):
        health = self.client.get("/api/health")
        self.assertEqual(health.status_code, 200)
        self.assertEqual(health.json()["status"], "ok")

        meta = self.client.get("/api/meta")
        self.assertEqual(meta.status_code, 200)
        body = meta.json()
        self.assertIn("Ocean", body["themes"])
        self.assertTrue(len(body["builtin_templates"]) >= 1)

    def test_upload_excel_switch_sheet_inspect_and_generate_deck_flow(self):
        # 1. Upload Excel
        upload_res = self.client.post(
            "/api/data/upload",
            files={
                "file": (
                    "vocab.xlsx",
                    self._sample_excel_bytes(),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            },
        )
        self.assertEqual(upload_res.status_code, 200)
        ds = upload_res.json()
        self.assertEqual(ds["sheets"], ["Lesson1", "Lesson2"])
        self.assertEqual(ds["row_count"], 2)

        # 2. Switch sheet
        sheet_res = self.client.get(f"/api/data/{ds['data_id']}/sheet", params={"name": "Lesson2"})
        self.assertEqual(sheet_res.status_code, 200)
        self.assertEqual(sheet_res.json()["current_sheet"], "Lesson2")
        self.assertEqual(sheet_res.json()["row_count"], 1)

        # 3. Select built-in template and inspect body slide shapes
        tpl_res = self.client.post(
            "/api/templates/select",
            json={"source": "builtin", "key_or_name": "modern_blue"},
        )
        self.assertEqual(tpl_res.status_code, 200)
        tpl = tpl_res.json()
        self.assertTrue(tpl["template_id"])

        inspect_res = self.client.get(f"/api/templates/{tpl['template_id']}/slides/1/inspect")
        self.assertEqual(inspect_res.status_code, 200)
        inspect_body = inspect_res.json()
        self.assertTrue(len(inspect_body["shapes"]) >= 2)
        first_shape_id = str(inspect_body["shapes"][0]["shape_id"])

        # 4. Generate PPTX deck
        gen_res = self.client.post(
            "/api/deck/generate",
            json={
                "data_id": ds["data_id"],
                "sheet_name": "Lesson1",
                "template_id": tpl["template_id"],
                "deck_title": "API Test Deck",
                "title_col": "Word",
                "content_cols": ["Meaning"],
                "cover_index": 0,
                "body_index": 1,
                "shape_column_map": {first_shape_id: ["Word", "Meaning"]},
                "shape_value_separator": " - ",
                "use_default_logo": False,
            },
        )
        self.assertEqual(gen_res.status_code, 200)
        gen = gen_res.json()
        self.assertEqual(gen["slide_count"], 3)

        # 5. Download PPTX and verify slide text
        dl_res = self.client.get(
            f"/api/deck/{gen['deck_id']}/download",
            params={"filename": "bai_hoc.pptx"},
        )
        self.assertEqual(dl_res.status_code, 200)
        pres = Presentation(io.BytesIO(dl_res.content))
        self.assertEqual(len(pres.slides), 3)
        texts = {
            str(shape.shape_id): shape.text_frame.text
            for shape in pres.slides[1].shapes
            if hasattr(shape, "text_frame")
        }
        self.assertEqual(texts.get(first_shape_id), "日本語 - Japanese")

        # 6. Render on-demand preview PNG
        prev_res = self.client.get(f"/api/deck/{gen['deck_id']}/slides/1/preview")
        self.assertEqual(prev_res.status_code, 200)
        self.assertTrue(prev_res.content.startswith(bytes.fromhex("89504e470d0a1a0a")))

        # 7. Batch export ZIP across all sheets
        zip_res = self.client.post(
            "/api/deck/batch-zip",
            json={
                "data_id": ds["data_id"],
                "template_id": tpl["template_id"],
                "deck_title": "Batch Deck",
                "title_col": "Word",
                "content_cols": ["Meaning"],
                "cover_index": 0,
                "body_index": 1,
                "shape_column_map": {first_shape_id: ["Word", "Meaning"]},
                "use_default_logo": False,
            },
        )
        self.assertEqual(zip_res.status_code, 200)
        with zipfile.ZipFile(io.BytesIO(zip_res.content)) as zf:
            self.assertEqual(sorted(zf.namelist()), ["Lesson1.pptx", "Lesson2.pptx"])

    def test_preset_export_and_parse_endpoints(self):
        export_res = self.client.post(
            "/api/presets/export",
            json={
                "template_name": "demo.pptx",
                "template_cover_layout_index": 0,
                "template_body_layout_index": 1,
                "template_shape_column_map": {"10": ["Word"]},
                "template_shape_font_size_map": {"10": 24},
                "template_group_rows_per_slide": 2,
            },
        )
        self.assertEqual(export_res.status_code, 200)

        parse_res = self.client.post(
            "/api/presets/parse",
            files={"file": ("preset_demo.json", export_res.content, "application/json")},
        )
        self.assertEqual(parse_res.status_code, 200)
        body = parse_res.json()
        self.assertEqual(body["template_shape_column_map"], {"10": ["Word"]})
        self.assertEqual(body["template_shape_font_size_map"], {"10": 24.0})
        self.assertEqual(body["template_group_rows_per_slide"], 2)

    def test_builtin_template_thumbnail_returns_png(self):
        res = self.client.get("/api/templates/builtin/vocab_picture_card/thumbnail", params={"slide": 1, "w": 360})
        self.assertEqual(res.status_code, 200)
        self.assertEqual(res.headers.get("content-type"), "image/png")
        self.assertTrue(res.content.startswith(bytes.fromhex("89504e470d0a1a0a")))

    def test_save_and_delete_saved_template_flow(self):
        from src.template_library import create_builtin_template_bytes

        tpl_bytes = create_builtin_template_bytes("modern_blue")
        unique_name = "test_delete_me_template.pptx"
        upload_res = self.client.post(
            "/api/templates/upload",
            files={
                "file": (
                    unique_name,
                    tpl_bytes,
                    "application/vnd.openxmlformats-officedocument.presentationml.presentation",
                )
            },
            data={"save_to_library": "true"},
        )
        self.assertEqual(upload_res.status_code, 200)
        saved_names = [t["filename"] for t in upload_res.json()["saved_templates"]]
        self.assertIn(unique_name, saved_names)

        del_res = self.client.delete(f"/api/templates/saved/{unique_name}")
        self.assertEqual(del_res.status_code, 200)
        remaining_names = [t["filename"] for t in del_res.json()["saved_templates"]]
        self.assertNotIn(unique_name, remaining_names)

    def test_preview_sample_slide_endpoint_for_default_mode(self):
        upload_res = self.client.post(
            "/api/data/upload",
            files={
                "file": (
                    "vocab.xlsx",
                    self._sample_excel_bytes(),
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            },
        )
        ds = upload_res.json()
        prev_res = self.client.post(
            "/api/deck/preview-sample",
            params={"sample_index": 0, "w": 640},
            json={
                "data_id": ds["data_id"],
                "sheet_name": "Lesson1",
                "template_id": None,
                "deck_title": "Sample Preview",
                "title_col": "Word",
                "subtitle_col": "Reading",
                "content_cols": ["Meaning"],
                "theme_name": "Sakura",
                "rows_per_slide": 2,
                "use_default_logo": False,
            },
        )
        self.assertEqual(prev_res.status_code, 200)
        self.assertEqual(prev_res.headers.get("content-type"), "image/png")
        self.assertTrue(prev_res.content.startswith(bytes.fromhex("89504e470d0a1a0a")))


if __name__ == "__main__":
    unittest.main()
