import io
import unittest
from unittest.mock import Mock, patch

import pandas as pd
from openpyxl import Workbook

from src.data_loader import (
    normalize_dataframe,
    read_csv_bytes,
    read_excel_all_sheets,
    read_excel_bytes,
    read_google_sheet,
    validate_dataframe,
)


class DataLoaderTests(unittest.TestCase):
    def test_normalize_dataframe_removes_empty_rows_and_columns(self):
        df = pd.DataFrame({" title ": ["A", None], "body": ["B", None], "empty": [None, None]})

        result = normalize_dataframe(df)

        self.assertEqual(list(result.columns), ["title", "body"])
        self.assertEqual(len(result), 1)

    def test_validate_dataframe_rejects_empty_data(self):
        with self.assertRaises(ValueError):
            validate_dataframe(pd.DataFrame())

    def test_validate_dataframe_accepts_single_column_data(self):
        df = validate_dataframe(pd.DataFrame({"title": ["A"]}))
        self.assertEqual(list(df.columns), ["title"])
        self.assertEqual(len(df), 1)

    def test_read_excel_all_sheets_returns_non_empty_sheets(self):
        workbook = Workbook()
        first = workbook.active
        first.title = "First"
        first.append(["Title", "Content"])
        first.append(["A", "B"])
        second = workbook.create_sheet("Empty")
        second.append([None, None])
        buffer = io.BytesIO()
        workbook.save(buffer)

        result = read_excel_all_sheets(buffer.getvalue())

        self.assertEqual(list(result), ["First"])
        self.assertEqual(result["First"].shape, (1, 2))

    def test_read_csv_bytes_decodes_utf8_vietnamese_and_japanese(self):
        csv_bytes = "Tiêu đề,Nội dung\n日本語,Tiếng Việt có dấu\n".encode("utf-8-sig")

        df = read_csv_bytes(csv_bytes)

        self.assertEqual(list(df.columns), ["Tiêu đề", "Nội dung"])
        self.assertEqual(df.iloc[0]["Tiêu đề"], "日本語")
        self.assertEqual(df.iloc[0]["Nội dung"], "Tiếng Việt có dấu")

    def test_read_excel_bytes_rejects_legacy_xls_or_invalid_zip(self):
        with self.assertRaises(ValueError) as ctx:
            read_excel_bytes(b"\xd0\xcf\x11\xe0legacy-xls-bytes")

        self.assertIn(".xlsx", str(ctx.exception))

    def test_read_google_sheet_decodes_utf8_content_explicitly(self):
        utf8_bytes = "Tiêu đề,Nghĩa\nXin chào,こんにちは\n".encode("utf-8")
        mock_response = Mock(status_code=200, content=utf8_bytes, text=utf8_bytes.decode("latin-1"))

        with patch("src.data_loader.requests.get", return_value=mock_response):
            df = read_google_sheet("https://docs.google.com/spreadsheets/d/abc123/edit#gid=0")

        self.assertEqual(df.iloc[0]["Tiêu đề"], "Xin chào")
        self.assertEqual(df.iloc[0]["Nghĩa"], "こんにちは")

    def test_read_excel_bytes_mangles_duplicate_headers_like_pandas(self):
        workbook = Workbook()
        ws = workbook.active
        ws.title = "Dup"
        ws.append(["Word", "Meaning", "Word", "Meaning"])
        ws.append(["A", "1", "B", "2"])
        buf = io.BytesIO()
        workbook.save(buf)

        df = read_excel_bytes(buf.getvalue(), sheet_name="Dup")

        self.assertEqual(list(df.columns), ["Word", "Meaning", "Word.1", "Meaning.1"])
        self.assertEqual(df.iloc[0]["Word.1"], "B")


if __name__ == "__main__":
    unittest.main()
