import io
import unittest

import pandas as pd
from openpyxl import Workbook

from src.data_loader import normalize_dataframe, read_excel_all_sheets, validate_dataframe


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


if __name__ == "__main__":
    unittest.main()
