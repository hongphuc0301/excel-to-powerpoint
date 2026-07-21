import unittest

import pandas as pd

from src.data_loader import normalize_dataframe, validate_dataframe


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


if __name__ == "__main__":
    unittest.main()
