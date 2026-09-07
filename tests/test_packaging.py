import os
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from src import runtime_paths


class RuntimePathTests(unittest.TestCase):
    def test_source_resources_use_project_root(self):
        with patch.object(sys, "frozen", False, create=True):
            self.assertEqual(runtime_paths.resource_root(), Path(__file__).resolve().parents[1])

    def test_explicit_data_dir_controls_user_templates(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            with patch.dict(os.environ, {runtime_paths.APP_DATA_ENV: temp_dir}):
                self.assertEqual(runtime_paths.user_template_dir(), Path(temp_dir).resolve() / "templates")

    def test_user_template_directory_is_not_bundle_template_directory(self):
        with tempfile.TemporaryDirectory() as temp_dir:
            with patch.dict(os.environ, {runtime_paths.APP_DATA_ENV: temp_dir}):
                self.assertNotEqual(runtime_paths.ensure_user_template_dir(), runtime_paths.bundled_template_dir())


if __name__ == "__main__":
    unittest.main()
