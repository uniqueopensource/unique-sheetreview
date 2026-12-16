import contextlib
import io
from pathlib import Path
from tempfile import TemporaryDirectory
import sys
from types import ModuleType
import unittest
from unittest.mock import Mock, patch

from openpyxl import Workbook, load_workbook

from unique_sheetreview.notebook import launch_review


class ColabUpload:
    def __init__(self, inputs):
        self.inputs = inputs
        self.downloaded = []
        self.upload_folders = []

    def upload(self, target_dir):
        folder = Path(target_dir)
        self.upload_folders.append(folder)
        paths = {str(folder / name): data for name, data in self.inputs.items()}
        for filename, data in paths.items():
            Path(filename).write_bytes(data)
        return paths

    def download(self, filename):
        # Colab asks the browser to retrieve this path asynchronously.
        self.downloaded.append(Path(filename))


class NotebookUploadTests(unittest.TestCase):
    def exercise_colab(self, inputs, **rules):
        files = ColabUpload(inputs)
        google = ModuleType("google")
        colab = ModuleType("google.colab")
        google.colab = colab
        colab.files = files
        interface = ModuleType("unique_interface")
        interface.FileInterface = Mock()
        with patch.dict(sys.modules, {"google": google, "google.colab": colab, "unique_interface": interface}):
            output = io.StringIO()
            with contextlib.redirect_stdout(output):
                result = launch_review(**rules)

        interface.FileInterface.assert_not_called()
        self.assertTrue(files.upload_folders)
        self.assertTrue(all(not p.exists() for p in files.upload_folders))
        return result, files.downloaded, output.getvalue()

    def assert_reviewed(self, name, payload, sheet=None):
        result, downloads, output = self.exercise_colab({name: payload}, unique=["OrderID"], sheet=sheet)
        self.assertEqual(downloads, [result])
        self.assertTrue(result.is_file())
        self.assertEqual(result.suffix, ".xlsx")
        self.addCleanup(result.parent.rmdir)
        self.addCleanup(result.unlink)
        self.assertIn("Review workbook:", output)
        workbook = load_workbook(result)
        self.addCleanup(workbook.close)
        self.assertEqual(workbook.active["A2"].value, "001")
        self.assertIsNotNone(workbook.active["A2"].comment)
        self.assertIsNotNone(workbook.active["A3"].comment)

    def test_colab_reviews_csv_over_a_mebibyte_and_requests_download(self):
        notes = "x" * 10000
        contents = "OrderID,Notes\n001,a\n001,b\n" + "".join(
            f"{i:03d},{notes}\n" for i in range(3, 113)
        )
        self.assertGreater(len(contents.encode()), 1024 * 1024)
        self.assert_reviewed("orders.csv", contents.encode())

    def test_colab_reviews_excel_and_requests_download(self):
        workbook = Workbook()
        ws = workbook.active
        ws.title = "Orders"
        for row in [("OrderID", "Notes"), ("001", "Alice"), ("001", "Bob")]:
            ws.append(row)
        with io.BytesIO() as stream:
            workbook.save(stream)
            self.assert_reviewed("orders.XLSX", stream.getvalue(), sheet="Orders")
        workbook.close()

    def test_colab_explains_canceled_multiple_and_unsupported_selections(self):
        examples = [
            ({}, "No file uploaded"),
            ({"a.csv": b"a", "b.csv": b"b"}, "Select one file at a time"),
            ({"a.xlsx.zip": b"a"}, "supports CSV and XLSX"),
        ]
        for files, message in examples:
            with self.subTest(files=list(files)):
                result, downloads, output = self.exercise_colab(files)
                self.assertIsNone(result)
                self.assertEqual(downloads, [])
                self.assertIn(message, output)

    def test_jupyter_still_launches_the_widget(self):
        interface = ModuleType("unique_interface")
        interface.FileInterface = Mock()
        launch = interface.FileInterface.return_value.launch
        with patch.dict(sys.modules, {"google.colab": None, "unique_interface": interface}):
            self.assertEqual(launch_review(), launch.return_value)

        args, kwargs = interface.FileInterface.call_args
        self.assertEqual(kwargs, {"title": "SheetReview"})
        with TemporaryDirectory() as temp:
            folder = Path(temp)
            source = folder / "orders.csv"
            source.write_text("OrderID\n1\n", encoding="utf-8")
            summary, target = args[0](source, folder)
            self.assertIsInstance(summary, str)
            self.assertTrue(target.is_file())
