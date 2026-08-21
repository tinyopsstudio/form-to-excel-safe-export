import tempfile
import unittest
from pathlib import Path

from openpyxl import load_workbook

from store import DuplicateSubmission, SubmissionStore


class SubmissionStoreTest(unittest.TestCase):
    def setUp(self):
        self.tempdir = tempfile.TemporaryDirectory()
        self.root = Path(self.tempdir.name)
        self.store = SubmissionStore(self.root / "submissions.sqlite3")

    def tearDown(self):
        self.tempdir.cleanup()

    def test_adds_timestamped_row(self):
        result = self.store.add(
            {"Name": "Sample User", "Request": "Synthetic test"},
            submission_id="sample-1",
        )
        self.assertEqual(result["submission_id"], "sample-1")
        rows = self.store.rows()
        self.assertEqual(rows[0]["Name"], "Sample User")
        self.assertIn("+00:00", rows[0]["Submitted At (UTC)"])

    def test_rejects_duplicate_identifier(self):
        self.store.add({"Name": "First"}, submission_id="same-id")
        with self.assertRaises(DuplicateSubmission):
            self.store.add({"Name": "Second"}, submission_id="same-id")

    def test_exports_dynamic_headers_and_rows(self):
        self.store.add(
            {"Name": "Sample", "Priority": "High", "Score": "10"},
            submission_id="row-1",
        )
        self.store.add(
            {"Name": "Second", "Priority": "", "Score": "20"},
            submission_id="row-2",
        )
        output = self.store.export_xlsx(self.root / "export.xlsx")
        workbook = load_workbook(output)
        sheet = workbook["Submissions"]
        headers = [cell.value for cell in sheet[1]]
        self.assertEqual(headers[:2], ["Submission ID", "Submitted At (UTC)"])
        self.assertIn("Name", headers)
        self.assertIn("Priority", headers)
        self.assertEqual(sheet.max_row, 3)

        summary = workbook["Summary"]
        self.assertEqual(summary["B3"].value, 2)
        metrics = {
            row[0].value: [cell.value for cell in row[1:]]
            for row in summary.iter_rows(min_row=6)
        }
        self.assertEqual(metrics["Priority"][:3], [1, 1, 1])
        self.assertEqual(metrics["Score"][:4], [2, 0, 2, 2])
        self.assertEqual(metrics["Score"][4], 15)


if __name__ == "__main__":
    unittest.main()
