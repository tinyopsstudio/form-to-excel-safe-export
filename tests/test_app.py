import tempfile
import unittest
from pathlib import Path

import app as webapp
from store import SubmissionStore


class FormAppTest(unittest.TestCase):
    def setUp(self):
        self.tempdir = tempfile.TemporaryDirectory()
        root = Path(self.tempdir.name)
        webapp.STORE = SubmissionStore(root / "submissions.sqlite3")
        webapp.EXPORT_PATH = root / "submissions.xlsx"
        webapp.app.config.update(TESTING=True)
        self.client = webapp.app.test_client()

    def tearDown(self):
        self.tempdir.cleanup()

    def test_post_is_idempotent_and_export_downloads(self):
        payload = {
            "submission_id": "browser-retry-1",
            "name": "Sample User",
            "email": "sample@example.com",
            "request": "Synthetic request",
        }
        first = self.client.post("/", data=payload)
        retry = self.client.post("/", data=payload)
        export = self.client.get("/export.xlsx")

        self.assertEqual(first.status_code, 200)
        self.assertIn(b"Submission saved", first.data)
        self.assertIn(b"already saved", retry.data)
        self.assertEqual(len(webapp.STORE.rows()), 1)
        self.assertEqual(export.status_code, 200)
        self.assertEqual(
            export.content_type,
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
        export.close()


if __name__ == "__main__":
    unittest.main()
