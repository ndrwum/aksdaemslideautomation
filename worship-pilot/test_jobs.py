import tempfile
import unittest
from pathlib import Path

from jobs import JobLedger


class LedgerTest(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.ledger = JobLedger(Path(self.tmp.name) / "jobs.sqlite3")
        self.pdf = b"%PDF-1.7 fictional bulletin"

    def tearDown(self):
        self.ledger.close()
        self.tmp.cleanup()

    def test_duplicate_and_revision_are_distinct(self):
        first = self.ledger.register(self.pdf, "2027-01-03", "v1")
        duplicate = self.ledger.register(self.pdf, "2027-01-03", "v1")
        revision = self.ledger.register(self.pdf + b" revision", "2027-01-03", "v1")
        self.assertFalse(first["duplicate"])
        self.assertTrue(duplicate["duplicate"])
        self.assertEqual(revision["revision"], 2)

    def test_config_update_is_new_job(self):
        first = self.ledger.register(self.pdf, "2027-01-03", "v1")
        second = self.ledger.register(self.pdf, "2027-01-03", "v2")
        self.assertNotEqual(first["job_id"], second["job_id"])

    def test_claim_is_once_and_draft_ids_are_unique(self):
        item = self.ledger.register(self.pdf, "2027-01-03", "v1")
        self.assertTrue(self.ledger.claim(item["job_id"], "draft-one"))
        self.assertFalse(self.ledger.claim(item["job_id"], "draft-two"))
        other = self.ledger.register(self.pdf + b" second", "2027-01-10", "v1")
        with self.assertRaises(Exception):
            self.ledger.claim(other["job_id"], "draft-one")

    def test_bad_pdf_fails_closed(self):
        with self.assertRaises(ValueError):
            self.ledger.register(b"not a pdf", "2027-01-03", "v1")


if __name__ == "__main__":
    unittest.main()
