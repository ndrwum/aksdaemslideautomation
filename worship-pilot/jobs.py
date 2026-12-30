"""Small local job ledger for safely rehearsing weekly bulletin intake."""
from datetime import date
import hashlib
from pathlib import Path
import sqlite3


class JobLedger:
    def __init__(self, path):
        self.db = sqlite3.connect(path, timeout=30, isolation_level=None)
        self.db.row_factory = sqlite3.Row
        self.db.execute("PRAGMA journal_mode=WAL")
        self.db.execute("""CREATE TABLE IF NOT EXISTS jobs (
            job_id TEXT PRIMARY KEY, checksum TEXT NOT NULL, config_version TEXT NOT NULL,
            service_date TEXT NOT NULL, revision INTEGER NOT NULL, status TEXT NOT NULL,
            draft_id TEXT UNIQUE, created_at TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP,
            UNIQUE(checksum, config_version)
        )""")

    @staticmethod
    def fingerprint(pdf, config_version):
        if not pdf.startswith(b"%PDF-"):
            raise ValueError("Input does not have a PDF header")
        if len(pdf) > 25 * 1024 * 1024:
            raise ValueError("PDF exceeds the 25 MiB intake limit")
        return hashlib.sha256(config_version.encode() + b"\0" + pdf).hexdigest()

    def register(self, pdf, service_date, config_version):
        date.fromisoformat(service_date)
        checksum = self.fingerprint(pdf, config_version)
        self.db.execute("BEGIN IMMEDIATE")
        try:
            old = self.db.execute("SELECT * FROM jobs WHERE checksum=? AND config_version=?", (checksum, config_version)).fetchone()
            if old:
                self.db.execute("COMMIT")
                return {**dict(old), "duplicate": True}
            revision = self.db.execute("SELECT COALESCE(MAX(revision), 0)+1 FROM jobs WHERE service_date=?", (service_date,)).fetchone()[0]
            self.db.execute("INSERT INTO jobs(job_id,checksum,config_version,service_date,revision,status) VALUES(?,?,?,?,?,?)",
                            (checksum, checksum, config_version, service_date, revision, "received"))
            row = dict(self.db.execute("SELECT * FROM jobs WHERE job_id=?", (checksum,)).fetchone())
            self.db.execute("COMMIT")
            return {**row, "duplicate": False}
        except Exception:
            self.db.execute("ROLLBACK")
            raise

    def claim(self, job_id, draft_id):
        cur = self.db.execute("UPDATE jobs SET status='rendering',draft_id=? WHERE job_id=? AND status='received' AND draft_id IS NULL", (draft_id, job_id))
        return cur.rowcount == 1

    def finish(self, job_id, outcome):
        if outcome not in {"complete", "needs_review", "needs_reconciliation"}:
            raise ValueError("Invalid outcome")
        cur = self.db.execute("UPDATE jobs SET status=? WHERE job_id=? AND status='rendering'", (outcome, job_id))
        if cur.rowcount != 1:
            raise ValueError("Job is not currently claimed")

    def close(self):
        self.db.close()
