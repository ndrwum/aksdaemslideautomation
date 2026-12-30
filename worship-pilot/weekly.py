"""Local-only weekly intake rehearsal; never sends a bulletin to a service."""
import argparse
import json
import os
from pathlib import Path
import sys

from jobs import JobLedger


def main():
    p = argparse.ArgumentParser(description=__doc__)
    p.add_argument("--ledger", default="weekly-jobs.sqlite3")
    sub = p.add_subparsers(dest="cmd", required=True)
    r = sub.add_parser("register", help="fingerprint a PDF and identify duplicate/revision")
    r.add_argument("pdf"); r.add_argument("service_date"); r.add_argument("--config-version", default="v1")
    f = sub.add_parser("prepare-fictional", help="claim a registered job and prepare fictional callback JSON locally")
    f.add_argument("job_id"); f.add_argument("draft_id"); f.add_argument("--output", required=True)
    a = p.parse_args()
    ledger = JobLedger(a.ledger)
    try:
        if a.cmd == "register":
            result = ledger.register(Path(a.pdf).read_bytes(), a.service_date, a.config_version)
            print(json.dumps(result, indent=2))
            return 0 if not result["duplicate"] else 2
        if not ledger.claim(a.job_id, a.draft_id):
            print("Already claimed or complete; skipped without dispatch.", file=sys.stderr)
            return 2
        from bridge import render_event
        from worship import load
        font = os.environ.get("FONT_FILE")
        if not font:
            ledger.finish(a.job_id, "needs_reconciliation")
            raise ValueError("Set FONT_FILE to the approved local Noto Sans KR font")
        event = {"client_payload": {"job": a.job_id, "plan": load(Path(__file__).parent / "fictional-joint.json"),
                  "draft": {"presentationId": a.draft_id, "revisionId": "fictional-local-revision"}}}
        try:
            result = render_event(event, Path(font))
            out = Path(a.output)
            fd = os.open(out, os.O_WRONLY | os.O_CREAT | os.O_EXCL, 0o600)
            with os.fdopen(fd, "w", encoding="utf-8") as stream:
                json.dump(result, stream, ensure_ascii=False)
            ledger.finish(a.job_id, "needs_review")
            print(f"Prepared fictional local draft payload: {out}")
            return 0
        except Exception:
            ledger.finish(a.job_id, "needs_reconciliation")
            raise
    finally:
        ledger.close()


if __name__ == "__main__":
    raise SystemExit(main())
