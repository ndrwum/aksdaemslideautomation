"""Run the renderer in a church-owned GitHub runner; Drive stays in Make."""
from pathlib import Path
from urllib.error import HTTPError
from urllib.parse import urlsplit
from urllib.request import Request, urlopen
import json
import os
import re
import sys

from worship import HERE, load, make_batch, make_pages, save


def render_event(event, font):
    payload = event["client_payload"]
    draft = payload["draft"]
    job = payload["job"]
    if not re.fullmatch(r"[a-fA-F0-9]{32,64}", job):
        raise ValueError("Expected a paper fingerprint for job")
    if not re.fullmatch(r"[A-Za-z0-9_-]{10,100}", draft["presentationId"]):
        raise ValueError("Missing draft ID")
    if not draft.get("revisionId"):
        raise ValueError("Get the current revision of the new draft through the Make connection")
    plan = payload["plan"]
    # This checked-in pilot accepts a fixed set of fictional examples.
    # Enable real inputs only after the church approves the data flow.
    if plan != load(HERE / "fictional-joint.json"):
        raise ValueError("Only the checked-in fictional communion plan is enabled")
    theme = load(HERE / "theme.json")
    pages = make_pages(plan, theme, load(HERE / "approved-sources.json"), font)
    batch = make_batch(pages, theme, draft, job)
    requests = batch.get("requests")
    slide_ids = [r["createSlide"]["objectId"] for r in requests or [] if isinstance(r, dict) and isinstance(r.get("createSlide"), dict) and r["createSlide"].get("objectId")]
    if not isinstance(requests, list) or not slide_ids or len(slide_ids) != len(set(slide_ids)):
        raise ValueError("Expected a complete batch with unique slide object IDs")
    batch["writeControl"] = {"requiredRevisionId": draft["revisionId"]}
    return {
        "job": job,
        "draftId": draft["presentationId"],
        "batchJson": json.dumps(batch, ensure_ascii=False, separators=(",", ":")),
        "slideIds": slide_ids,
    }


def callback(result):
    url = os.environ["MAKE_CALLBACK_URL"]
    parsed = urlsplit(url)
    if parsed.scheme != "https" or not re.fullmatch(r"hook\.[a-z0-9]+\.make\.com", parsed.hostname or ""):
        raise ValueError("Expected a regional HTTPS Make webhook URL")
    request = Request(url, data=json.dumps(result).encode(), headers={
        "Content-Type": "application/json", "x-make-apikey": os.environ["MAKE_CALLBACK_KEY"],
    })
    try:
        with urlopen(request, timeout=45) as response:
            if response.status >= 300:
                raise RuntimeError(f"Make returned HTTP {response.status}")
    except HTTPError as error:
        raise RuntimeError(f"Make returned HTTP {error.code}") from None


if __name__ == "__main__":
    result = render_event(load(os.environ["GITHUB_EVENT_PATH"]), Path(os.environ["FONT_FILE"]))
    if len(sys.argv) == 2:
        save(sys.argv[1], result)
    else:
        callback(result)
    print(f"Prepared {len(result['slideIds'])} slides.")
