# Atlanta Korean SDA worship slides pilot

Make owns the Drive connection, folder watch, draft copy, Slides writes, and review notification. Gemini interprets an original PDF. A small Python renderer handles line breaks and produces a single Google Slides batch. GitHub Actions can run the renderer on demand because the Make Code app requires a paid plan. Canva Pro can provide artwork or guide the design of a separate working template.

This delivery is an offline-tested pilot. The cloud bridge is configured to accept only the included fictional communion record. No schedule or Google connection is enabled by these files.

The local weekly intake prototype is in `jobs.py` and `weekly.py`. Its SQLite ledger records a content/config fingerprint, service date, revision number, one-time claim, unique draft ID, and terminal review/reconciliation status. It runs locally only; it does not watch Drive, call Gemini, dispatch GitHub, or contact Slides. SQLite is not a shared or cloud ledger, so this prototype does not protect concurrent Make executions.

```sh
python weekly.py --ledger /path/to/private/weekly-jobs.sqlite3 register bulletin.pdf 2027-01-03 --config-version v1
```

The command prints the SHA-256 job ID and revision. Re-registering identical bytes with the same config is a duplicate (exit code 2). Changed bulletin bytes for the same service date become a new numbered revision. Keep the ledger outside this public repository. The `prepare-fictional` command can only render the checked-in fictional plan and writes a new local callback file with restrictive permissions; it does not send it anywhere.

## Run the offline pilot

Use Python 3.13 and the [Noto Sans KR font from Google Fonts](https://github.com/google/fonts/tree/main/ofl/notosanskr). Set `FONT_FILE` to the font file path.

```sh
python -m venv .venv
. .venv/bin/activate
python -m pip install -r requirements.txt
export FONT_FILE=/path/to/NotoSansKR.ttf
python -m unittest -v
python worship.py render fictional-joint.json fictional-presentation.json batch.json --font "$FONT_FILE" --preview preview.pdf
```

The fixture represents a joint communion service with a long bilingual reading. Its sermon is absent, and the hymnal and scripture names are fictional. The PDF preview is a local layout proof. The batch uses editable native Slides text shapes. The separate EM case is covered by a second fixture.

To exercise direct Gemini PDF extraction later, set `GEMINI_API_KEY` using a church-owned project whose model has a free quota and whose billing is disabled. The fixture PDF has fictional content only.

```sh
python worship.py extract fictional-bulletin.pdf extracted.json --fictional
python worship.py render extracted.json fictional-presentation.json extracted-batch.json --font "$FONT_FILE" --preview extracted-preview.pdf
```

Review the extracted order against the fixture before trusting the output. The extraction command prints Gemini token usage. No calls are made during renderer tests.

## Connect the fictional cloud test

The Google Slides binding needs the existing Make Google connection and a new disposable copy from a clean working template with the default 720 × 405 pt widescreen size. The program deletes every seed slide from the **copy** in the same atomic batch that creates the new pages. Use a clean theme whose blank layout and master contain only reusable static graphics. Keep the original automated church template outside the write path. The dark background in the pilot is provisional.

1. The fictional pilot is in the worship-pilot directory of the existing public repository. Use standard Ubuntu runners and configure a blocking zero-overage Actions budget before scheduled use. The test workflow runs on pilot pull requests or by manual dispatch. The renderer callback workflow requires separate configuration and has not been deployed. Store the Make callback endpoint and custom webhook API key as the `MAKE_CALLBACK_URL` and `MAKE_CALLBACK_KEY` repository secrets. GitHub needs no Drive credentials and receives no PDF.
2. With both existing Make scenarios inactive, make a test-only dispatch path using the fictional JSON fixture. Keep the existing Google credentials. Copy a clean template into a staging folder, then use the Google Slides connector to call `GET /v1/presentations/{copyId}` with a field mask of `presentationId,revisionId,pageSize,slides(objectId)`. The caller that reads the revision must also submit the batch.
3. Dispatch `worship-slides-demo` to the GitHub REST repository-dispatch endpoint using a fine-grained token restricted to that repository with Contents write permission, as required by GitHub. Supply `client_payload.job` (32–64 hex digits), `client_payload.plan` (the exact fixture JSON object), and `client_payload.draft` (the GET result). Create a pending record in Make containing the job, copy ID and status before dispatch. Use overwrite disabled so a repeated key stops before dispatch. Consult GitHub Actions if dispatch is accepted and a callback never arrives. The inactive one-shot Make test path now has an overwrite-disabled Data store step before the GitHub POST. Its fixed fictional job key is pre-seeded, and a repeated run was confirmed to stop with a duplicate-key error before the POST. This proves sequential duplicate blocking for that fixed test key; it does not provide a dynamic weekly intake, concurrency guarantee, or complete production ledger.
4. In a separate test-only Make callback scenario, use custom webhook API-key authentication. Compare the callback job and target ID to the stored pending copy before applying `batchJson` through `POST /v1/presentations/{copyId}:batchUpdate`. Build the URL from the stored copy ID, with a check that it differs from the known template ID. Configure sequential callback processing. The supplied revision guard blocks repeated writes and edits to the wrong revision. If the response times out, read the copy first and compare its slide IDs with the callback's ordered `slideIds` before any retry.
5. Read back the copy and confirm the returned IDs and order, 50 pt text and missing-content placeholders. Inspect the copy in Slides or review rendered page thumbnails for wrapping, clipping, and font substitution. Compare all editable text to the fixture or the expected `insertText` requests before treating the pilot as passed. The first cloud test should stay in staging. A notification path is still to be configured with the church's chosen reviewer and existing, approved connection.

The test runner can also generate its callback body locally with `GITHUB_EVENT_PATH=event.json python bridge.py callback.json`. That mode writes a file and skips the webhook.

## Before production

- Keep the watch on **Bulletin PDFs - Inbox** and require PDF MIME type and a matching PDF header. Poll at a frequency that fits the shared Make budget. Choose whether existing inbox files should be eligible when first starting the watch.
- Compute the job key from the bulletin checksum and configuration version. Keep the original file ID, checksum, service date, source/template versions, draft ID, token counts, review count, status, and previous draft ID. Use one pending record per job. Record identical uploads as duplicates and create a separate numbered draft when content for the same service changes. Never overwrite a previous draft. Use bounded retries for transient failures and record incomplete jobs for review.
- Add versioned church rules and an approved exact-edition content catalog in Drive. The renderer accepts locally loaded JSON keyed by exact scripture reference or hymn identifier, with `approved`, `source`, `en` and `ko` fields. The pilot catalog is empty. Preserve exact approved wording and use explicit review placeholders wherever approval or content is missing. Keep PDFs and source text out of routine logs.
- Compare the pilot's font and layout against the working church template. The renderer pre-wraps with Noto Sans KR and a width margin, and measures line capacity. Google Slides can render fonts differently. Verify final layout in Google Slides before moving a draft into **Draft Slides - Review** and notifying the reviewer.
- Approve the Gemini and GitHub data flows before real bulletins or their structured contents leave Make. Google's unpaid Gemini terms limit the data that can be sent. The cloud bridge intentionally rejects all non-fixture plans. The repository is public, so do not place real bulletins, worship data, callback addresses, or credentials in repository files, commits, pull requests, or public workflow logs. Keep both existing scenarios inactive until the fictional cloud test and its operation count are reviewed.

[Gemini document processing](https://aistudio.google.com/docs/document-processing) · [Google Slides batch update](https://developers.google.com/workspace/slides/api/reference/rest/v1/presentations/batchUpdate) · [GitHub repository dispatch](https://docs.github.com/en/rest/repos/repos#create-a-repository-dispatch-event) · [Make webhooks](https://help.make.com/webhooks)
