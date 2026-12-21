# BTCwebapp production Firebase backend

This directory contains the production Firestore cache publisher, asynchronous
measurement submission pipeline, and notification backend for project
`btcwebapp-551bd` in `asia-northeast3`.

Form cache publishing is event-driven. Controlled GAS uploads and measurement
writes enqueue `formPublishJobs`; a Firestore create trigger publishes only the
affected form. The scheduled publisher runs once per day at 03:15 Asia/Seoul as
a recovery reconciliation, not as the primary update path.

## Form versions

A published form carries two versions:

- `structureRevision` (`s_` + hash) changes only when the set of rows changes
  (unique ID, location, item, unit). Values, recent info and row order do not
  change it.
- `sourceRevision` is the FormList date and changes on every save or upload.

The browser opens a form whenever the form document is the same age as or
newer than its list entry. Its base revision is the later of the form's
`sourceRevision` and today's `dailyMeasurementCaches` entry. After a save it
becomes the submission's `acceptedAt`. `submitMeasurements` accepts a request when:

- its `structureRevision` matches the published one, and
- its `formRevision` is within 1 s of that same base revision.

A mismatch is reported as `STALE_SUBMISSION_FORM_STRUCTURE` (new upload) or
`STALE_SUBMISSION_FORM_REVISION` (another device saved first). Requests without
`structureRevision`, or forms published before this field existed, keep the
old exact `sourceRevision` check.

Dates pass through the FormList date cell, so two revisions within 1 s
(`REVISION_TOLERANCE_MS` in `lib/revisions.js`, and the same constant in
`apps-script/Code.js`) count as the same revision.

## Save status

Each save is one `measurementSubmissions/{idempotencyKey}` document, and
`getMeasurementSubmission` returns its `stage`:

| stage | meaning |
|---|---|
| `accepted` | stored, not processed yet |
| `cached` | today's values are in `dailyMeasurementCaches` (the app says "saved") |
| `synced` | written to Google Sheets; the XLSX is being prepared |
| `complete` | the XLSX for this save is ready; `xlsx.downloadUrl` points to it |
| `failed` | stopped with `errorCode` |

A retryable error keeps the earlier stage and sets `retrying: true`. The form
publish job and the XLSX job write their results back to this document
(`formPublishStatus`, `xlsxStatus`, `xlsx`), so the app follows this single
document after a save and makes no separate XLSX polling calls.

An XLSX job no longer needs the FormList date to equal the save exactly. GAS
exports when the sheet has reached the save (same or later revision) and
returns the date it exported. A sheet that has not reached the save yet gives
`SOURCE_REVISION_BEHIND`, and the job retries.

The publisher reads a form's rows and their FormList date in one GAS call
(`getFormSnapshot`), so a save that happens in between cannot produce an old date
with new values. Against an older GAS it falls back to `getFormDataForWeb`.

The GAS `saveMeasurementsToSheet` route is closed and answers
`SAVE_MOVED_TO_FIREBASE`. Saves go only through `submitMeasurements`.

## Rollout of form versions and save status

Each part works with the older version of the others, so a partial rollout is
safe. Recommended order:

1. Deploy Functions.
2. Run `publishAllChangedForms` once with `force: true`. Otherwise forms gain
   `structureRevision` only on their next save, upload or the 03:15
   reconciliation.
3. Deploy Apps Script (`clasp push`, then `clasp deploy` to the existing web app
   deployment ID). This deployment adds `getFormSnapshot`, the reached-or-later
   XLSX check and the closed save route.
4. Publish the browser files (`index.html`, `script.js`, `production-read.js`).

## Safety boundaries

- Every Function refuses to use a project other than `btcwebapp-551bd`.
- Publisher and Sheets operations accept only spreadsheet
  `19rgzRnTQtOwwW7Ts5NbBuItNey94dAZsEnO7Tk0cm6s`.
- Public HTTPS endpoints accept only origin `https://somyun.github.io`.
- Browser access to submissions, rate limits, notification devices, receipts,
  and `systemConfig` is denied by Firestore Rules.
- `systemConfig/submissions.enabled` is fail-closed. A missing document or any
  value other than `true` rejects new submissions.
- `systemConfig/notificationDispatch.enabled` is fail-closed and affects only
  scheduled Happy Hugether dispatch. Self-test and heartbeat remain separate.

The submission gate can additionally contain `allowedFormKeys` and
`allowedSheetNames`. Non-empty arrays restrict writes to the listed forms. The
notification dispatch gate must remain disabled until direct Humetro collection,
legacy device migration, and the notification baseline have been verified, and the
legacy GAS notification trigger is disabled.

## Required cloud setup

- Enable Google Sheets API.
- Grant the Functions service account edit access to the production spreadsheet.
- Create `BWA_PUBLISHER_TOKEN` for administrator endpoints.
- Set the same `BWA_PUBLISHER_TOKEN` value in the Apps Script project's Script
  Properties. GAS uses it only to enqueue a form publish job through the
  protected `enqueueFormPublish` endpoint.
- Create `HUMETRO_ID` and `HUMETRO_PW` in Secret Manager. Scheduled collection
  logs in to Humetro directly; credentials never enter Firestore or browser code.
- Import active legacy rows from the `FCM_Tokens` sheet with the protected admin
  migration endpoint. The sheet remains an untouched rollback reference.
- Deploy Functions, Firestore Rules, and indexes while both gates remain OFF.

## Verification

From `firebase-production/functions`:

```powershell
npm.cmd run lint
npm.cmd test
```

## Deployment

Always pass the production project explicitly. Deployment and gate changes are
separate operations so code can be verified while writes and scheduled dispatch
remain blocked.

Roll out the compatible browser reader (`production-read.js` and `index.html`)
first. Then deploy Firestore Rules and Functions, and finally deploy the updated
Apps Script after setting its `BWA_PUBLISHER_TOKEN` Script Property. This order
keeps existing legacy chunks readable until clients understand revision-scoped
chunks.

```powershell
firebase deploy --only "firestore:rules,firestore:indexes,functions" `
  --project btcwebapp-551bd --config firebase.json
```

Opening the submission gate for a real form and enabling scheduled notification
dispatch are separate operational changes and require explicit production approval.
