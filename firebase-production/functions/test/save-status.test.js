"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const { buildFormDocument, buildStoragePlan, createPublisher } = require("../lib/publisher");
const {
  createSubmissionService,
  loadPublishedForm,
  publicSubmissionStatus,
  submissionStage
} = require("../lib/submission");
const { createSynchronizer } = require("../lib/synchronizer");
const { createFormPublishQueue } = require("../lib/form-publish-jobs");
const { createXlsxCacheService } = require("../lib/xlsx-cache");
const { revisionReached, sameRevision } = require("../lib/revisions");

const FORM_KEY = `f_${"d".repeat(32)}`;
const SHEET = "호포154_점검";
const R0 = "2026-12-20T01:00:00.000Z";
const ACCEPTED = "2026-12-22T00:10:00.000Z";
const quiet = { info() {}, warn() {}, error() {} };

const rows = [
  { uniqueId: "1001", location: "154KV GIS", item: "모선 전압", value: "", unit: "kV" },
  { uniqueId: "1002", location: "154KV GIS", item: "모선 전류", value: "", unit: "A" }
];

// Firestore 흉내: 문서 경로 → 값. get/set(merge)/update/create/delete와 트랜잭션만 지원합니다.
function fakeFirestore(seed = {}) {
  const documents = new Map(Object.entries(seed));
  const snapshot = (path) => {
    const value = documents.get(path);
    return {
      id: path.split("/").at(-1),
      ref: reference(path),
      exists: value !== undefined,
      data: () => value,
      get: (field) => value?.[field]
    };
  };
  const write = (path, value, options = {}) => {
    documents.set(path, options.merge ? { ...(documents.get(path) || {}), ...value } : value);
  };
  const update = (path, patch) => {
    if (!documents.has(path)) throw new Error("NOT_FOUND");
    documents.set(path, { ...documents.get(path), ...patch });
  };
  const create = (path, value) => {
    if (documents.has(path)) throw new Error("ALREADY_EXISTS");
    documents.set(path, value);
  };
  function reference(path) {
    return {
      id: path.split("/").at(-1),
      path,
      collection: (name) => collection(`${path}/${name}`),
      get: async () => snapshot(path),
      set: async (value, options) => write(path, value, options),
      update: async (patch) => update(path, patch),
      delete: async () => documents.delete(path)
    };
  }
  function collection(path) {
    return {
      doc: (id) => reference(`${path}/${id}`),
      async get() {
        const prefix = `${path}/`;
        return {
          docs: [...documents.keys()]
            .filter((key) => key.startsWith(prefix) && !key.slice(prefix.length).includes("/"))
            .map((key) => snapshot(key))
        };
      }
    };
  }
  return {
    documents,
    collection,
    runTransaction: (handler) => handler({
      get: (ref) => ref.get(),
      set: (ref, value, options) => write(ref.path, value, options),
      update: (ref, patch) => update(ref.path, patch),
      create: (ref, value) => create(ref.path, value)
    })
  };
}

function fakeBucket() {
  const files = new Map();
  return {
    name: "test-bucket",
    files,
    file: (path) => ({
      save: async (buffer) => files.set(path, buffer),
      delete: async () => files.delete(path)
    })
  };
}

// GAS 엑셀 내보내기 흉내. sheetRevision은 그 순간 FormList에 적힌 수정일입니다.
function fakeGasXlsx(state) {
  return async (url) => {
    const filename = url.searchParams.get("filename");
    if (state.httpError) return { ok: false, status: 503, json: async () => ({}) };
    return {
      ok: true,
      json: async () => ({ filename, base64: "UEsDBA==", sourceRevision: state.sheetRevision })
    };
  };
}

const timestamp = () => ({ toDate: () => new Date(ACCEPTED) });

function system({ gasState = { sheetRevision: ACCEPTED } } = {}) {
  const published = { ...buildFormDocument({ formKey: FORM_KEY, sheetName: SHEET, lastModifiedDate: R0 }, rows),
    storageMode: "inline", chunkCount: 0 };
  const firestore = fakeFirestore({
    [`publicForms/${FORM_KEY}`]: published,
    "systemConfig/submissions": { enabled: true }
  });
  const bucket = fakeBucket();
  const publisher = createPublisher({ firestore, serverTimestamp: timestamp, logger: quiet });
  const formPublishQueue = createFormPublishQueue({
    firestore,
    publisher: { publishFormAndList: async () => ({ form: { status: "published" } }) },
    serverTimestamp: timestamp,
    logger: quiet
  });
  const xlsxCache = createXlsxCacheService({
    firestore,
    bucket,
    fetchImpl: fakeGasXlsx(gasState),
    serverTimestamp: timestamp,
    now: () => new Date(ACCEPTED),
    logger: quiet
  });
  const service = createSubmissionService({ firestore, serverTimestamp: timestamp, now: () => new Date(ACCEPTED) });
  const synchronizer = createSynchronizer({
    firestore,
    serverTimestamp: timestamp,
    sheetsGateway: { syncMeasurements: async () => ({ updatedCellCount: 3 }) },
    publisher,
    formPublishQueue,
    xlsxCache,
    now: () => new Date(ACCEPTED),
    logger: quiet
  });
  return { firestore, bucket, service, synchronizer, formPublishQueue, xlsxCache, published };
}

function saveRequest(structureRevision) {
  return {
    schemaVersion: 1,
    idempotencyKey: "save-status-aaaaaaaaaaaa",
    formKey: FORM_KEY,
    sheetName: SHEET,
    formRevision: R0,
    structureRevision,
    measurements: rows.map((row, index) => ({
      uniqueId: row.uniqueId, location: row.location, item: row.item, value: String(150 + index), unit: row.unit
    }))
  };
}

test("one save status follows a save from accepted to a ready XLSX", async () => {
  const { firestore, service, synchronizer, formPublishQueue, xlsxCache, published } = system();
  const receipt = await service.submit(saveRequest(published.structureRevision));
  assert.equal(receipt.status.stage, "accepted");
  const id = receipt.status.id;

  await synchronizer.syncSubmission(id, "owner-1");
  let status = await service.getStatus(id);
  assert.equal(status.stage, "synced");
  assert.equal(status.xlsxStatus, "preparing");
  assert.equal(status.xlsx, null);

  const stored = firestore.documents.get(`measurementSubmissions/${id}`);
  const job = firestore.documents.get(`xlsxExportJobs/${stored.xlsxJobId}`);
  assert.equal(job.submissionId, id);

  await formPublishQueue.process(stored.formPublishJobId);
  await xlsxCache.processJob(stored.xlsxJobId);
  status = await service.getStatus(id);
  assert.equal(status.stage, "complete");
  assert.equal(status.formPublishStatus, "published");
  assert.equal(status.xlsx.revision, ACCEPTED);
  assert.match(status.xlsx.filename, /^호포154_261222\.xlsx$/);
  assert.match(status.xlsx.downloadUrl, /^https:\/\/firebasestorage\.googleapis\.com\/v0\/b\/test-bucket\/o\/xlsx-cache/);
});

test("an XLSX job waits while the sheet does not have the save yet", async () => {
  const gasState = { sheetRevision: R0 };
  const { firestore, service, synchronizer, xlsxCache, published } = system({ gasState });
  const { status: { id } } = await service.submit(saveRequest(published.structureRevision));
  await synchronizer.syncSubmission(id, "owner-1");
  const { xlsxJobId } = firestore.documents.get(`measurementSubmissions/${id}`);

  await assert.rejects(xlsxCache.processJob(xlsxJobId), /SOURCE_REVISION_BEHIND/);
  assert.equal((await service.getStatus(id)).stage, "synced");

  gasState.sheetRevision = "2026-12-22T00:10:00.400Z"; // 날짜 셀을 거쳐 조금 어긋난 같은 저장
  await xlsxCache.processJob(xlsxJobId);
  assert.equal((await service.getStatus(id)).stage, "complete");
});

test("an XLSX job is not stuck when a later save already moved the sheet on", async () => {
  const { firestore, service, synchronizer, xlsxCache, published } = system({
    gasState: { sheetRevision: "2026-12-22T00:12:00.000Z" }
  });
  const { status: { id } } = await service.submit(saveRequest(published.structureRevision));
  await synchronizer.syncSubmission(id, "owner-1");
  const { xlsxJobId } = firestore.documents.get(`measurementSubmissions/${id}`);
  await xlsxCache.processJob(xlsxJobId);
  assert.equal((await service.getStatus(id)).stage, "complete");
});

test("a final XLSX failure is written to the save status", async () => {
  const gasState = { sheetRevision: ACCEPTED, httpError: true };
  const { firestore, service, synchronizer, xlsxCache, published } = system({ gasState });
  const { status: { id } } = await service.submit(saveRequest(published.structureRevision));
  await synchronizer.syncSubmission(id, "owner-1");
  const { xlsxJobId } = firestore.documents.get(`measurementSubmissions/${id}`);
  for (let attempt = 1; attempt < 5; attempt += 1) {
    await assert.rejects(xlsxCache.processJob(xlsxJobId), /GAS_XLSX_HTTP_503/);
  }
  await xlsxCache.processJob(xlsxJobId);
  const status = await service.getStatus(id);
  assert.equal(status.stage, "synced");
  assert.equal(status.xlsxStatus, "failed");
  assert.equal(status.xlsxErrorCode, "GAS_XLSX_HTTP_503");
});

test("save stages, including a retry that is not shown as a failure", () => {
  assert.equal(submissionStage({ status: "queued" }), "accepted");
  assert.equal(submissionStage({ status: "failed", retryable: true }), "accepted");
  assert.equal(submissionStage({ status: "failed", retryable: true, cachedAt: "x" }), "cached");
  assert.equal(submissionStage({ status: "failed", retryable: false, cachedAt: "x" }), "failed");
  assert.equal(submissionStage({ status: "synced", xlsxStatus: "preparing" }), "synced");
  assert.equal(submissionStage({ status: "synced", xlsxStatus: "ready" }), "complete");
  const retrying = publicSubmissionStatus("id", { status: "failed", retryable: true, cachedAt: "x" });
  assert.equal(retrying.retrying, true);
  assert.equal(retrying.stage, "cached");
});

test("revision rules: same within a second, reached when equal or later", () => {
  assert.equal(sameRevision(ACCEPTED, "2026-12-22T00:10:00.999Z"), true);
  assert.equal(sameRevision(ACCEPTED, "2026-12-22T00:10:01.001Z"), false);
  assert.equal(revisionReached("2026-12-22T00:09:59.500Z", ACCEPTED), true);
  assert.equal(revisionReached("2026-12-22T00:30:00.000Z", ACCEPTED), true);
  assert.equal(revisionReached(R0, ACCEPTED), false);
  assert.equal(revisionReached("", ACCEPTED), false);
});

test("large forms are read from the chunk path the publisher writes", async () => {
  const document = buildFormDocument({ formKey: FORM_KEY, sheetName: SHEET, lastModifiedDate: R0 }, rows);
  const plan = buildStoragePlan(document);
  const chunk = { schemaVersion: 1, formKey: FORM_KEY, contentHash: document.contentHash, index: 0, rowCount: 2,
    rows: document.rows };
  const { rows: ignored, ...manifest } = plan.root;
  const firestore = fakeFirestore({
    [`publicForms/${FORM_KEY}`]: { ...manifest, storageMode: "chunked", chunkCount: 1,
      activeRevisionId: document.contentHash },
    [`publicForms/${FORM_KEY}/revisions/${document.contentHash}/chunks/0000`]: chunk
  });
  const loaded = await loadPublishedForm(firestore, FORM_KEY);
  assert.equal(loaded.rows.length, 2);
  assert.ok(ignored);
});
