"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const {
  buildFormDocument,
  dailyMeasurementCacheId,
  hashCanonical,
  structureRevisionForRows
} = require("../lib/publisher");
const {
  assertSubmissionRevision,
  createSubmissionService,
  normalizeSubmissionRequest
} = require("../lib/submission");

const FORM_KEY = `f_${"b".repeat(32)}`;
const SHEET = "율리24";
const R0 = "2026-12-20T01:00:00.000Z"; // 양식을 연 시점의 게시 날짜
const A1 = "2026-12-21T02:03:04.567Z"; // 첫 저장 접수 시각

const rows = [
  { uniqueId: "739219", location: "24KV SIS", item: "수전점 전압", value: "23.8", unit: "kV" },
  { uniqueId: "739220", location: "24KV SIS", item: "수전점 전류", value: "", unit: "A" }
];

function measurements(values = ["23.9", "11"]) {
  return rows.map((row, index) => ({
    uniqueId: row.uniqueId, location: row.location, item: row.item, value: values[index], unit: row.unit
  }));
}

function formDocument(sourceRevision, sourceRows = rows) {
  return buildFormDocument({ formKey: FORM_KEY, sheetName: SHEET, lastModifiedDate: sourceRevision }, sourceRows);
}

test("structure revision ignores values, recent info and row order", () => {
  const base = structureRevisionForRows(rows);
  const changedValues = rows.map((row) => ({ ...row, value: "99", recentInfo: { value: "1", date: "x" } }));
  assert.equal(structureRevisionForRows(changedValues), base);
  assert.equal(structureRevisionForRows([...rows].reverse()), base);
  assert.match(base, /^s_[a-f0-9]{32}$/);
});

test("structure revision changes when items or units change", () => {
  const base = structureRevisionForRows(rows);
  assert.notEqual(structureRevisionForRows([...rows, { ...rows[0], uniqueId: "1", item: "새 항목" }]), base);
  assert.notEqual(structureRevisionForRows([{ ...rows[0], unit: "V" }, rows[1]]), base);
});

test("published form documents carry the structure revision", () => {
  const document = formDocument(R0);
  assert.equal(document.structureRevision, structureRevisionForRows(rows));
  assert.equal(formDocument(A1).structureRevision, document.structureRevision);
});

function request(extra = {}) {
  return {
    schemaVersion: 1,
    idempotencyKey: "abcdefghijklmnopqrstuvwxyz",
    formKey: FORM_KEY,
    sheetName: SHEET,
    formRevision: R0,
    measurements: measurements(),
    ...extra
  };
}

test("requests from older apps keep the same request hash", () => {
  const normalized = normalizeSubmissionRequest(request());
  const { requestHash, ...rest } = normalized;
  assert.equal("structureRevision" in rest, false);
  assert.equal(requestHash, hashCanonical(rest));
  assert.throws(() => normalizeSubmissionRequest(request({ structureRevision: "nope" })),
    /INVALID_STRUCTURE_REVISION/);
});

function submission(formRevision, structureRevision = structureRevisionForRows(rows)) {
  return normalizeSubmissionRequest(request({ formRevision, structureRevision }));
}

function cache(sourceRevision, formKey = FORM_KEY) {
  return { formKey, sourceRevision };
}

test("same device can save again before the form is republished", () => {
  assert.equal(assertSubmissionRevision(submission(A1), formDocument(R0), cache(A1)), true);
});

test("same device can save again after the form is republished", () => {
  // 시트 날짜 셀을 거쳐 1ms 어긋난 게시 날짜도 같은 기준으로 봅니다.
  const republished = formDocument("2026-12-21T02:03:04.568Z");
  assert.equal(assertSubmissionRevision(submission(A1), republished, cache(A1)), true);
  assert.equal(assertSubmissionRevision(submission(A1), republished, null), true);
});

test("a device that opened the form before another device saved is rejected", () => {
  assert.throws(() => assertSubmissionRevision(submission(R0), formDocument(R0), cache(A1)),
    /STALE_SUBMISSION_FORM_REVISION/);
});

test("a newly uploaded form structure is rejected separately", () => {
  const uploaded = formDocument(A1, [...rows, { uniqueId: "1", location: "새 위치", item: "새 항목", value: "", unit: "" }]);
  assert.throws(() => assertSubmissionRevision(submission(A1), uploaded, null),
    /STALE_SUBMISSION_FORM_STRUCTURE/);
});

test("another form's cache does not count", () => {
  assert.throws(() => assertSubmissionRevision(submission(A1), formDocument(R0), cache(A1, `f_${"c".repeat(32)}`)),
    /STALE_SUBMISSION_FORM_REVISION/);
});

test("older apps and older form documents keep the exact revision check", () => {
  const legacy = normalizeSubmissionRequest(request({ formRevision: R0 }));
  assert.equal(assertSubmissionRevision(legacy, formDocument(R0), cache(A1)), true);
  assert.throws(() => assertSubmissionRevision(legacy, formDocument(A1), null), /STALE_SUBMISSION_FORM_REVISION/);

  const { structureRevision, ...oldDocument } = formDocument(R0);
  assert.ok(structureRevision);
  assert.equal(assertSubmissionRevision(submission(R0), oldDocument, cache(A1)), true);
});

function fakeFirestore(seed) {
  const documents = new Map(Object.entries(seed));
  const snapshot = (path, value) => ({
    id: path.split("/").at(-1),
    exists: value !== undefined,
    data: () => value,
    get: (field) => value?.[field]
  });
  function reference(path) {
    return {
      path,
      collection: (name) => collection(`${path}/${name}`),
      get: async () => snapshot(path, documents.get(path))
    };
  }
  function collection(path) {
    return {
      doc: (id) => reference(`${path}/${id}`),
      async get() {
        const prefix = `${path}/`;
        return {
          docs: [...documents.entries()]
            .filter(([key]) => key.startsWith(prefix) && !key.slice(prefix.length).includes("/"))
            .map(([key, value]) => snapshot(key, value))
        };
      }
    };
  }
  return {
    documents,
    collection,
    runTransaction: (handler) => handler({
      get: (ref) => ref.get(),
      set: (ref, value) => documents.set(ref.path, value),
      create: (ref, value) => {
        if (documents.has(ref.path)) throw new Error("ALREADY_EXISTS");
        documents.set(ref.path, value);
      }
    })
  };
}

test("submit flow: two saves on one screen pass, a stale second device is told why", async () => {
  const published = { ...formDocument(R0), storageMode: "inline", chunkCount: 0 };
  const firestore = fakeFirestore({
    [`publicForms/${FORM_KEY}`]: published,
    "systemConfig/submissions": { enabled: true }
  });
  let clock = new Date(A1);
  const service = createSubmissionService({ firestore, serverTimestamp: () => "ts", now: () => clock });
  const structureRevision = published.structureRevision;

  const first = await service.submit(request({ idempotencyKey: "first-save-aaaaaaaaaaaa", structureRevision }));
  assert.equal(first.created, true);
  assert.equal(first.status.acceptedAt, A1);

  // 동기화가 오늘 저장값을 접수 시각으로 남깁니다(게시는 아직 전).
  firestore.documents.set(
    `dailyMeasurementCaches/${dailyMeasurementCacheId(FORM_KEY, A1)}`,
    { formKey: FORM_KEY, sheetName: SHEET, sourceRevision: A1 }
  );

  clock = new Date("2026-12-21T02:05:00.000Z");
  const second = await service.submit(request({
    idempotencyKey: "second-save-aaaaaaaaaaa",
    formRevision: A1,
    structureRevision,
    measurements: measurements(["24.0", "12"])
  }));
  assert.equal(second.created, true);

  await assert.rejects(service.submit(request({
    idempotencyKey: "other-device-aaaaaaaaaa",
    formRevision: R0,
    structureRevision
  })), /STALE_SUBMISSION_FORM_REVISION/);
});
