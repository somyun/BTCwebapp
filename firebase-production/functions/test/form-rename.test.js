"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const { createFormRenameService } = require("../lib/form-rename");
const { formKeyForSheet } = require("../lib/publisher");
const { createFormPublishQueue } = require("../lib/form-publish-jobs");

function fakeFirestore(seed = {}) {
  const documents = new Map(Object.entries(seed));
  function snapshot(path, value) {
    return {
      id: path.split("/").at(-1),
      exists: value !== undefined,
      data: () => value,
      get: (field) => value?.[field],
      ref: reference(path)
    };
  }
  function reference(path) {
    return {
      path,
      id: path.split("/").at(-1),
      collection: (name) => collection(`${path}/${name}`),
      async get() { return snapshot(path, documents.get(path)); },
      async set(value) { documents.set(path, value); },
      async update(patch) {
        if (!documents.has(path)) throw new Error("NOT_FOUND");
        documents.set(path, { ...documents.get(path), ...patch });
      },
      async delete() { documents.delete(path); }
    };
  }
  function children(path) {
    const prefix = `${path}/`;
    return [...documents.entries()]
      .filter(([key]) => key.startsWith(prefix) && !key.slice(prefix.length).includes("/"))
      .map(([key, value]) => snapshot(key, value));
  }
  function collection(path) {
    return {
      doc: (id) => reference(`${path}/${id}`),
      async get() { return { docs: children(path) }; },
      where(field, op, value) {
        assert.equal(op, "==");
        return { async get() { return { docs: children(path).filter((doc) => doc.get(field) === value) }; } };
      }
    };
  }
  return {
    documents,
    collection,
    async runTransaction(handler) {
      return handler({
        get: (ref) => ref.get(),
        set: (ref, value) => documents.set(ref.path, value),
        create(ref, value) {
          if (documents.has(ref.path)) throw new Error("ALREADY_EXISTS");
          documents.set(ref.path, value);
        }
      });
    }
  };
}

function fakeBucket() {
  const deleted = [];
  return { name: "bucket", deleted, file: (path) => ({ async delete() { deleted.push(path); } }) };
}

const OLD = "노포전기분소-변전설비 일일점검(24KV)_노포변전소_12578637";
const NEW = "노포24";
const OLD_KEY = formKeyForSheet(OLD);
const NEW_KEY = formKeyForSheet(NEW);
const NOW = new Date("2026-12-22T03:00:00.000Z");

function seed() {
  return {
    [`publicForms/${OLD_KEY}`]: { formKey: OLD_KEY, sheetName: OLD },
    [`publicForms/${OLD_KEY}/chunks/c0`]: { rows: [] },
    [`publicForms/${OLD_KEY}/revisions/r1`]: { revision: 1 },
    [`publicForms/${OLD_KEY}/revisions/r1/chunks/c0`]: { rows: [] },
    [`publicForms/${NEW_KEY}`]: { formKey: NEW_KEY, sheetName: NEW },
    [`xlsxExports/${OLD_KEY}`]: { formKey: OLD_KEY, sheetName: OLD, storagePath: "xlsx-cache/old/r1.xlsx" },
    [`xlsxExports/${OLD_KEY}/revisions/r1`]: { storagePath: "xlsx-cache/old/r1.xlsx", status: "ready" },
    [`xlsxExportJobs/${OLD_KEY}_r1`]: { formKey: OLD_KEY, sheetName: OLD, status: "ready" },
    [`xlsxExportJobs/${OLD_KEY}_r2`]: { formKey: OLD_KEY, sheetName: OLD, status: "processing" },
    [`dailyMeasurementCaches/${OLD_KEY}_2026-12-22`]: {
      schemaVersion: 1, formKey: OLD_KEY, sheetName: OLD, cacheDate: "2026-12-22",
      sourceRevision: "2026-12-22T01:00:00.000Z", measurementCount: 1,
      measurements: [{ uniqueId: "A-1", location: "L", item: "I", value: "1", unit: "V" }]
    },
    "measurementSubmissions/s1": {
      formKey: OLD_KEY, sheetName: OLD, status: "synced", dailyCacheId: `${OLD_KEY}_2026-12-22`
    },
    "measurementSubmissions/s2": { formKey: "f_other", sheetName: "호포24", status: "synced" },
    "formPublishJobs/old-done": { sheetName: OLD, status: "published" },
    "publicCache/formRenames": {
      schemaVersion: 1, itemCount: 1,
      items: [{ from: "아주옛날", to: "옛날", fromKey: "f_a", toKey: "f_b", renamedAt: "2026-01-01T00:00:00.000Z" }]
    }
  };
}

test("renaming moves or removes every server trace of the old name", async () => {
  const firestore = fakeFirestore(seed());
  const bucket = fakeBucket();
  const service = createFormRenameService({
    firestore, bucket, serverTimestamp: () => "TS", now: () => NOW, logger: { info() {} }
  });

  const result = await service.completeRename({ from: OLD, to: NEW });
  const docs = firestore.documents;

  assert.equal(result.movedDailyCacheCount, 1);
  assert.equal(result.renamedSubmissionCount, 1);
  assert.equal(result.deletedPublicForm, true);
  assert.equal(result.deletedXlsxExport, true);

  for (const key of docs.keys()) {
    if (key === `xlsxExportJobs/${OLD_KEY}_r2`) continue; // 진행 중인 작업은 남겨 둡니다.
    assert.ok(!key.includes(OLD_KEY), `old key left at ${key}`);
    assert.ok(!JSON.stringify(docs.get(key)).includes(OLD) || key === "publicCache/formRenames",
      `old name left at ${key}`);
  }
  assert.ok(docs.has(`publicForms/${NEW_KEY}`));
  assert.deepEqual(bucket.deleted.includes("xlsx-cache/old/r1.xlsx"), true);

  const moved = docs.get(`dailyMeasurementCaches/${NEW_KEY}_2026-12-22`);
  assert.equal(moved.formKey, NEW_KEY);
  assert.equal(moved.sheetName, NEW);
  assert.equal(moved.measurements[0].value, "1");

  const submission = docs.get("measurementSubmissions/s1");
  assert.equal(submission.sheetName, NEW);
  assert.equal(submission.formKey, NEW_KEY);
  assert.equal(submission.dailyCacheId, `${NEW_KEY}_2026-12-22`);
  assert.equal(docs.get("measurementSubmissions/s2").sheetName, "호포24");

  const renames = docs.get("publicCache/formRenames");
  assert.equal(renames.itemCount, 1, "entries older than 90 days are pruned");
  assert.deepEqual(renames.items[0], {
    from: OLD, to: NEW, fromKey: OLD_KEY, toKey: NEW_KEY, renamedAt: NOW.toISOString()
  });

  const again = await service.completeRename({ from: OLD, to: NEW });
  assert.equal(again.movedDailyCacheCount, 0);
  assert.equal(docs.get("publicCache/formRenames").itemCount, 1, "repeating is safe");
});

test("a value saved under the new name is kept over the old cache", async () => {
  const data = seed();
  data[`dailyMeasurementCaches/${NEW_KEY}_2026-12-22`] = { formKey: NEW_KEY, sheetName: NEW, cacheDate: "2026-12-22", marker: "new" };
  const firestore = fakeFirestore(data);
  const service = createFormRenameService({
    firestore, bucket: fakeBucket(), serverTimestamp: () => "TS", now: () => NOW, logger: { info() {} }
  });
  await service.completeRename({ from: OLD, to: NEW });
  assert.equal(firestore.documents.get(`dailyMeasurementCaches/${NEW_KEY}_2026-12-22`).marker, "new");
  assert.ok(!firestore.documents.has(`dailyMeasurementCaches/${OLD_KEY}_2026-12-22`));
});

test("daily cleanup removes XLSX caches of forms that left the list", async () => {
  const data = seed();
  data["publicCache/formList"] = { items: [{ formKey: NEW_KEY, sheetName: NEW }] };
  data[`xlsxExports/${NEW_KEY}`] = { formKey: NEW_KEY, storagePath: "xlsx-cache/new/r1.xlsx" };
  const firestore = fakeFirestore(data);
  const bucket = fakeBucket();
  const service = createFormRenameService({
    firestore, bucket, serverTimestamp: () => "TS", now: () => NOW, logger: { info() {} }
  });
  assert.deepEqual(await service.deleteOrphanedXlsxExports(), { deletedCount: 1 });
  assert.ok(!firestore.documents.has(`xlsxExports/${OLD_KEY}`));
  assert.ok(firestore.documents.has(`xlsxExports/${NEW_KEY}`));
  assert.ok(!bucket.deleted.includes("xlsx-cache/new/r1.xlsx"));
});

test("a rename publish job runs the cleanup before it is marked published", async () => {
  const firestore = fakeFirestore();
  const calls = [];
  const queue = createFormPublishQueue({
    firestore,
    publisher: { async publishFormAndList({ sheetName }) { calls.push(`publish:${sheetName}`); return {}; } },
    formRename: { async completeRename({ from, to }) { calls.push(`rename:${from}>${to}`); return { ok: true }; } },
    serverTimestamp: () => "TS",
    logger: { info() {}, error() {}, warn() {} }
  });
  const job = await queue.enqueue({ sheetName: NEW, renamedFrom: OLD, source: "gas-rename", eventId: "e1" });
  const result = await queue.process(job.jobId);
  assert.deepEqual(calls, [`publish:${NEW}`, `rename:${OLD}>${NEW}`]);
  assert.equal(result.status, "published");
  assert.deepEqual(result.result.rename, { ok: true });
});
