"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const { createPublisher, formKeyForSheet, PRODUCTION_SPREADSHEET_ID } = require("../lib/publisher");

function fakeFirestore(seed = {}) {
  const documents = new Map(Object.entries(seed));
  function snapshot(value) {
    return {
      exists: value !== undefined,
      data: () => value,
      get: (field) => value?.[field]
    };
  }
  function reference(path) {
    return {
      path,
      collection(name) {
        return collection(`${path}/${name}`);
      },
      async get() {
        return snapshot(documents.get(path));
      },
      async set(value) {
        documents.set(path, value);
      },
      async delete() {
        documents.delete(path);
      }
    };
  }
  function collection(path) {
    return {
      doc: (id) => reference(`${path}/${id}`),
      async get() {
        const prefix = `${path}/`;
        const docs = [...documents.entries()]
          .filter(([key]) => key.startsWith(prefix) && !key.slice(prefix.length).includes("/"))
          .map(([key, value]) => ({ id: key.slice(prefix.length), ref: reference(key), ...snapshot(value) }));
        return { docs };
      }
    };
  }
  return {
    documents,
    collection,
    async runTransaction(handler) {
      return handler({
        get: (ref) => ref.get(),
        set: (ref, value) => documents.set(ref.path, value)
      });
    }
  };
}

const SOURCE_ROWS = [{
  uniqueId: "A-1",
  location: "기계실",
  item: "압력",
  value: "10",
  unit: "bar",
  validation: null,
  recentInfo: null
}];

// snapshotRevision이 있으면 새 GAS(getFormSnapshot 지원), 없으면 예전 GAS처럼 모르는 action 오류를 냅니다.
function fakeGas(sheetName, { snapshotRevision = null } = {}) {
  const actions = [];
  const fetchImpl = async (url) => {
    const action = new URL(url).searchParams.get("action");
    actions.push(action);
    let payload;
    if (action === "getFormList") {
      payload = [{ sheetName, spreadsheetId: PRODUCTION_SPREADSHEET_ID, lastModifiedDate: "2026-08-23T01:02:03.000Z" }];
    } else if (action === "getFormSnapshot") {
      payload = snapshotRevision
        ? { sheetName, lastModifiedDate: snapshotRevision, rows: SOURCE_ROWS }
        : { error: `알 수 없는 action: ${action} ` };
    } else {
      payload = SOURCE_ROWS;
    }
    return { ok: true, json: async () => payload };
  };
  return { actions, fetchImpl };
}

test("event publish advances the form and public list together", async () => {
  const sheetName = "일일점검표";
  const formKey = formKeyForSheet(sheetName);
  const firestore = fakeFirestore();
  const { actions, fetchImpl } = fakeGas(sheetName);
  const publisher = createPublisher({
    firestore,
    fetchImpl,
    serverTimestamp: () => "SERVER_TIMESTAMP",
    logger: { info() {}, error() {} }
  });

  const result = await publisher.publishFormAndList({ sheetName });
  const form = firestore.documents.get(`publicForms/${formKey}`);
  const list = firestore.documents.get("publicCache/formList");
  assert.equal(result.form.status, "published");
  assert.equal(form.sourceRevision, "2026-08-23T01:02:03.000Z");
  assert.equal(list.items[0].lastModifiedDate, form.sourceRevision);
  assert.equal(list.items[0].formKey, form.formKey);
  assert.deepEqual(actions, ["getFormList", "getFormSnapshot", "getFormDataForWeb"]);
});

test("form rows and their revision come from one GAS snapshot when available", async () => {
  const sheetName = "일일점검표";
  const formKey = formKeyForSheet(sheetName);
  const firestore = fakeFirestore();
  // 목록을 읽은 뒤 저장이 끼어들어, 행을 읽은 순간의 수정일이 목록보다 새것인 경우
  const snapshotRevision = "2026-08-23T01:05:00.000Z";
  const { actions, fetchImpl } = fakeGas(sheetName, { snapshotRevision });
  const publisher = createPublisher({
    firestore,
    fetchImpl,
    serverTimestamp: () => "SERVER_TIMESTAMP",
    logger: { info() {}, error() {} }
  });

  await publisher.publishFormAndList({ sheetName });
  const form = firestore.documents.get(`publicForms/${formKey}`);
  const list = firestore.documents.get("publicCache/formList");
  assert.equal(form.sourceRevision, snapshotRevision);
  assert.equal(list.items[0].lastModifiedDate, snapshotRevision);
  assert.deepEqual(actions, ["getFormList", "getFormSnapshot"]);
});

test("a renamed form replaces its old name in the public list right away", async () => {
  const oldName = "노포전기분소-변전설비 일일점검(24KV)_노포변전소_12578637";
  const newName = "노포24";
  const oldKey = formKeyForSheet(oldName);
  const firestore = fakeFirestore({
    "publicCache/formList": {
      schemaVersion: 1,
      items: [{ formKey: oldKey, sheetName: oldName, displayName: oldName, lastModifiedDate: "2026-08-23T01:02:03.000Z" }]
    }
  });
  // GAS 목록에는 이미 새 이름만 있습니다.
  const { fetchImpl } = fakeGas(newName, { snapshotRevision: "2026-08-23T01:02:03.000Z" });
  const publisher = createPublisher({
    firestore,
    fetchImpl,
    serverTimestamp: () => "SERVER_TIMESTAMP",
    logger: { info() {}, error() {} }
  });

  await publisher.publishFormAndList({ sheetName: newName });
  const list = firestore.documents.get("publicCache/formList");
  assert.deepEqual(list.items.map((item) => item.sheetName), [newName]);
  assert.equal(list.itemCount, 1);
});
