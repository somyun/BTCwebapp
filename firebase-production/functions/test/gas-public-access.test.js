"use strict";

// 로그인 없이 열려 있는 GAS doGet이 등록된 양식만 내보내는지, 실제 Code.js를 가짜 시트로 실행해 확인합니다.
const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const vm = require("node:vm");

const SOURCE = fs.readFileSync(path.join(__dirname, "../../../apps-script/Code.js"), "utf8");
const TARGET_ID = "19rgzRnTQtOwwW7Ts5NbBuItNey94dAZsEnO7Tk0cm6s";
const REVISION = "2026-12-20T01:00:00.000Z";

function loadGas(formNames = ["호포24", "율리24"]) {
  const opened = [];
  const formRows = formNames.map((name) => [name, TARGET_ID, new Date(REVISION)]);
  const sheets = new Set([...formNames, "FormList", "FCM_Logs", "FCM_Tokens", "DB", "피벗"]);
  const spreadsheet = {
    getSheetByName(name) {
      if (!sheets.has(name)) return null;
      return {
        getLastRow: () => name === "FormList" ? formRows.length + 1 : 1,
        getRange: () => ({ getValues: () => formRows }),
        copyTo: () => ({ setName() {} })
      };
    }
  };
  const output = (text) => ({ text, setMimeType() { return this; } });
  const context = vm.createContext({
    console: { log() {}, error() {}, warn() {} },
    Date,
    ContentService: { MimeType: { JSON: "json" }, createTextOutput: output },
    SpreadsheetApp: {
      openById(id) { opened.push(id); return spreadsheet; },
      create: () => ({
        getId: () => "temp", setActiveSheet() {}, moveActiveSheet() {}, getSheetByName: () => null
      }),
      flush() {}
    },
    ScriptApp: { getOAuthToken: () => "test" },
    UrlFetchApp: {
      fetch: () => ({
        getResponseCode: () => 200,
        getBlob: () => ({ setName() { return this; }, getBytes: () => [1] })
      })
    },
    Utilities: { base64Encode: () => "AQ==", sleep() {} },
    DriveApp: { getFileById: () => ({ setTrashed() {} }) }
  });
  vm.runInContext(SOURCE, context);
  return { opened, get: (parameter) => JSON.parse(context.doGet({ parameter }).text) };
}

test("registered forms are still served", () => {
  const { get } = loadGas();
  assert.equal(get({ action: "getFormList" }).length, 2);
  assert.deepEqual(get({ action: "getFormDataForWeb", sheetName: "호포24" }), []);
  assert.equal(get({ action: "getFormDataForWeb", sheetName: "호포24".normalize("NFD") }).error, undefined);
  const snapshot = get({ action: "getFormSnapshot", sheetName: "율리24" });
  assert.equal(snapshot.lastModifiedDate, REVISION);
});

test("form workbook download works for Firebase and AutoHotkey requests", () => {
  const { get } = loadGas();
  const base = { fileId: TARGET_ID, sheetName: "호포24", filename: "호포24.xlsx" };
  assert.equal(get(base).base64, "AQ==");
  assert.equal(get({ ...base, expectedRevision: REVISION }).sourceRevision, REVISION);
});

test("a newly registered form is allowed without a code change", () => {
  const { get } = loadGas(["새양식"]);
  assert.equal(get({ action: "getFormDataForWeb", sheetName: "새양식" }).error, undefined);
});

test("internal and unknown tabs are refused, even if listed in FormList", () => {
  for (const { get } of [loadGas(), loadGas(["호포24", "FCM_Logs"])]) {
    for (const sheetName of ["FCM_Logs", "fcm_logs", "FCM_Tokens", "FormList", "DB", "피벗", "없는탭", "", undefined]) {
      for (const action of ["getFormDataForWeb", "getFormSnapshot", "getMeasurements"]) {
        assert.equal(get({ action, sheetName }).error, "SHEET_NOT_ALLOWED", `${action} ${sheetName}`);
      }
      if (sheetName) assert.equal(get({ fileId: TARGET_ID, sheetName }).error, "SHEET_NOT_ALLOWED");
    }
  }
});

test("other spreadsheets are refused without being opened", () => {
  const { get, opened } = loadGas();
  assert.equal(get({ fileId: "other-file", sheetName: "호포24" }).error, "FILE_NOT_ALLOWED");
  assert.deepEqual(opened, []);
});
