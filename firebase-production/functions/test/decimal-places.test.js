"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const { normalizeSubmissionRequest } = require("../lib/submission");
const { buildSheetsBatchUpdate } = require("../lib/sheets-sync");
const { PRODUCTION_SPREADSHEET_ID } = require("../lib/publisher");

function request(measurements) {
  return {
    schemaVersion: 1,
    idempotencyKey: "abcdefghijklmnopqrstuvwxyz",
    formKey: `f_${"a".repeat(32)}`,
    sheetName: "율리24",
    formRevision: "2026-12-20T01:00:00.000Z",
    measurements
  };
}

const baseMeasurement = { uniqueId: "739219", location: "24KV SIS", item: "수전점 전압", value: "23.8", unit: "kV" };

test("submission keeps per-device decimal places and omits them when absent", () => {
  const withPlaces = normalizeSubmissionRequest(request([{ ...baseMeasurement, decimalPlaces: 2 }]));
  assert.equal(withPlaces.measurements[0].decimalPlaces, 2);

  const without = normalizeSubmissionRequest(request([baseMeasurement]));
  assert.equal("decimalPlaces" in without.measurements[0], false);

  const legacyHash = normalizeSubmissionRequest(request([{ ...baseMeasurement, decimalPlaces: null }])).requestHash;
  assert.equal(legacyHash, without.requestHash);
});

test("submission rejects invalid decimal places", () => {
  for (const decimalPlaces of [-1, 1.5, 11, "2"]) {
    assert.throws(
      () => normalizeSubmissionRequest(request([{ ...baseMeasurement, decimalPlaces }])),
      /INVALID_MEASUREMENT_DECIMAL_PLACES/
    );
  }
});

function batch(measurement, sheetDecimalPlaces) {
  return buildSheetsBatchUpdate({
    sheetName: "율리24",
    measurements: [measurement],
    // C..J: 측정지점, 측정위치, 내역, 측정값, 단위, 코드, 텍스트, 소수점
    sheetRows: [["739219", "24KV SIS", "수전점 전압", "", "kV", "OK", "", sheetDecimalPlaces]],
    formListRows: [["율리24", PRODUCTION_SPREADSHEET_ID, ""]],
    revision: "2026-12-20T01:00:00.000Z"
  });
}

test("sheets sync prefers per-device decimal places over the form column", () => {
  assert.equal(batch({ ...baseMeasurement, decimalPlaces: 3 }, "2").data[0].values[0][0], "23.800");
  assert.equal(batch({ ...baseMeasurement, decimalPlaces: 0 }, "2").data[0].values[0][0], "24");
});

test("sheets sync falls back to the form column, then to the raw value", () => {
  assert.equal(batch(baseMeasurement, "2").data[0].values[0][0], "23.80");
  assert.equal(batch(baseMeasurement, "").data[0].values[0][0], "23.8");
});
