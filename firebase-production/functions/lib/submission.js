"use strict";

const { dailyMeasurementCacheId, hashCanonical } = require("./publisher");
const { revisionTime, sameRevision } = require("./revisions");

const SUBMISSION_SCHEMA_VERSION = 1;
const MAX_MEASUREMENTS = 250;
const MAX_REQUEST_BYTES = 128 * 1024;
const IDEMPOTENCY_KEY_PATTERN = /^[A-Za-z0-9_-]{20,80}$/;
const FORM_KEY_PATTERN = /^f_[a-f0-9]{32}$/;
const NUMERIC_VALUE_PATTERN = /^-?(?:\d+|\d*\.\d+)$/;
const RATE_LIMIT_PER_MINUTE = 12;
const MAX_DECIMAL_PLACES = 10;
const STRUCTURE_REVISION_PATTERN = /^s_[a-f0-9]{32}$/;

function requiredString(value, fieldName, maxLength = 200) {
  const normalized = String(value ?? "").trim().normalize("NFC");
  if (!normalized || normalized.length > maxLength) {
    throw new Error(`INVALID_${fieldName.toUpperCase()}`);
  }
  return normalized;
}

function optionalString(value, maxLength = 200) {
  if (value === null || value === undefined) return "";
  const normalized = String(value).normalize("NFC");
  if (normalized.length > maxLength) throw new Error("INVALID_OPTIONAL_STRING");
  return normalized;
}

function normalizeRevision(value) {
  const text = requiredString(value, "formRevision", 100);
  const timestamp = Date.parse(text);
  if (!Number.isFinite(timestamp)) throw new Error("INVALID_FORM_REVISION");
  return new Date(timestamp).toISOString();
}

function measurementIdentity(measurement) {
  if (measurement.uniqueId) return `id:${measurement.uniqueId}`;
  return `pair:${measurement.location.toLocaleLowerCase("ko-KR")}|${measurement.item.toLocaleLowerCase("ko-KR")}`;
}

function normalizeMeasurement(entry) {
  if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
    throw new Error("INVALID_MEASUREMENT");
  }
  const value = optionalString(entry.value, 32).trim();
  if (value && !NUMERIC_VALUE_PATTERN.test(value)) throw new Error("INVALID_MEASUREMENT_VALUE");
  const measurement = {
    uniqueId: optionalString(entry.uniqueId, 120).trim(),
    location: requiredString(entry.location, "measurementLocation", 200),
    item: requiredString(entry.item, "measurementItem", 200),
    value,
    unit: optionalString(entry.unit, 80).trim()
  };
  // Optional per-device decimal places. Omitted (not null) when absent so requests
  // from older clients keep the same requestHash.
  const decimalPlaces = normalizeDecimalPlaces(entry.decimalPlaces);
  if (decimalPlaces !== null) measurement.decimalPlaces = decimalPlaces;
  return measurement;
}

function normalizeDecimalPlaces(value) {
  if (value === null || value === undefined || value === "") return null;
  if (!Number.isInteger(value) || value < 0 || value > MAX_DECIMAL_PLACES) {
    throw new Error("INVALID_MEASUREMENT_DECIMAL_PLACES");
  }
  return value;
}

function normalizeSubmissionRequest(payload) {
  if (!payload || typeof payload !== "object" || Array.isArray(payload)) {
    throw new Error("INVALID_SUBMISSION_REQUEST");
  }
  if (payload.schemaVersion !== SUBMISSION_SCHEMA_VERSION) {
    throw new Error("UNSUPPORTED_SUBMISSION_SCHEMA");
  }
  const idempotencyKey = requiredString(payload.idempotencyKey, "idempotencyKey", 80);
  if (!IDEMPOTENCY_KEY_PATTERN.test(idempotencyKey)) throw new Error("INVALID_IDEMPOTENCY_KEY");
  const formKey = requiredString(payload.formKey, "formKey", 34);
  if (!FORM_KEY_PATTERN.test(formKey)) throw new Error("INVALID_FORM_KEY");
  if (!Array.isArray(payload.measurements) || !payload.measurements.length ||
      payload.measurements.length > MAX_MEASUREMENTS) {
    throw new Error("INVALID_MEASUREMENT_COUNT");
  }

  const measurements = payload.measurements.map(normalizeMeasurement);
  const identities = new Set();
  for (const measurement of measurements) {
    const identity = measurementIdentity(measurement);
    if (identities.has(identity)) throw new Error("DUPLICATE_MEASUREMENT");
    identities.add(identity);
  }

  const normalized = {
    schemaVersion: SUBMISSION_SCHEMA_VERSION,
    idempotencyKey,
    formKey,
    sheetName: requiredString(payload.sheetName, "sheetName", 100),
    formRevision: normalizeRevision(payload.formRevision),
    measurements
  };
  // 새 앱은 양식 구조 버전을 함께 보냅니다. 예전 앱 요청은 필드가 없어 requestHash가 그대로입니다.
  if (payload.structureRevision !== undefined && payload.structureRevision !== null) {
    const structureRevision = requiredString(payload.structureRevision, "structureRevision", 40);
    if (!STRUCTURE_REVISION_PATTERN.test(structureRevision)) throw new Error("INVALID_STRUCTURE_REVISION");
    normalized.structureRevision = structureRevision;
  }
  return {
    ...normalized,
    requestHash: hashCanonical(normalized)
  };
}

function normalizePublishedRow(entry) {
  return {
    uniqueId: optionalString(entry?.uniqueId, 120).trim(),
    location: requiredString(entry?.location, "publishedLocation", 200),
    item: requiredString(entry?.item, "publishedItem", 200),
    unit: optionalString(entry?.unit, 80).trim()
  };
}

function validateAgainstPublishedForm(submission, formDocument, rows) {
  if (!formDocument || formDocument.formKey !== submission.formKey ||
      formDocument.sheetName !== submission.sheetName) {
    throw new Error("PUBLISHED_FORM_IDENTITY_MISMATCH");
  }
  if (!Array.isArray(rows) || rows.length !== submission.measurements.length ||
      formDocument.rowCount !== rows.length) {
    throw new Error("SUBMISSION_ROW_COUNT_MISMATCH");
  }

  const publishedByIdentity = new Map();
  rows.map(normalizePublishedRow).forEach((published) => {
    const identity = measurementIdentity(published);
    if (publishedByIdentity.has(identity)) throw new Error("DUPLICATE_PUBLISHED_ROW");
    publishedByIdentity.set(identity, published);
  });
  for (const measurement of submission.measurements) {
    const published = publishedByIdentity.get(measurementIdentity(measurement));
    if (!published || published.uniqueId !== measurement.uniqueId ||
        published.location !== measurement.location ||
        published.item !== measurement.item ||
        published.unit !== measurement.unit) {
      throw new Error("SUBMISSION_ROW_IDENTITY_MISMATCH");
    }
  }
  return true;
}

// 지금 서버에서 이 양식의 값이 마지막으로 바뀐 시각: 게시된 양식 날짜와 오늘 저장값 날짜 중 늦은 쪽.
// 앱도 양식을 열 때 같은 두 날짜로 기준 날짜를 정하고, 저장에 성공하면 접수 시각으로 바꿉니다.
function currentBaseRevision(formDocument, dailyCache) {
  const formTime = revisionTime(formDocument?.sourceRevision);
  const cacheTime = dailyCache && dailyCache.formKey === formDocument?.formKey
    ? revisionTime(dailyCache.sourceRevision)
    : NaN;
  const times = [formTime, cacheTime].filter(Number.isFinite);
  return times.length ? Math.max(...times) : NaN;
}

// 저장 요청이 지금 양식과 맞는지 확인합니다.
// - 구조 버전이 다르면: 그사이 양식이 새로 업로드됨 → STALE_SUBMISSION_FORM_STRUCTURE
// - 기준 날짜가 다르면: 다른 기기에서 먼저 저장함 → STALE_SUBMISSION_FORM_REVISION
//   (같은 기기에서 연달아 저장하는 것은 앱이 기준 날짜를 접수 시각으로 바꾸므로 통과합니다.)
// 구조 버전을 보내지 않는 예전 앱은 예전처럼 게시된 양식 날짜와 정확히 같아야 합니다.
function assertSubmissionRevision(submission, formDocument, dailyCache) {
  const publishedStructure = formDocument?.structureRevision;
  if (submission.structureRevision && publishedStructure) {
    if (submission.structureRevision !== publishedStructure) {
      throw new Error("STALE_SUBMISSION_FORM_STRUCTURE");
    }
    const base = currentBaseRevision(formDocument, dailyCache);
    // 날짜 셀을 거치며 밀리초가 조금 어긋날 수 있어 1초 안쪽은 같은 기준으로 봅니다(revisions.js).
    if (!Number.isFinite(base) || !sameRevision(submission.formRevision, new Date(base).toISOString())) {
      throw new Error("STALE_SUBMISSION_FORM_REVISION");
    }
    return true;
  }
  const sourceTimestamp = revisionTime(formDocument?.sourceRevision);
  if (!Number.isFinite(sourceTimestamp) || new Date(sourceTimestamp).toISOString() !== submission.formRevision) {
    throw new Error("STALE_SUBMISSION_FORM_REVISION");
  }
  return true;
}

async function loadTodayMeasurementCache(firestore, formKey, date) {
  const snapshot = await firestore.collection("dailyMeasurementCaches")
    .doc(dailyMeasurementCacheId(formKey, date.toISOString()))
    .get();
  return snapshot.exists ? snapshot.data() : null;
}

async function loadPublishedForm(firestore, formKey) {
  const reference = firestore.collection("publicForms").doc(formKey);
  const snapshot = await reference.get();
  if (!snapshot.exists) throw new Error("PUBLISHED_FORM_NOT_FOUND");
  const document = snapshot.data();
  let rows;
  if (document.storageMode === "inline") {
    rows = document.rows;
  } else if (document.storageMode === "chunked") {
    // 게시기는 큰 양식을 revisions/{activeRevisionId}/chunks 아래에 씁니다(앱도 같은 곳을 읽습니다).
    const chunkCollection = document.activeRevisionId
      ? reference.collection("revisions").doc(document.activeRevisionId).collection("chunks")
      : reference.collection("chunks");
    const chunks = (await chunkCollection.get()).docs
      .map((entry) => entry.data())
      .sort((left, right) => left.index - right.index);
    if (chunks.length !== document.chunkCount ||
        chunks.some((chunk) => chunk.contentHash !== document.contentHash)) {
      throw new Error("PUBLISHED_FORM_CHUNK_MISMATCH");
    }
    rows = chunks.flatMap((chunk) => chunk.rows);
  } else {
    throw new Error("INVALID_PUBLISHED_FORM_STORAGE_MODE");
  }
  if (!Array.isArray(rows) || rows.length !== document.rowCount) {
    throw new Error("PUBLISHED_FORM_ROW_COUNT_MISMATCH");
  }
  return { document, rows };
}

function timestampToIso(value) {
  if (!value) return null;
  if (typeof value.toDate === "function") return value.toDate().toISOString();
  const timestamp = Date.parse(value);
  return Number.isFinite(timestamp) ? new Date(timestamp).toISOString() : null;
}

// 저장 한 건이 지금 어디까지 왔는지 하나로 알려 줍니다. 앱은 이것만 따라갑니다.
//   accepted → cached(오늘 저장값 반영, 저장 완료 안내) → synced(Google Sheets 반영) → complete(엑셀 준비)
// 일시 오류로 다시 시도 중이면 실패로 보지 않고 직전 단계에 머뭅니다(retrying: true).
function submissionStage(data) {
  if (data.status === "failed" && !data.retryable) return "failed";
  if (data.status === "synced") return data.xlsxStatus === "ready" ? "complete" : "synced";
  if (data.cachedAt) return "cached";
  return "accepted";
}

function publicXlsx(data) {
  if (data.xlsxStatus !== "ready" || !data.xlsxDownloadUrl) return null;
  return {
    filename: data.xlsxFilename || null,
    revision: data.xlsxRevision || null,
    size: Number(data.xlsxSize || 0),
    downloadUrl: data.xlsxDownloadUrl
  };
}

function publicSubmissionStatus(id, data) {
  return {
    id,
    stage: submissionStage(data),
    retrying: data.status === "failed" && Boolean(data.retryable),
    status: data.status,
    sheetName: data.sheetName,
    formKey: data.formKey,
    acceptedAt: data.acceptedAt || timestampToIso(data.createdAt),
    cachedAt: timestampToIso(data.cachedAt),
    syncStartedAt: timestampToIso(data.syncStartedAt),
    syncedAt: timestampToIso(data.syncedAt),
    failedAt: timestampToIso(data.failedAt),
    attemptCount: Number(data.attemptCount || 0),
    retryable: Boolean(data.retryable),
    errorCode: data.errorCode || null,
    dailyCacheDate: data.dailyCacheDate || null,
    sourceRevisionAfterCache: data.sourceRevisionAfterCache || null,
    sourceRevisionAfterSync: data.sourceRevisionAfterSync || null,
    xlsxStatus: data.xlsxStatus || null,
    xlsxJobId: data.xlsxJobId || null,
    xlsxErrorCode: data.xlsxErrorCode || null,
    xlsx: publicXlsx(data),
    formPublishStatus: data.formPublishStatus || null,
    updatedCellCount: Number(data.updatedCellCount || 0)
  };
}

function minuteBucket(date) {
  return date.toISOString().slice(0, 16).replace(/[-:T]/g, "");
}

function createSubmissionService({ firestore, serverTimestamp, now = () => new Date() }) {
  if (!firestore || typeof firestore.runTransaction !== "function") throw new Error("FIRESTORE_REQUIRED");
  if (typeof serverTimestamp !== "function") throw new Error("SERVER_TIMESTAMP_REQUIRED");

  async function submit(payload) {
    const submission = normalizeSubmissionRequest(payload);
    const submissionRef = firestore.collection("measurementSubmissions").doc(submission.idempotencyKey);
    const existingSnapshot = await submissionRef.get();
    if (existingSnapshot.exists) {
      const existingData = existingSnapshot.data();
      if (existingData.requestHash !== submission.requestHash) throw new Error("IDEMPOTENCY_KEY_CONFLICT");
      return { created: false, status: publicSubmissionStatus(existingSnapshot.id, existingData) };
    }

    const acceptedDate = now();
    const [published, todayCache] = await Promise.all([
      loadPublishedForm(firestore, submission.formKey),
      loadTodayMeasurementCache(firestore, submission.formKey, acceptedDate)
    ]);
    validateAgainstPublishedForm(submission, published.document, published.rows);
    assertSubmissionRevision(submission, published.document, todayCache);

    const gateRef = firestore.collection("systemConfig").doc("submissions");
    const rateRef = firestore.collection("submissionRateLimits").doc(`minute_${minuteBucket(acceptedDate)}`);

    const result = await firestore.runTransaction(async (transaction) => {
      const existing = await transaction.get(submissionRef);
      if (existing.exists) {
        const data = existing.data();
        if (data.requestHash !== submission.requestHash) throw new Error("IDEMPOTENCY_KEY_CONFLICT");
        return { created: false, status: publicSubmissionStatus(existing.id, data) };
      }

      const gate = await transaction.get(gateRef);
      if (!gate.exists || gate.get("enabled") !== true) throw new Error("SUBMISSIONS_DISABLED");
      const allowedFormKeys = gate.get("allowedFormKeys");
      const allowedSheetNames = gate.get("allowedSheetNames");
      if (Array.isArray(allowedFormKeys) && allowedFormKeys.length > 0 &&
          !allowedFormKeys.includes(submission.formKey)) {
        throw new Error("SUBMISSION_FORM_NOT_ALLOWED");
      }
      if (Array.isArray(allowedSheetNames) && allowedSheetNames.length > 0 &&
          !allowedSheetNames.includes(submission.sheetName)) {
        throw new Error("SUBMISSION_FORM_NOT_ALLOWED");
      }
      const rate = await transaction.get(rateRef);
      const currentCount = rate.exists ? Number(rate.get("count") || 0) : 0;
      if (currentCount >= RATE_LIMIT_PER_MINUTE) throw new Error("SUBMISSION_RATE_LIMITED");

      const acceptedAt = acceptedDate.toISOString();
      const document = {
        schemaVersion: SUBMISSION_SCHEMA_VERSION,
        requestHash: submission.requestHash,
        formKey: submission.formKey,
        sheetName: submission.sheetName,
        formRevision: submission.formRevision,
        structureRevision: submission.structureRevision || null,
        measurements: submission.measurements,
        measurementCount: submission.measurements.length,
        status: "queued",
        attemptCount: 0,
        retryable: false,
        acceptedAt,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp()
      };
      transaction.create(submissionRef, document);
      transaction.set(rateRef, {
        count: currentCount + 1,
        window: minuteBucket(acceptedDate),
        updatedAt: serverTimestamp()
      });
      return { created: true, status: publicSubmissionStatus(submission.idempotencyKey, document) };
    });
    return result;
  }

  async function getStatus(idempotencyKey) {
    const id = requiredString(idempotencyKey, "idempotencyKey", 80);
    if (!IDEMPOTENCY_KEY_PATTERN.test(id)) throw new Error("INVALID_IDEMPOTENCY_KEY");
    const snapshot = await firestore.collection("measurementSubmissions").doc(id).get();
    if (!snapshot.exists) throw new Error("SUBMISSION_NOT_FOUND");
    return publicSubmissionStatus(snapshot.id, snapshot.data());
  }

  async function setGate(enabled, { allowedFormKeys = [], allowedSheetNames = [] } = {}) {
    if (!Array.isArray(allowedFormKeys) || !Array.isArray(allowedSheetNames)) {
      throw new Error("INVALID_SUBMISSION_ALLOWLIST");
    }
    const normalizedFormKeys = [...new Set(allowedFormKeys.map((value) =>
      requiredString(value, "allowedFormKey", 80)))];
    const normalizedSheetNames = [...new Set(allowedSheetNames.map((value) =>
      requiredString(value, "allowedSheetName", 120)))];
    if (normalizedFormKeys.some((value) => !FORM_KEY_PATTERN.test(value))) {
      throw new Error("INVALID_ALLOWED_FORM_KEY");
    }
    await firestore.collection("systemConfig").doc("submissions").set({
      enabled: enabled === true,
      allowedFormKeys: normalizedFormKeys,
      allowedSheetNames: normalizedSheetNames,
      updatedAt: serverTimestamp()
    }, { merge: true });
    return {
      enabled: enabled === true,
      allowedFormKeys: normalizedFormKeys,
      allowedSheetNames: normalizedSheetNames
    };
  }

  return { getStatus, setGate, submit };
}

module.exports = {
  FORM_KEY_PATTERN,
  IDEMPOTENCY_KEY_PATTERN,
  MAX_MEASUREMENTS,
  MAX_REQUEST_BYTES,
  RATE_LIMIT_PER_MINUTE,
  SUBMISSION_SCHEMA_VERSION,
  assertSubmissionRevision,
  createSubmissionService,
  currentBaseRevision,
  loadPublishedForm,
  measurementIdentity,
  normalizeSubmissionRequest,
  publicSubmissionStatus,
  submissionStage,
  validateAgainstPublishedForm
};
