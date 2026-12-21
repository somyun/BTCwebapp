"use strict";

const { createHash } = require("node:crypto");

function requiredText(value, fieldName, maxLength = 200) {
  const text = String(value ?? "").trim().normalize("NFC");
  if (!text || text.length > maxLength) throw new Error(`INVALID_${fieldName.toUpperCase()}`);
  return text;
}

function optionalRevision(value) {
  if (value === null || value === undefined || value === "") return null;
  const timestamp = Date.parse(String(value));
  if (!Number.isFinite(timestamp)) throw new Error("INVALID_REVISION");
  return new Date(timestamp).toISOString();
}

function jobIdFor({ sheetName, revision, eventId, source }) {
  const identity = eventId
    ? `event:${requiredText(eventId, "eventId", 200)}`
    : `change:${source || "unknown"}:${sheetName}:${revision || "latest"}`;
  return `fp_${createHash("sha256").update(identity, "utf8").digest("hex").slice(0, 40)}`;
}

function createFormPublishQueue({ firestore, publisher, formRename = null, serverTimestamp, logger = console }) {
  if (!firestore || typeof firestore.runTransaction !== "function") throw new Error("FIRESTORE_REQUIRED");
  if (!publisher || typeof publisher.publishFormAndList !== "function") throw new Error("PUBLISHER_REQUIRED");
  if (typeof serverTimestamp !== "function") throw new Error("SERVER_TIMESTAMP_REQUIRED");

  async function enqueue(payload = {}) {
    const sheetName = requiredText(payload.sheetName, "sheetName", 120);
    const revision = optionalRevision(payload.revision);
    const source = requiredText(payload.source || "unspecified", "source", 80);
    const eventId = payload.eventId ? requiredText(payload.eventId, "eventId", 200) : null;
    const renamedFrom = payload.renamedFrom ? requiredText(payload.renamedFrom, "renamedFrom", 120) : null;
    const jobId = jobIdFor({ sheetName, revision, eventId, source });
    const reference = firestore.collection("formPublishJobs").doc(jobId);
    const result = await firestore.runTransaction(async (transaction) => {
      const existing = await transaction.get(reference);
      if (existing.exists) {
        return { created: false, jobId, status: existing.get("status") || "unknown" };
      }
      transaction.create(reference, {
        schemaVersion: 1,
        sheetName,
        revision,
        source,
        eventId,
        renamedFrom,
        force: payload.force === true,
        status: "queued",
        attemptCount: 0,
        createdAt: serverTimestamp(),
        updatedAt: serverTimestamp()
      });
      return { created: true, jobId, status: "queued" };
    });
    return result;
  }

  // 측정값 저장으로 생긴 게시 작업이면, 그 저장 문서에도 게시 결과를 적어 저장 상태 하나로 볼 수 있게 합니다.
  async function reportToSubmission(job, fields) {
    if (job.source !== "measurement-submission" || !job.eventId) return;
    try {
      await firestore.collection("measurementSubmissions").doc(job.eventId).update({
        ...fields,
        updatedAt: serverTimestamp()
      });
    } catch (error) {
      logger.warn("Submission form publish status update failed", {
        submissionId: job.eventId,
        error: String(error?.message || error)
      });
    }
  }

  async function process(jobId) {
    const reference = firestore.collection("formPublishJobs").doc(requiredText(jobId, "jobId", 100));
    const snapshot = await reference.get();
    if (!snapshot.exists) throw new Error("FORM_PUBLISH_JOB_NOT_FOUND");
    const job = snapshot.data();
    if (job.status === "published") return { skipped: true, jobId, status: "published" };
    await reference.update({
      status: "processing",
      attemptCount: Number(job.attemptCount || 0) + 1,
      errorCode: null,
      startedAt: serverTimestamp(),
      updatedAt: serverTimestamp()
    });
    try {
      const result = await publisher.publishFormAndList({
        sheetName: job.sheetName,
        force: job.force === true
      });
      // 이름 변경이면 옛 이름의 서버 데이터를 옮기거나 지웁니다. 실패하면 작업 전체를 다시 시도합니다(둘 다 반복해도 안전).
      if (job.renamedFrom && formRename) {
        result.rename = await formRename.completeRename({ from: job.renamedFrom, to: job.sheetName });
      }
      await reference.update({
        status: "published",
        result,
        errorCode: null,
        publishedAt: serverTimestamp(),
        updatedAt: serverTimestamp()
      });
      await reportToSubmission(job, { formPublishStatus: "published", formPublishErrorCode: null });
      logger.info("Form publish job completed", { jobId, sheetName: job.sheetName });
      return { jobId, status: "published", result };
    } catch (error) {
      const errorCode = String(error?.message || "FORM_PUBLISH_FAILED").slice(0, 200);
      await reference.update({
        status: "failed",
        errorCode,
        failedAt: serverTimestamp(),
        updatedAt: serverTimestamp()
      });
      // 트리거가 다시 시도하므로 나중에 published로 바뀔 수 있습니다.
      await reportToSubmission(job, { formPublishStatus: "failed", formPublishErrorCode: errorCode });
      logger.error("Form publish job failed", { jobId, sheetName: job.sheetName, errorCode });
      throw error;
    }
  }

  return { enqueue, process };
}

module.exports = {
  createFormPublishQueue,
  jobIdFor,
  optionalRevision,
  requiredText
};
