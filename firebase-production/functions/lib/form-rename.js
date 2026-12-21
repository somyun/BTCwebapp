"use strict";

// 양식 이름이 바뀌면 Firestore 키(formKey)도 바뀝니다(이름의 해시).
// 이 모듈은 옛 이름에 묶인 서버 데이터를 새 이름으로 옮기거나 지우고,
// 각 기기가 자기 설정(즐겨찾기·항목 순서·소수점)을 옮길 수 있게 이름 변경 이력을 공개 문서에 남깁니다.

const { formKeyForSheet, hashCanonical } = require("./publisher");

const RENAME_HISTORY_DAYS = 90;
const MAX_RENAME_HISTORY = 100;

function requiredName(value, field) {
  const text = String(value ?? "").trim().normalize("NFC");
  if (!text || text.length > 120) throw new Error(`INVALID_${field.toUpperCase()}`);
  return text;
}

function createFormRenameService({ firestore, bucket, serverTimestamp, now = () => new Date(), logger = console }) {
  if (!firestore || typeof firestore.collection !== "function") throw new Error("FIRESTORE_REQUIRED");
  if (typeof serverTimestamp !== "function") throw new Error("SERVER_TIMESTAMP_REQUIRED");

  async function docsWhere(collectionName, field, value) {
    const snapshot = await firestore.collection(collectionName).where(field, "==", value).get();
    return snapshot.docs;
  }

  async function deleteSubcollection(reference, name) {
    const snapshot = await reference.collection(name).get();
    for (const document of snapshot.docs) await document.ref.delete();
    return snapshot.docs.length;
  }

  async function deleteStorageFile(path) {
    if (!path || !bucket) return;
    await bucket.file(path).delete({ ignoreNotFound: true });
  }

  async function deletePublicForm(formKey) {
    const root = firestore.collection("publicForms").doc(formKey);
    await deleteSubcollection(root, "chunks");
    const revisions = await root.collection("revisions").get();
    for (const revision of revisions.docs) {
      await deleteSubcollection(revision.ref, "chunks");
      await revision.ref.delete();
    }
    const existed = (await root.get()).exists;
    await root.delete();
    return existed;
  }

  async function deleteXlsxExport(formKey) {
    const root = firestore.collection("xlsxExports").doc(formKey);
    const revisions = await root.collection("revisions").get();
    for (const revision of revisions.docs) {
      await deleteStorageFile(revision.get("storagePath"));
      await revision.ref.delete();
    }
    const snapshot = await root.get();
    if (snapshot.exists) await deleteStorageFile(snapshot.get("storagePath"));
    await root.delete();
    // 끝난 작업만 지웁니다. 진행 중인 작업을 지우면 트리거가 문서를 못 찾아 계속 재시도합니다.
    const jobs = await docsWhere("xlsxExportJobs", "formKey", formKey);
    for (const job of jobs) {
      if (["ready", "failed"].includes(job.get("status"))) await job.ref.delete();
    }
    return snapshot.exists || revisions.docs.length > 0;
  }

  // 오늘(및 아직 안 지워진 날짜)의 임시 저장값을 새 키로 옮깁니다. 새 키에 이미 값이 있으면 그것을 둡니다.
  async function moveDailyCaches(fromKey, toKey, toName) {
    const documents = await docsWhere("dailyMeasurementCaches", "formKey", fromKey);
    let moved = 0;
    for (const document of documents) {
      const data = document.data();
      const targetRef = firestore.collection("dailyMeasurementCaches").doc(`${toKey}_${data.cacheDate}`);
      const target = await targetRef.get();
      if (!target.exists) {
        const base = {
          schemaVersion: data.schemaVersion,
          formKey: toKey,
          sheetName: toName,
          cacheDate: data.cacheDate,
          sourceRevision: data.sourceRevision,
          measurementCount: data.measurementCount,
          measurements: data.measurements
        };
        await targetRef.set({ ...base, contentHash: hashCanonical(base), cachedAt: serverTimestamp() });
        moved += 1;
      }
      await document.ref.delete();
    }
    return moved;
  }

  // 저장 기록(재시도 포함)이 새 이름의 시트로 가도록 이름과 키를 바꿉니다.
  async function renameSubmissions(fromKey, toKey, toName) {
    const documents = await docsWhere("measurementSubmissions", "formKey", fromKey);
    for (const document of documents) {
      const update = { sheetName: toName, formKey: toKey, updatedAt: serverTimestamp() };
      const cacheId = document.get("dailyCacheId");
      if (typeof cacheId === "string" && cacheId.startsWith(`${fromKey}_`)) {
        update.dailyCacheId = `${toKey}_${cacheId.slice(fromKey.length + 1)}`;
      }
      await document.ref.update(update);
    }
    return documents.length;
  }

  async function deleteFinishedPublishJobs(fromName) {
    const documents = await docsWhere("formPublishJobs", "sheetName", fromName);
    const finished = documents.filter((document) => document.get("status") !== "processing");
    for (const document of finished) await document.ref.delete();
    return finished.length;
  }

  async function recordRename(entry) {
    const reference = firestore.collection("publicCache").doc("formRenames");
    const cutoff = now().getTime() - RENAME_HISTORY_DAYS * 24 * 60 * 60 * 1000;
    await firestore.runTransaction(async (transaction) => {
      const existing = await transaction.get(reference);
      const items = (existing.exists && Array.isArray(existing.get("items")) ? existing.get("items") : [])
        .filter((item) => Date.parse(item.renamedAt) >= cutoff)
        .filter((item) => !(item.fromKey === entry.fromKey && item.toKey === entry.toKey));
      items.push(entry);
      const kept = items.slice(-MAX_RENAME_HISTORY);
      transaction.set(reference, {
        schemaVersion: 1,
        itemCount: kept.length,
        items: kept,
        updatedAt: serverTimestamp()
      });
    });
  }

  async function completeRename({ from, to, renamedAt = null }) {
    const fromName = requiredName(from, "renamedFrom");
    const toName = requiredName(to, "sheetName");
    if (fromName === toName) return { skipped: true };
    const fromKey = formKeyForSheet(fromName);
    const toKey = formKeyForSheet(toName);
    const entry = {
      from: fromName,
      to: toName,
      fromKey,
      toKey,
      renamedAt: new Date(renamedAt ? Date.parse(renamedAt) : now().getTime()).toISOString()
    };
    await recordRename(entry);
    const result = {
      ...entry,
      movedDailyCacheCount: await moveDailyCaches(fromKey, toKey, toName),
      renamedSubmissionCount: await renameSubmissions(fromKey, toKey, toName),
      deletedPublicForm: await deletePublicForm(fromKey),
      deletedXlsxExport: await deleteXlsxExport(fromKey),
      deletedPublishJobCount: await deleteFinishedPublishJobs(fromName)
    };
    logger.info("Form rename cleanup completed", result);
    return result;
  }

  // 매일 정리: 목록에 없는 양식의 엑셀 캐시(파일 포함)를 지웁니다. 양식 문서 정리는 publisher가 합니다.
  async function deleteOrphanedXlsxExports() {
    const list = await firestore.collection("publicCache").doc("formList").get();
    const items = list.exists && Array.isArray(list.get("items")) ? list.get("items") : [];
    if (!items.length) return { skipped: true, reason: "EMPTY_FORM_LIST" };
    const valid = new Set(items.map((item) => item.formKey));
    const roots = await firestore.collection("xlsxExports").get();
    const orphans = roots.docs.filter((document) => !valid.has(document.id));
    for (const orphan of orphans) await deleteXlsxExport(orphan.id);
    return { deletedCount: orphans.length };
  }

  return { completeRename, deleteOrphanedXlsxExports };
}

module.exports = {
  MAX_RENAME_HISTORY,
  RENAME_HISTORY_DAYS,
  createFormRenameService
};
