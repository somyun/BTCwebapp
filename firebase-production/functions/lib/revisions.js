"use strict";

// 양식 날짜(수정일·접수 시각)를 비교하는 규칙을 한곳에 모읍니다.
// 날짜는 FormList C열 날짜 셀을 거치며 밀리초가 조금 어긋날 수 있어서,
// "같다"는 정확히 같은 값이 아니라 이 범위 안이라는 뜻입니다.
const REVISION_TOLERANCE_MS = 1000;

function revisionTime(value) {
  if (value === null || value === undefined || value === "") return NaN;
  const time = Date.parse(String(value));
  return Number.isFinite(time) ? time : NaN;
}

function sameRevision(left, right) {
  const leftTime = revisionTime(left);
  const rightTime = revisionTime(right);
  return Number.isFinite(leftTime) && Number.isFinite(rightTime) &&
    Math.abs(leftTime - rightTime) <= REVISION_TOLERANCE_MS;
}

// actual이 expected와 같거나 그 뒤(이미 그 저장이 반영된 상태)이면 true입니다.
function revisionReached(actual, expected) {
  const actualTime = revisionTime(actual);
  const expectedTime = revisionTime(expected);
  return Number.isFinite(actualTime) && Number.isFinite(expectedTime) &&
    actualTime >= expectedTime - REVISION_TOLERANCE_MS;
}

module.exports = {
  REVISION_TOLERANCE_MS,
  revisionReached,
  revisionTime,
  sameRevision
};
