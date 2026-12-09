/**
 * 보조선·증명 터치 클리닉 — 구글 시트 제출 + 다른 기기 자동 동기화 + 테스트 탭 분리 스크립트
 *
 * [적용 방법]
 * 1. 기존 구글 스프레드시트 → 확장 프로그램 → Apps Script 열기
 * 2. 기존 코드를 이 파일 내용 전체로 교체 후 저장(Ctrl+S)
 * 3. 우측 상단 [배포] → [배포 관리] → 연필(수정) → 버전: [새 버전] 선택 → [배포] 클릭!
 *    (※ '새 배포'가 아니라 '배포 관리 → 새 버전'으로 배포하면 기존 웹앱 URL이 그대로 유지됩니다!)
 */

const SYNC_SHEET_NAME = "동기화백업";
const TEST_LOG_SHEET_NAME = "테스트기록";
const TEST_SYNC_SHEET_NAME = "테스트동기화";
const SYSTEM_SHEETS = [SYNC_SHEET_NAME, TEST_LOG_SHEET_NAME, TEST_SYNC_SHEET_NAME];

function getSyncSheet_(ss, isTest) {
  const name = isTest ? TEST_SYNC_SHEET_NAME : SYNC_SHEET_NAME;
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(["학생이름", "마지막동기화", "기기정보", "동기화데이터(JSON)"]);
  }
  return sh;
}

function getLogSheet_(ss, isTest) {
  if (isTest) {
    let sh = ss.getSheetByName(TEST_LOG_SHEET_NAME);
    if (!sh) {
      sh = ss.insertSheet(TEST_LOG_SHEET_NAME);
      sh.appendRow(["제출시각", "이름", "백지진행도", "반전", "풀이시간", "완료", "1트성공률", "증명", "핵심", "심화", "오답유형", "상세내역"]);
    }
    return sh;
  }
  const sheets = ss.getSheets();
  return sheets.find((s) => SYSTEM_SHEETS.indexOf(s.getName()) === -1) || sheets[0];
}

function mergeSyncStates_(base, inc) {
  const out = { prog: {}, days: {} };
  const apply = (src) => {
    if (!src || typeof src !== "object") return;
    if (src.prog) {
      Object.keys(src.prog).forEach((id) => {
        const sp = src.prog[id] || {};
        const op = out.prog[id] || { s1: false, s2: false, s3: false, mistakes: 0 };
        op.s1 = !!(op.s1 || sp.s1);
        op.s2 = !!(op.s2 || sp.s2);
        op.s3 = !!(op.s3 || sp.s3);
        op.mistakes = Math.max(op.mistakes || 0, sp.mistakes || 0);
        out.prog[id] = op;
      });
    }
    if (src.days) {
      Object.keys(src.days).forEach((dk) => {
        const sd = src.days[dk] || {};
        const od = out.days[dk] || { done: {}, mistakes: {}, sec: 0, solveCount: 0, submitted: false };
        if (sd.done) Object.keys(sd.done).forEach((id) => { if (sd.done[id]) od.done[id] = true; });
        if (sd.mistakes) {
          Object.keys(sd.mistakes).forEach((id) => {
            od.mistakes[id] = Math.max(od.mistakes[id] || 0, sd.mistakes[id] || 0);
          });
        }
        od.sec = Math.max(od.sec || 0, sd.sec || 0);
        const cnt = Object.keys(od.done).filter((k) => od.done[k]).length;
        od.solveCount = Math.max(od.solveCount || 0, sd.solveCount || 0, cnt);
        od.submitted = !!(od.submitted || sd.submitted);
        out.days[dk] = od;
      });
    }
  };
  apply(base);
  apply(inc);
  return out;
}

function upsertSyncState_(ss, name, device, syncState, isTest) {
  const cleanName = String(name || "").trim();
  if (!cleanName || !syncState) return;
  const sh = getSyncSheet_(ss, isTest);
  const rows = sh.getDataRange().getValues();
  const nowStr = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd HH:mm:ss");
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === cleanName) {
      let existing = null;
      try { existing = JSON.parse(rows[i][3]); } catch (_) {}
      const merged = mergeSyncStates_(existing, syncState);
      sh.getRange(i + 1, 2, 1, 3).setValues([[nowStr, device || "", JSON.stringify(merged)]]);
      return;
    }
  }
  const normalized = mergeSyncStates_(null, syncState);
  sh.appendRow([cleanName, nowStr, device || "", JSON.stringify(normalized)]);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  const locked = lock.tryLock(10000);
  if (!locked) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, syncSupported: true, error: "busy" }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const data = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const isTest = !!data.isTest;

    // 1. 자동 동기화 전용 요청이 아닌 경우, 일반 시트 또는 '테스트기록' 탭에 제출 행 추가
    if (data.action !== "sync") {
      const sheet = getLogSheet_(ss, isTest);
      sheet.appendRow([
        data.timestamp || "",
        data.name || "",
        data.stage || "",
        data.flip || "",
        data.time || "",
        data.solved || "",
        data.accuracy || "",
        data.proof || "",
        data.clinic || "",
        data.boss || "",
        data.weak || "",
        data.detail || ""
      ]);
    }

    // 2. 같은 이름의 기기 간 동기화 데이터 병합 저장 (일반/테스트 탭 완전 분리!)
    if (data.name && data.syncState) {
      upsertSyncState_(ss, data.name, data.device || "", data.syncState, isTest);
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: true, syncSupported: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    if (locked) lock.releaseLock();
  }
}

function doGet(e) {
  try {
    const action = (e && e.parameter && e.parameter.action) || "";
    const name = String((e && e.parameter && e.parameter.name) || "").trim();
    const isTest = String((e && e.parameter && e.parameter.test) || "") === "1";
    if (action !== "load" || !name) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, syncSupported: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(isTest ? TEST_SYNC_SHEET_NAME : SYNC_SHEET_NAME);
    if (!sh) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, syncSupported: true, empty: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    const rows = sh.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]).trim() === name) {
        let syncState = null;
        try { syncState = JSON.parse(rows[i][3]); } catch (_) {}
        return ContentService.createTextOutput(JSON.stringify({
          ok: true,
          syncSupported: true,
          updatedAt: rows[i][1] || "",
          device: rows[i][2] || "",
          syncState: syncState
        })).setMimeType(ContentService.MimeType.JSON);
      }
    }
    return ContentService.createTextOutput(JSON.stringify({ ok: false, syncSupported: true, empty: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, syncSupported: true, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
