/**
 * 보조선·증명 터치 클리닉 — 구글 시트 제출 + 다른 기기 자동 동기화 + 테스트 탭 분리 스크립트
 *
 * [적용 방법]
 * 1. 기존 구글 스프레드시트 → 확장 프로그램 → Apps Script 열기
 * 2. 기존 코드를 전부 지우고(Ctrl+A → Delete) 이 파일 내용 전체 붙여넣기 후 저장(Ctrl+S)
 * 3. 우측 상단 [배포] → [배포 관리] → 연필(수정) → 버전: [새 버전] 선택 → [배포] 클릭!
 *    (※ '새 배포'가 아니라 '배포 관리 → 새 버전'으로 배포하면 기존 웹앱 URL이 그대로 유지됩니다!)
 */

const SYNC_SHEET_NAME = "동기화백업";
const TEST_LOG_SHEET_NAME = "테스트기록";
const TEST_SYNC_SHEET_NAME = "테스트동기화";
const SYSTEM_SHEETS = [SYNC_SHEET_NAME, TEST_LOG_SHEET_NAME, TEST_SYNC_SHEET_NAME];
const DEFAULT_TEST_NAME = "학생";

const LOG_HEADERS = ["제출시각", "이름", "백지진행도", "반전", "풀이시간", "완료", "1트성공률", "증명", "핵심", "심화", "오답유형", "상세내역"];
const SYNC_HEADERS = ["학생이름", "마지막동기화", "기기정보", "동기화데이터(JSON)"];

function getSyncSheet_(ss, isTest) {
  const name = isTest ? TEST_SYNC_SHEET_NAME : SYNC_SHEET_NAME;
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  if (sh.getLastRow() === 0) {
    sh.getRange("A:B").setNumberFormat("@");
    sh.appendRow(SYNC_HEADERS);
  }
  return sh;
}

function getLogSheet_(ss, isTest) {
  if (isTest) {
    let sh = ss.getSheetByName(TEST_LOG_SHEET_NAME);
    if (!sh) {
      sh = ss.insertSheet(TEST_LOG_SHEET_NAME);
    }
    if (sh.getLastRow() === 0) {
      sh.appendRow(LOG_HEADERS);
    }
    return sh;
  }
  const nonSystem = ss.getSheets().filter((s) => SYSTEM_SHEETS.indexOf(s.getName()) === -1);
  // 1순위: A1 셀이 '제출시각'인 기존 제출 시트
  const byHeader = nonSystem.find((s) => {
    try { return String(s.getRange(1, 1).getDisplayValue()).trim() === "제출시각"; }
    catch (_) { return false; }
  });
  if (byHeader) return byHeader;
  // 2순위: 시스템 시트가 아닌 첫 번째 시트
  if (nonSystem.length > 0) return nonSystem[0];
  // 3순위: 시스템 시트만 존재할 경우 새 제출 시트 생성 (시스템 시트 오염 방지)
  const fresh = ss.insertSheet("제출기록");
  fresh.appendRow(LOG_HEADERS);
  return fresh;
}

function numOrZero_(v) {
  const n = Number(v);
  return isFinite(n) && n > 0 ? n : 0;
}

function mergeSyncStates_(base, inc) {
  const out = { prog: {}, days: {} };
  const apply = (src) => {
    if (!src || typeof src !== "object") return;
    if (src.prog && typeof src.prog === "object") {
      Object.keys(src.prog).forEach((id) => {
        const sp = src.prog[id] || {};
        const op = out.prog[id] || { s1: false, s2: false, s3: false, mistakes: 0 };
        op.s1 = !!(op.s1 || sp.s1);
        op.s2 = !!(op.s2 || sp.s2);
        op.s3 = !!(op.s3 || sp.s3);
        op.mistakes = Math.max(numOrZero_(op.mistakes), numOrZero_(sp.mistakes));
        out.prog[id] = op;
      });
    }
    if (src.days && typeof src.days === "object") {
      Object.keys(src.days).forEach((dk) => {
        if (!/^\d{4}-\d{2}-\d{2}$/.test(dk)) return;
        const sd = src.days[dk] || {};
        const od = out.days[dk] || { done: {}, mistakes: {}, sec: 0, solveCount: 0, submitted: false };
        if (sd.done && typeof sd.done === "object") {
          Object.keys(sd.done).forEach((id) => { if (sd.done[id]) od.done[id] = true; });
        }
        if (sd.mistakes && typeof sd.mistakes === "object") {
          Object.keys(sd.mistakes).forEach((id) => {
            od.mistakes[id] = Math.max(numOrZero_(od.mistakes[id]), numOrZero_(sd.mistakes[id]));
          });
        }
        od.sec = Math.max(numOrZero_(od.sec), numOrZero_(sd.sec));
        const cnt = Object.keys(od.done).filter((k) => od.done[k]).length;
        od.solveCount = Math.max(numOrZero_(od.solveCount), numOrZero_(sd.solveCount), cnt);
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
  if (isTest && cleanName === DEFAULT_TEST_NAME) return;
  const sh = getSyncSheet_(ss, isTest);
  const rows = sh.getDataRange().getDisplayValues();
  const nowStr = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd HH:mm:ss");
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === cleanName) {
      let existing = null;
      try { existing = JSON.parse(rows[i][3]); } catch (_) {}
      const merged = mergeSyncStates_(existing, syncState);
      const rng = sh.getRange(i + 1, 2, 1, 3);
      sh.getRange(i + 1, 2).setNumberFormat("@");
      rng.setValues([[nowStr, String(device || ""), JSON.stringify(merged)]]);
      return;
    }
  }
  const normalized = mergeSyncStates_(null, syncState);
  const nextRow = sh.getLastRow() + 1;
  sh.getRange(nextRow, 1, 1, 2).setNumberFormat("@");
  sh.getRange(nextRow, 1, 1, 4).setValues([[cleanName, nowStr, String(device || ""), JSON.stringify(normalized)]]);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  const locked = lock.tryLock(20000);
  if (!locked) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, syncSupported: true, error: "busy" }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const data = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const isTest = !!data.isTest;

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

    if (data.name && data.syncState) {
      upsertSyncState_(ss, data.name, data.device || "", data.syncState, isTest);
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: true, syncSupported: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, syncSupported: true, error: String(err) }))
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
    if (isTest && name === DEFAULT_TEST_NAME) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, syncSupported: true, empty: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(isTest ? TEST_SYNC_SHEET_NAME : SYNC_SHEET_NAME);
    if (!sh || sh.getLastRow() <= 1) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, syncSupported: true, empty: true }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    const rows = sh.getDataRange().getDisplayValues();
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
