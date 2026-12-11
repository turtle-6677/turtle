/**
 * 보조선·증명 터치 클리닉 — 구글 시트 제출 + 다른 기기 자동 동기화 + 테스트 탭 분리 + 자동 요약표 스크립트
 *
 * [적용 방법]
 * 1. 기존 구글 스프레드시트 → 확장 프로그램 → Apps Script 열기
 * 2. Code.gs 기존 코드를 전부 지우고(Ctrl+A → Delete) 이 파일 전체를 붙여넣기 → 저장(Ctrl+S)
 * 3. 우측 상단 [배포] → [배포 관리] → 연필(수정) → 버전: [새 버전] 선택 → [배포] 클릭!
 *    (※ '새 배포'가 아니라 '배포 관리 → 새 버전'으로 배포하면 기존 웹앱 URL이 그대로 유지됩니다!)
 * 4. 바로 요약표를 보고 싶다면: 상단 실행 함수에서 [refreshSummarySheet] 선택 → [▶ 실행] 클릭!
 *    (이후부터는 학생이 문제를 풀거나 제출할 때마다 '학습현황요약' 탭이 자동 갱신됩니다.)
 */

const SYNC_SHEET_NAME = "동기화백업";
const SUMMARY_SHEET_NAME = "학습현황요약";
const TEST_LOG_SHEET_NAME = "테스트기록";
const TEST_SYNC_SHEET_NAME = "테스트동기화";
const SYSTEM_SHEETS = [SYNC_SHEET_NAME, SUMMARY_SHEET_NAME, TEST_LOG_SHEET_NAME, TEST_SYNC_SHEET_NAME];
const DEFAULT_TEST_NAME = "학생";

const LOG_HEADERS = ["제출시각", "이름", "백지진행도", "반전", "풀이시간", "완료", "1트성공률", "증명", "핵심", "심화", "오답유형", "상세내역"];
const SYNC_HEADERS = ["학생이름", "마지막동기화", "기기정보", "동기화데이터(JSON)"];

const PROBLEM_CATALOG = [
  { id: "p1",  domain: "닮음·보조선", tag: "내각증명", title: "증명 · 내각의 이등분선" },
  { id: "p2",  domain: "닮음·보조선", tag: "외각증명", title: "증명 · 외각의 이등분선" },
  { id: "p3",  domain: "닮음·보조선", tag: "무게중심증명(2:1)", title: "증명 · 무게중심 2 : 1" },
  { id: "c1",  domain: "닮음·보조선", tag: "유형1(보조선2쪽)", title: "유형 1 · 연장선 중점과 합동" },
  { id: "c2",  domain: "닮음·보조선", tag: "유형2(38번)", title: "유형 2 · 중점과 밑변 비율" },
  { id: "c3",  domain: "닮음·보조선", tag: "유형3(39번)", title: "유형 3 · 두 중점 연결과 넓이" },
  { id: "c4",  domain: "닮음·보조선", tag: "유형4(37번)", title: "유형 4 · 삼등분선과 중점연결정리" },
  { id: "b1",  domain: "닮음·보조선", tag: "유형5(41번)", title: "유형 5 · 이중 중점과 모래시계" },
  { id: "b2",  domain: "닮음·보조선", tag: "유형6(43번)", title: "유형 6 · 중점 합동과 넓이" },
  { id: "b3",  domain: "닮음·보조선", tag: "유형7(01번)", title: "유형 7 · 연꼴 대각선과 무게중심" },
  { id: "b4",  domain: "닮음·보조선", tag: "유형8(29·31번)", title: "유형 8 · 3등분점과 숨은 무게중심" },
  { id: "b5",  domain: "사각형·중점", tag: "유형9(30·27·33번)", title: "유형 9 · 직사각형 속 무게중심" },
  { id: "b6",  domain: "닮음·보조선", tag: "유형10(45번)", title: "유형 10 · 직각삼각형 무게중심" },
  { id: "b7",  domain: "닮음·보조선", tag: "유형11(28번)", title: "유형 11 · 쌍둥이 무게중심 넓이" },
  { id: "b8",  domain: "닮음·보조선", tag: "유형12(40·44번)", title: "유형 12 · 중점삼각형과 무게중심" },
  { id: "b9",  domain: "사각형·중점", tag: "유형13(36번)", title: "유형 13 · 직사각형 쌍둥이 무게중심" },
  { id: "b10", domain: "사각형·중점", tag: "유형14(46번)", title: "유형 14 · 평행사변형 중점 3개" },
  { id: "m1",  domain: "사각형·중점", tag: "유형15(평행사변형-중점삼각형3/8)", title: "유형 15 · 평행사변형 중점 삼각형 넓이" },
  { id: "m2",  domain: "사각형·중점", tag: "유형16(평행사변형-대각선3등분)", title: "유형 16 · 평행사변형 중점과 대각선 3등분" },
  { id: "m3",  domain: "사각형·중점", tag: "유형17(42번-사각형네중점)", title: "유형 17 · 사각형 네 중점 연결 둘레" },
  { id: "e1",  domain: "피타·증명",   tag: "유클리드합동", title: "증명 · 유클리드 합동 삼각형 찾기" },
  { id: "e2",  domain: "피타·증명",   tag: "유클리드넓이(4단계)", title: "증명 · 유클리드 넓이 변환 4단계" },
  { id: "py1", domain: "피타·증명",   tag: "피타·바스카라증명", title: "증명 · 피타고라스·바스카라 넓이" },
  { id: "py2", domain: "피타·증명",   tag: "내부선분성질(DE²+BC²)", title: "성질 · 직각삼각형 내부 선분" },
  { id: "py3", domain: "피타·증명",   tag: "직사각형점P성질", title: "성질 · 직사각형 내부 한 점 P" },
  { id: "py4", domain: "피타·증명",   tag: "빗변수선소공식", title: "성질 · 빗변에 내린 수선 (소공식)" },
  { id: "py5", domain: "피타·증명",   tag: "히포크라테스원", title: "성질 · 히포크라테스의 원 넓이" },
  { id: "py6", domain: "피타·증명",   tag: "유형18(등변사다리꼴)", title: "유형 18 · 등변사다리꼴 양쪽 수선" }
];

function onOpen() {
  try {
    SpreadsheetApp.getUi()
      .createMenu("📊 학습현황")
      .addItem("지금 요약표 새로고침", "refreshSummarySheet")
      .addToUi();
  } catch (_) {}
}

function refreshSummarySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  updateSummarySheet_(ss);
}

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

function fmtSecKo_(sec) {
  const s = Math.max(0, Math.round(numOrZero_(sec)));
  const m = Math.floor(s / 60);
  const r = s % 60;
  return m > 0 ? (m + "분 " + r + "초") : (r + "초");
}

function fmtDateWithDay_(dk) {
  const parts = String(dk || "").split("-").map(Number);
  if (parts.length !== 3) return String(dk || "");
  const dt = new Date(parts[0], parts[1] - 1, parts[2]);
  const wd = ["일", "월", "화", "수", "목", "금", "토"][dt.getDay()];
  return parts[1] + "/" + parts[2] + " (" + wd + ")";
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
      sh.getRange(i + 1, 2).setNumberFormat("@");
      sh.getRange(i + 1, 2, 1, 3).setValues([[nowStr, String(device || ""), JSON.stringify(merged)]]);
      return;
    }
  }
  const normalized = mergeSyncStates_(null, syncState);
  const nextRow = sh.getLastRow() + 1;
  sh.getRange(nextRow, 1, 1, 2).setNumberFormat("@");
  sh.getRange(nextRow, 1, 1, 4).setValues([[cleanName, nowStr, String(device || ""), JSON.stringify(normalized)]]);
}

function updateSummarySheet_(ss) {
  const syncSh = ss.getSheetByName(SYNC_SHEET_NAME);
  let sh = ss.getSheetByName(SUMMARY_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SUMMARY_SHEET_NAME);
  }

  const COLS = 8;
  const byId = {};
  PROBLEM_CATALOG.forEach((p) => { byId[p.id] = p; });
  const tagOf = (id) => (byId[id] ? byId[id].tag : id);

  const values = [];
  const bgs = [];
  const fgs = [];
  const weights = [];
  const aligns = [];

  const pushRow = (cells, bg, fg, weight, alignArr) => {
    const row = new Array(COLS).fill("");
    for (let i = 0; i < Math.min(cells.length, COLS); i++) row[i] = cells[i];
    values.push(row);
    bgs.push(Array.isArray(bg) ? bg : new Array(COLS).fill(bg || "#ffffff"));
    fgs.push(Array.isArray(fg) ? fg : new Array(COLS).fill(fg || "#0f172a"));
    weights.push(Array.isArray(weight) ? weight : new Array(COLS).fill(weight || "normal"));
    aligns.push(alignArr || ["center", "center", "left", "left", "center", "center", "left", "left"]);
  };

  const nowStr = Utilities.formatDate(new Date(), "Asia/Seoul", "yyyy-MM-dd HH:mm");
  if (!syncSh || syncSh.getLastRow() <= 1) {
    pushRow(["📊 학습현황 자동 요약", "갱신: " + nowStr, "아직 동기화된 학생 기록이 없습니다."], "#eff6ff", "#1e3a8a", "bold");
  } else {
    const rows = syncSh.getDataRange().getDisplayValues();
    let studentCount = 0;

    for (let r = 1; r < rows.length; r++) {
      const studentName = String(rows[r][0] || "").trim();
      if (!studentName) continue;
      let syncState = null;
      try { syncState = JSON.parse(rows[r][3]); } catch (_) {}
      if (!syncState || typeof syncState !== "object") continue;

      if (studentCount > 0) {
        pushRow([], "#ffffff", "#0f172a", "normal");
        pushRow([], "#ffffff", "#0f172a", "normal");
      }
      studentCount++;

      const updatedAt = String(rows[r][1] || "");
      const device = String(rows[r][2] || "");
      const prog = syncState.prog || {};
      const days = syncState.days || {};

      // 각 유형별 최근 학습일 계산
      const lastDateById = {};
      const dateKeys = Object.keys(days).filter((dk) => /^\d{4}-\d{2}-\d{2}$/.test(dk)).sort();
      dateKeys.forEach((dk) => {
        const d = days[dk];
        if (d && d.done) {
          Object.keys(d.done).forEach((id) => {
            if (d.done[id]) lastDateById[id] = dk;
          });
        }
      });

      // 전체 정복 카운트 계산
      let cntS3 = 0, cntS2 = 0, cntS1 = 0, cntS0 = 0;
      const weakList = [];
      PROBLEM_CATALOG.forEach((p) => {
        const pr = prog[p.id] || { s1: false, s2: false, s3: false, mistakes: 0 };
        if (pr.s3) cntS3++;
        else if (pr.s2) cntS2++;
        else if (pr.s1) cntS1++;
        else cntS0++;
        const m = numOrZero_(pr.mistakes);
        if (m > 0) {
          weakList.push({
            domain: p.domain,
            tag: p.tag,
            title: p.title,
            mistakes: m,
            stage: pr.s3 ? "👑 백지 정복" : (pr.s2 ? "🟠 보통(빨간점)" : (pr.s1 ? "🟢 쉬움(점선)" : "⬜ 미완료"))
          });
        }
      });
      weakList.sort((a, b) => b.mistakes - a.mistakes);
      const totalTried = cntS3 + cntS2 + cntS1;

      // 학생 상단 배너
      pushRow(
        [
          "📊 " + studentName + " 학습 현황",
          "최근 접속",
          updatedAt,
          "최근 기기: " + (device || "-"),
          "진행률",
          totalTried + " / " + PROBLEM_CATALOG.length + "유형",
          "👑 백지 " + cntS3 + " · 🟠 보통 " + cntS2 + " · 🟢 쉬움 " + cntS1 + " · ⬜ 미도전 " + cntS0,
          "요약 갱신: " + nowStr
        ],
        "#1e3a8a", "#ffffff", "bold",
        ["center", "center", "center", "left", "center", "center", "left", "right"]
      );

      // [섹션 1] 날짜별 학습 요약
      pushRow(["1. 📅 날짜별 학습 요약"], "#e0e7ff", "#1e3a8a", "bold", ["left", "left", "left", "left", "left", "left", "left", "left"]);
      pushRow(
        ["날짜", "완료 유형", "풀이 횟수", "학습 시간", "1트 통과율", "제출 여부", "✨ 1트 통과 유형", "🔧 실수 후 해결 유형"],
        "#f1f5f9", "#334155", "bold",
        ["center", "center", "center", "center", "center", "center", "left", "left"]
      );

      if (dateKeys.length === 0) {
        pushRow(["-", "0유형", "0회", "0초", "-", "기록 없음", "-", "-"], "#ffffff", "#64748b", "normal");
      } else {
        dateKeys.forEach((dk, idx) => {
          const d = days[dk] || {};
          const doneIds = d.done ? Object.keys(d.done).filter((id) => d.done[id]) : [];
          const misMap = d.mistakes || {};
          const firstTry = doneIds.filter((id) => !(numOrZero_(misMap[id]) > 0));
          const withMis = doneIds.filter((id) => numOrZero_(misMap[id]) > 0);
          const acc = doneIds.length ? Math.round((firstTry.length / doneIds.length) * 100) + "%" : "-";
          const baseBg = idx % 2 === 1 ? "#f8fafc" : "#ffffff";
          const rowBg = new Array(COLS).fill(baseBg);
          const rowFg = new Array(COLS).fill("#0f172a");
          const rowWt = new Array(COLS).fill("normal");
          rowWt[0] = "bold";
          rowWt[1] = "bold";
          if (d.submitted) {
            rowBg[5] = "#dcfce7"; rowFg[5] = "#166534"; rowWt[5] = "bold";
          } else {
            rowBg[5] = "#fef9c3"; rowFg[5] = "#854d0e";
          }
          pushRow(
            [
              fmtDateWithDay_(dk),
              doneIds.length + "유형",
              numOrZero_(d.solveCount || doneIds.length) + "회",
              fmtSecKo_(d.sec),
              acc,
              d.submitted ? "✅ 제출완료" : "진행중",
              firstTry.length ? firstTry.map(tagOf).join(", ") : "-",
              withMis.length ? withMis.map((id) => tagOf(id) + "(" + numOrZero_(misMap[id]) + "회)").join(", ") : "없음"
            ],
            rowBg, rowFg, rowWt,
            ["center", "center", "center", "center", "center", "center", "left", "left"]
          );
        });
      }

      pushRow([], "#ffffff", "#0f172a", "normal");

      // [섹션 2] 집중 점검 (누적 실수 많은 순)
      pushRow(["2. 🎯 집중 점검 유형 (누적 실수 많은 순)"], "#fee2e2", "#991b1b", "bold", ["left", "left", "left", "left", "left", "left", "left", "left"]);
      pushRow(
        ["순위", "영역", "유형명", "세부 내용", "누적 실수", "현재 최고 단계", "지도 메모(참고)", "최근 학습일"],
        "#f1f5f9", "#334155", "bold",
        ["center", "center", "left", "left", "center", "center", "left", "center"]
      );

      if (weakList.length === 0) {
        pushRow(["-", "-", "실수 기록 없음 (완벽!)", "-", "0회", "-", "-", "-"], "#f0fdf4", "#166534", "bold");
      } else {
        weakList.forEach((w, idx) => {
          const isHot = w.mistakes >= 5;
          const rowBg = new Array(COLS).fill(isHot ? "#fff7ed" : "#ffffff");
          const rowFg = new Array(COLS).fill("#0f172a");
          const rowWt = new Array(COLS).fill("normal");
          if (isHot) {
            rowBg[4] = "#fee2e2"; rowFg[4] = "#b91c1c"; rowWt[4] = "bold";
          }
          const matched = PROBLEM_CATALOG.find((p) => p.tag === w.tag);
          const lDate = matched && lastDateById[matched.id] ? fmtDateWithDay_(lastDateById[matched.id]) : "-";
          const memo = w.stage.indexOf("백지") !== -1
            ? "실수 후 백지 통과 (구두 재확인 추천)"
            : (isHot ? "핵심 복습 필요 (백지 재도전)" : "한 번 더 복습 추천");
          pushRow(
            [String(idx + 1), w.domain, w.tag, w.title, w.mistakes + "회", w.stage, memo, lDate],
            rowBg, rowFg, rowWt,
            ["center", "center", "left", "left", "center", "center", "left", "center"]
          );
        });
      }

      pushRow([], "#ffffff", "#0f172a", "normal");

      // [섹션 3] 전체 28유형 정복 현황표
      pushRow(["3. 🧩 전체 28유형 정복 현황표"], "#dcfce7", "#166534", "bold", ["left", "left", "left", "left", "left", "left", "left", "left"]);
      pushRow(
        ["번호", "영역", "유형명", "세부 내용", "정복 단계", "누적 실수", "최근 학습일", "상태"],
        "#f1f5f9", "#334155", "bold",
        ["center", "center", "left", "left", "center", "center", "center", "center"]
      );

      PROBLEM_CATALOG.forEach((p, idx) => {
        const pr = prog[p.id] || { s1: false, s2: false, s3: false, mistakes: 0 };
        const m = numOrZero_(pr.mistakes);
        let stageTxt = "⬜ 미도전", stBg = "#f1f5f9", stFg = "#64748b", stWt = "normal", noteTxt = "미도전";
        if (pr.s3) {
          stageTxt = "👑 백지 정복"; stBg = "#fef3c7"; stFg = "#92400e"; stWt = "bold";
          noteTxt = m === 0 ? "완벽 마스터" : "극복 완료";
        } else if (pr.s2) {
          stageTxt = "🟠 보통(빨간점)"; stBg = "#ffedd5"; stFg = "#c2410c"; stWt = "bold";
          noteTxt = "백지 도전 남음";
        } else if (pr.s1) {
          stageTxt = "🟢 쉬움(점선)"; stBg = "#dcfce7"; stFg = "#166534"; stWt = "bold";
          noteTxt = "보통·백지 남음";
        }
        const baseBg = idx % 2 === 1 ? "#f8fafc" : "#ffffff";
        const rowBg = new Array(COLS).fill(baseBg);
        const rowFg = new Array(COLS).fill("#0f172a");
        const rowWt = new Array(COLS).fill("normal");
        rowBg[4] = stBg; rowFg[4] = stFg; rowWt[4] = stWt;
        if (m >= 5) {
          rowBg[5] = "#fee2e2"; rowFg[5] = "#b91c1c"; rowWt[5] = "bold";
        }
        const lDate = lastDateById[p.id] ? fmtDateWithDay_(lastDateById[p.id]) : "-";
        pushRow(
          [String(idx + 1), p.domain, p.tag, p.title, stageTxt, m + "회", lDate, noteTxt],
          rowBg, rowFg, rowWt,
          ["center", "center", "left", "left", "center", "center", "center", "center"]
        );
      });
    }
  }

  sh.clear();
  if (values.length > 0) {
    const rng = sh.getRange(1, 1, values.length, COLS);
    rng.setNumberFormat("@");
    rng.setValues(values);
    rng.setBackgrounds(bgs);
    rng.setFontColors(fgs);
    rng.setFontWeights(weights);
    rng.setHorizontalAlignments(aligns);
    rng.setVerticalAlignment("middle");
    rng.setWrap(true);
    rng.setBorder(true, true, true, true, true, true, "#e2e8f0", SpreadsheetApp.BorderStyle.SOLID);
  }

  const colWidths = [115, 95, 200, 245, 115, 115, 260, 260];
  colWidths.forEach((w, i) => {
    try { sh.setColumnWidth(i + 1, w); } catch (_) {}
  });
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
      if (!isTest) {
        try { updateSummarySheet_(ss); } catch (_) {}
      }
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
