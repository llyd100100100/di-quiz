/**
 * DI 위반사항 퀴즈 - Google Sheets 자동 취합용 Apps Script
 *
 * [설치 방법]
 * 1. 새 Google 스프레드시트 생성 (https://sheets.new)
 * 2. 상단 메뉴: [확장 프로그램] -> [Apps Script]
 * 3. 기본 코드를 모두 지우고 이 파일 내용을 붙여넣기 후 저장 (Ctrl+S)
 * 4. 우측 상단 [배포] -> [새 배포] -> 유형 선택(톱니바퀴) -> [웹 앱]
 *    - 다음 사용자 권한으로 실행: 나
 *    - 액세스 권한이 있는 사용자: 모든 사용자
 * 5. [배포] 클릭 -> 권한 승인 -> 생성된 웹 앱 URL (https://script.google.com/macros/s/.../exec) 복사
 * 6. index.html의 SHEET_URL 변수에 복사한 URL 붙여넣기
 */

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight("bold").setBackground("#e2e8f0");
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const data = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();

    const summaryHeaders = ["제출시각", "이름/사번", "총점", "문항별 점수"];
    const detailHeaders = ["제출시각", "이름/사번", "총점", "문항", "선택유형", "위반 내용 설명", "문항점수(0~1)"];

    const summarySheet = getOrCreateSheet(ss, "요약", summaryHeaders);
    const detailSheet = getOrCreateSheet(ss, "상세", detailHeaders);

    const time = data.time || new Date().toLocaleString("ko-KR", { timeZone: "Asia/Seoul" });
    const user = data.user || "";
    const score = data.score ?? 0;
    const items = Array.isArray(data.items) ? data.items : [];

    const qScores = items.map((it, idx) => `Q${idx + 1}:${it.point}`).join(" / ");
    summarySheet.appendRow([time, user, score, qScores]);

    items.forEach(it => {
      detailSheet.appendRow([
        time,
        user,
        score,
        it.q || "",
        it.selText || "",
        it.desc || "",
        it.point ?? 0
      ]);
    });

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const summarySheet = ss.getSheetByName("요약");
    const detailSheet = ss.getSheetByName("상세");

    const summary = summarySheet && summarySheet.getLastRow() > 1
      ? summarySheet.getRange(2, 1, summarySheet.getLastRow() - 1, 4).getValues().map(r => ({
          time: String(r[0]),
          user: String(r[1]),
          score: Number(r[2]),
          qScores: String(r[3])
        }))
      : [];

    const details = detailSheet && detailSheet.getLastRow() > 1
      ? detailSheet.getRange(2, 1, detailSheet.getLastRow() - 1, 7).getValues().map(r => ({
          time: String(r[0]),
          user: String(r[1]),
          score: Number(r[2]),
          q: String(r[3]),
          selText: String(r[4]),
          desc: String(r[5]),
          point: Number(r[6])
        }))
      : [];

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, summary, details }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
