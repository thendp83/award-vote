/**
 * 올해의 우수 사원 투표 · 구글 시트 저장 스크립트
 *
 * 사용법: 투표를 받을 구글 스프레드시트 → 확장 프로그램 → Apps Script 에
 * 이 코드를 통째로 붙여넣고, 웹앱으로 배포한 뒤 나온 URL(/exec)을
 * index.html 의 SCRIPT_URL 에 넣으면 끝입니다.
 *
 * 저장되는 값: 접수 시각, 적은 이름 (IP·이메일·기기 정보는 저장하지 않습니다)
 */

const SHEET_NAME = "투표";

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    const name = String(body.name || "").trim().slice(0, 30);
    if (!name) return json({ result: "error", message: "이름이 비어 있습니다." });

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow(["접수 시각", "적은 이름"]);
      sheet.getRange("A1:B1").setFontWeight("bold");
      sheet.setFrozenRows(1);
      sheet.setColumnWidth(1, 160);
      sheet.setColumnWidth(2, 180);
    }
    sheet.appendRow([new Date(), name]);
    return json({ result: "ok" });
  } catch (err) {
    return json({ result: "error", message: String(err) });
  }
}

function doGet() {
  return json({ result: "ok", message: "award vote endpoint" });
}

function json(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
