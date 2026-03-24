// ============================================================
// 바이브코딩 교육 참가 신청 - Google Apps Script
// 이 파일을 Google Apps Script 에디터에 붙여넣고 배포하세요.
// ============================================================

// ★ 아래 두 값을 본인의 Google 스프레드시트에 맞게 수정하세요 ★
const SHEET_ID   = "YOUR_GOOGLE_SHEET_ID_HERE";  // 스프레드시트 URL의 /d/.../ 부분
const SHEET_NAME = "신청자";                       // 시트(탭) 이름

// ----------------------------------------------------------
// doPost: index.html 에서 fetch POST 요청을 받아 Sheets에 저장
// ----------------------------------------------------------
function doPost(e) {
  try {
    const data  = JSON.parse(e.postData.contents);
    const ss    = SpreadsheetApp.openById(SHEET_ID);
    const sheet = ss.getSheetByName(SHEET_NAME);

    if (!sheet) {
      throw new Error("시트를 찾을 수 없습니다. SHEET_NAME을 확인하세요: " + SHEET_NAME);
    }

    // 시트가 비어있으면 헤더 행 자동 생성
    if (sheet.getLastRow() === 0) {
      sheet.appendRow([
        "번호", "이름", "연락처", "이메일",
        "소속/직업", "코딩경험", "참가동기", "제출시간"
      ]);
      // 헤더 스타일 적용
      const headerRange = sheet.getRange(1, 1, 1, 8);
      headerRange.setBackground("#4c1d95");
      headerRange.setFontColor("#ffffff");
      headerRange.setFontWeight("bold");
    }

    const rowNum = sheet.getLastRow(); // 헤더=1행이므로 첫 데이터는 번호 1

    sheet.appendRow([
      rowNum,
      data["이름"]    || "",
      data["연락처"]   || "",
      data["이메일"]   || "",
      data["소속직업"] || "",
      data["코딩경험"] || "",
      data["참가동기"] || "",
      data["제출시간"] || new Date().toLocaleString("ko-KR"),
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ result: "success" }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    console.error(err);
    return ContentService
      .createTextOutput(JSON.stringify({ result: "error", message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ----------------------------------------------------------
// doGet: 브라우저에서 URL 열어 배포 정상 여부 확인용
// ----------------------------------------------------------
function doGet(e) {
  return ContentService
    .createTextOutput(JSON.stringify({ status: "Apps Script is running ✅" }))
    .setMimeType(ContentService.MimeType.JSON);
}
