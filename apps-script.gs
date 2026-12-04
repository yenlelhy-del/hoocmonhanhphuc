// Google Apps Script: nhận đăng ký từ landing page "Hoocmon Hạnh Phúc" và ghi vào Google Sheet.
// Cách dùng: xem README.md, mục "Bước 1".

const SHEET_NAME = 'Dang ky';

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow(['Thời gian', 'Họ tên', 'SĐT (Zalo)', 'Năm sinh', 'Câu hỏi cho bác sĩ',
                       'Nguồn', 'Đồng ý tổng hợp quiz', 'Điểm quiz', 'Mức quiz', 'Người giới thiệu']);
      sheet.setFrozenRows(1);
    }
    const p = e.parameter || {};
    const clean = v => String(v || '').slice(0, 1000).replace(/^[=+\-@]/, "'$&");
    sheet.appendRow([
      Utilities.formatDate(new Date(), 'Asia/Ho_Chi_Minh', 'dd/MM/yyyy HH:mm:ss'), clean(p.name), "'" + clean(p.phone), clean(p.birthYear), clean(p.question),
      clean(p.source), clean(p.consent), clean(p.quizScore), clean(p.quizLevel), clean(p.referrer)
    ]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
