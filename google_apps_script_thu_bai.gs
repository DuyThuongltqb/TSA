/**
 * GOOGLE APPS SCRIPT THU BÀI THI THỬ TSA (ĐH BÁCH KHOA HÀ NỘI)
 * Tác giả cấu hình: Duy Thuong - THPT Le Thuy
 *
 * HƯỚNG DẪN CÀI ĐẶT NHANH (30 GIÂY):
 * 1. Mở Google Sheets mới -> vào menu "Tiện ích mở rộng" (Extensions) -> "Apps Script".
 * 2. Xóa toàn bộ mã mặc định và dán toàn bộ đoạn mã này vào.
 * 3. Bấm "Triển khai" (Deploy) -> "Triển khai mới" (New deployment).
 * 4. Chọn loại: "Ứng dụng web" (Web app):
 *    - Thực thi dưới tư cách (Execute as): Tôi (Me)
 *    - Người có quyền truy cập (Who has access): Bất kỳ ai (Anyone)
 * 5. Bấm "Triển khai" (Deploy), cấp quyền và sao chép URL dạng:
 *    https://script.google.com/macros/s/...../exec
 */

const SHEET_NAME = "KetQua_TSA";

const HEADERS = [
  "Thời điểm nộp",
  "Họ và tên",
  "Số báo danh (SBD)",
  "Đề thi",
  "Tổng điểm",
  "Tư duy Toán học",
  "Tư duy Đọc hiểu",
  "Tư duy Khoa học",
  "Số câu đúng",
  "Thời gian làm",
  "Số lần vi phạm",
  "Trạng thái",
  "Nhật ký vi phạm"
];

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    const headerRange = sheet.getRange(1, 1, 1, HEADERS.length);
    headerRange
      .setBackground("#1B365D")
      .setFontColor("#FFFFFF")
      .setFontWeight("bold")
      .setHorizontalAlignment("center");
    sheet.setFrozenRows(1);
    sheet.setColumnWidths(1, 1, 155);
    sheet.setColumnWidths(2, 1, 190);
    sheet.setColumnWidths(3, 1, 130);
    sheet.setColumnWidths(4, 1, 260);
    sheet.setColumnWidths(5, 6, 115);
    sheet.setColumnWidths(11, 1, 115);
    sheet.setColumnWidths(12, 1, 165);
    sheet.setColumnWidths(13, 1, 280);
  }
  return sheet;
}

function doGet() {
  return ContentService
    .createTextOutput(JSON.stringify({
      ok: true,
      service: "TSA Google Sheets Collector",
      sheet: SHEET_NAME,
      timestamp: new Date().toISOString()
    }))
    .setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : "{}";
    const data = JSON.parse(raw);

    const sheet = getOrCreateSheet_();
    const nowFormatted = Utilities.formatDate(new Date(), "Asia/Ho_Chi_Minh", "dd/MM/yyyy HH:mm:ss");

    const row = [
      data.thoiDiemNop || nowFormatted,
      data.hoTen || "",
      data.sbd || "",
      data.tenDe || "",
      data.diemTong !== undefined ? data.diemTong : (data.diem !== undefined ? data.diem : ""),
      data.diemToan !== undefined ? data.diemToan : "",
      data.diemDoc !== undefined ? data.diemDoc : "",
      data.diemKhoaHoc !== undefined ? data.diemKhoaHoc : "",
      data.soCauDung || "",
      data.thoiGianLam || "",
      data.viPham !== undefined ? data.viPham : 0,
      data.trangThai || "Đã nộp bài",
      data.nhatKyViPham || ""
    ];

    sheet.appendRow(row);

    // Tô màu cảnh báo nhẹ nếu có vi phạm quy chế
    if (Number(data.viPham || 0) > 0) {
      const lastRow = sheet.getLastRow();
      sheet.getRange(lastRow, 11, 1, 2).setBackground("#FEE2E2").setFontColor("#991B1B").setFontWeight("bold");
    }

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true, row: sheet.getLastRow() }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    try { lock.releaseLock(); } catch (ignore) {}
  }
}
