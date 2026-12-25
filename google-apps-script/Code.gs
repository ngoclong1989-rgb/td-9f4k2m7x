/**
 * Google Apps Script — Backend MIỄN PHÍ cho Hệ thống Đo & Xếp Hạng Thưa Đáp Thánh Lễ
 * Cách cài đặt (chỉ làm 1 lần, ~3 phút):
 * 1. Tạo 1 Google Sheet mới trên Google Drive.
 * 2. Vào Tiện ích mở rộng (Extensions) > Apps Script.
 * 3. Xóa mã mặc định, dán toàn bộ file này vào và bấm Lưu (Ctrl+S / Cmd+S).
 * 4. Bấm Triển khai (Deploy) > Tùy chọn triển khai mới (New deployment):
 *    - Loại: Ứng dụng web (Web app)
 *    - Thực thi dưới dạng (Execute as): Tôi (Me)
 *    - Ai có quyền truy cập (Who has access): Bất kỳ ai (Anyone)
 * 5. Copy đường link Web App (https://script.google.com/macros/s/.../exec) dán vào tab "Cài đặt".
 */

const SHEET_NAME = 'DuLieuThuaDap';
const CHUNK_SIZE = 40000; // Giới hạn 1 ô Google Sheets là 50.000 ký tự -> cắt nhỏ an toàn

function getOrCreateSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow([
      'received_at',
      'session_date',
      'class_code',
      'class_name',
      'device_id',
      'start_epoch',
      'duration_sec',
      'sample_count',
      'chunk_count',
      'avg_mid_db',
      'base_mid_db',
      'data_1',
      'data_2',
      'data_3',
      'data_4'
    ]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Nhận dữ liệu từ điện thoại các lớp gửi lên (POST dạng text/plain để tránh lỗi CORS preflight)
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    // Chờ tối đa 25 giây nếu nhiều lớp bấm gửi cùng lúc cuối lễ
    lock.waitLock(25000);

    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : '';
    if (!rawBody) {
      return jsonOut({ ok: false, error: 'Empty payload' });
    }

    const payload = JSON.parse(rawBody);
    const sessionDate = String(payload.sessionDate || new Date().toISOString().slice(0, 10));
    const classCode = String(payload.classCode || 'UNKNOWN').trim().toUpperCase();
    const className = String(payload.className || classCode).trim();
    const deviceId = String(payload.deviceId || '').trim();
    const startEpoch = Number(payload.startEpoch || 0);
    const durationSec = Number(payload.durationSec || 0);
    const samples = Array.isArray(payload.samples) ? payload.samples : [];
    const avgMidDb = Number(payload.avgMidDb || 0);
    const baseMidDb = Number(payload.baseMidDb || 0);

    const serialized = JSON.stringify(samples);
    const chunks = [];
    for (let i = 0; i < serialized.length; i += CHUNK_SIZE) {
      chunks.push(serialized.slice(i, i + CHUNK_SIZE));
    }

    const sheet = getOrCreateSheet();
    sheet.appendRow([
      new Date().toISOString(),
      sessionDate,
      classCode,
      className,
      deviceId,
      startEpoch,
      durationSec,
      samples.length,
      chunks.length,
      avgMidDb,
      baseMidDb,
      chunks[0] || '',
      chunks[1] || '',
      chunks[2] || '',
      chunks[3] || ''
    ]);

    return jsonOut({
      ok: true,
      sessionDate: sessionDate,
      classCode: classCode,
      sampleCount: samples.length,
      chunks: chunks.length
    });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

/**
 * Trang Xếp hạng tự động lấy dữ liệu về:
 * - GET ?action=dates -> Trả danh sách ngày có dữ liệu
 * - GET ?date=YYYY-MM-DD -> Trả toàn bộ bản ghi các lớp trong ngày đó (lấy bản mới nhất nếu trùng mã lớp + thiết bị)
 */
function doGet(e) {
  try {
    const sheet = getOrCreateSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return jsonOut({ ok: true, dates: [], sessions: [] });
    }

    const params = (e && e.parameter) || {};
    const action = params.action || '';
    const values = sheet.getRange(2, 1, lastRow - 1, 15).getValues();

    const dateSet = {};
    values.forEach(r => {
      const d = String(r[1] || '').slice(0, 10);
      if (d) dateSet[d] = (dateSet[d] || 0) + 1;
    });
    const dates = Object.keys(dateSet).sort().reverse();

    if (action === 'dates') {
      return jsonOut({ ok: true, dates: dates, counts: dateSet });
    }

    const targetDate = params.date ? String(params.date).slice(0, 10) : (dates[0] || '');
    const latestByClass = {};

    values.forEach(r => {
      const d = String(r[1] || '').slice(0, 10);
      if (targetDate && d !== targetDate) return;

      const classCode = String(r[2] || '').trim().toUpperCase();
      if (!classCode) return;

      const combined = String(r[11] || '') + String(r[12] || '') + String(r[13] || '') + String(r[14] || '');
      let samples = [];
      try {
        samples = combined ? JSON.parse(combined) : [];
      } catch (_) {
        samples = [];
      }

      // Lưu bản mới nhất theo mã lớp (nếu gửi lại lần 2 thì lấy bản sau)
      latestByClass[classCode] = {
        receivedAt: String(r[0] || ''),
        sessionDate: d,
        classCode: classCode,
        className: String(r[3] || classCode),
        deviceId: String(r[4] || ''),
        startEpoch: Number(r[5] || 0),
        durationSec: Number(r[6] || 0),
        sampleCount: Number(r[7] || samples.length),
        avgMidDb: Number(r[9] || 0),
        baseMidDb: Number(r[10] || 0),
        samples: samples
      };
    });

    const sessions = Object.keys(latestByClass).map(k => latestByClass[k]);
    return jsonOut({ ok: true, date: targetDate, dates: dates, sessions: sessions });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}
