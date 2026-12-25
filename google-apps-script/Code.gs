/**
 * Google Apps Script — Backend MIỄN PHÍ cho Hệ thống Đo & Xếp Hạng Thưa Đáp Thánh Lễ
 * Hỗ trợ:
 * - Lưu dữ liệu từng giây của các lớp (sheet DuLieuThuaDap)
 * - Lưu lịch sử điểm tổng hợp qua nhiều Chúa nhật (sheet LichSuTuan)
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
const HISTORY_SHEET_NAME = 'LichSuTuan';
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
      'data_4',
      'block_name',
      'student_count'
    ]);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateHistorySheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(HISTORY_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(HISTORY_SHEET_NAME);
    sheet.appendRow([
      'saved_at',
      'session_date',
      'class_code',
      'class_name',
      'block_name',
      'student_count',
      'score',
      'avg_delta_db',
      'consistency_pct',
      'status'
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
 * - Mặc định: lưu dữ liệu ghi âm theo giây của 1 lớp
 * - action === 'save_history': lưu bảng điểm tổng hợp của 1 Chúa nhật vào sheet LichSuTuan
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);

    const rawBody = e && e.postData && e.postData.contents ? e.postData.contents : '';
    if (!rawBody) {
      return jsonOut({ ok: false, error: 'Empty payload' });
    }

    const payload = JSON.parse(rawBody);

    // Chế độ lưu lịch sử điểm tổng hợp nhiều Chúa nhật
    if (payload.action === 'save_history') {
      const sessionDate = String(payload.sessionDate || new Date().toISOString().slice(0, 10)).slice(0, 10);
      const rows = Array.isArray(payload.rows) ? payload.rows : [];
      if (!rows.length) {
        return jsonOut({ ok: false, error: 'No ranking rows provided' });
      }

      const hSheet = getOrCreateHistorySheet();
      // Xóa các dòng cũ cùng ngày sessionDate để cập nhật lại bản mới nhất
      const lastH = hSheet.getLastRow();
      if (lastH > 1) {
        const existing = hSheet.getRange(2, 2, lastH - 1, 1).getValues();
        for (let i = existing.length - 1; i >= 0; i--) {
          if (String(existing[i][0] || '').slice(0, 10) === sessionDate) {
            hSheet.deleteRow(i + 2);
          }
        }
      }

      const nowIso = new Date().toISOString();
      const newRows = rows.map(r => [
        nowIso,
        sessionDate,
        String(r.code || '').trim().toUpperCase(),
        String(r.name || r.code || '').trim(),
        String(r.block || '').trim(),
        Number(r.students || 0),
        Number(r.score || 0),
        Number(r.avgDelta || 0),
        Number(r.consistency || 0),
        String(r.status || '')
      ]);
      hSheet.getRange(hSheet.getLastRow() + 1, 1, newRows.length, 10).setValues(newRows);

      return jsonOut({ ok: true, saved: newRows.length, sessionDate: sessionDate });
    }

    // Chế độ mặc định: lưu bản ghi của 1 lớp
    const sessionDate = String(payload.sessionDate || new Date().toISOString().slice(0, 10)).slice(0, 10);
    const classCode = String(payload.classCode || 'UNKNOWN').trim().toUpperCase();
    const className = String(payload.className || classCode).trim();
    const blockName = String(payload.block || '').trim();
    const studentCount = Number(payload.students || 0);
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
      chunks[3] || '',
      blockName,
      studentCount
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
 * - GET ?action=history -> Trả lịch sử điểm nhiều Chúa nhật
 * - GET ?date=YYYY-MM-DD -> Trả toàn bộ bản ghi các lớp trong ngày đó
 */
function doGet(e) {
  try {
    const params = (e && e.parameter) || {};
    const action = params.action || '';

    if (action === 'history') {
      const hSheet = getOrCreateHistorySheet();
      const lastH = hSheet.getLastRow();
      if (lastH <= 1) {
        return jsonOut({ ok: true, history: [] });
      }
      const rows = hSheet.getRange(2, 1, lastH - 1, 10).getValues();
      const history = rows.map(r => ({
        savedAt: String(r[0] || ''),
        sessionDate: String(r[1] || '').slice(0, 10),
        code: String(r[2] || '').trim().toUpperCase(),
        name: String(r[3] || ''),
        block: String(r[4] || ''),
        students: Number(r[5] || 0),
        score: Number(r[6] || 0),
        avgDelta: Number(r[7] || 0),
        consistency: Number(r[8] || 0),
        status: String(r[9] || '')
      })).filter(r => r.sessionDate && r.code);
      return jsonOut({ ok: true, history: history });
    }

    const sheet = getOrCreateSheet();
    const lastRow = sheet.getLastRow();
    if (lastRow <= 1) {
      return jsonOut({ ok: true, dates: [], sessions: [] });
    }

    const maxCols = Math.max(15, sheet.getLastColumn());
    const values = sheet.getRange(2, 1, lastRow - 1, maxCols).getValues();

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
        samples: samples,
        block: String(r[15] || ''),
        students: Number(r[16] || 0)
      };
    });

    const sessions = Object.keys(latestByClass).map(k => latestByClass[k]);
    return jsonOut({ ok: true, date: targetDate, dates: dates, sessions: sessions });
  } catch (err) {
    return jsonOut({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}
