/**
 * Google Apps Script สำหรับซิงก์ข้อมูล "สถิติอ่านหนังสือของอิโน" กับ Google Sheets
 * วิธีใช้:
 * 1) เปิด Google Sheet ใหม่ > ส่วนขยาย (Extensions) > Apps Script
 * 2) ลบโค้ดเดิมออกทั้งหมด แล้ววางโค้ดนี้ลงไป
 * 3) (แนะนำ) เปลี่ยนค่า SECRET_TOKEN ด้านล่างเป็นรหัสส่วนตัวของอิโน เพื่อกันคนอื่นส่งข้อมูลมาเขียนทับ
 * 4) กด Deploy > New deployment > เลือก Web app
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5) กด Deploy แล้วคัดลอก Web app URL ไปวางในหน้า "สำรองข้อมูล" ของแอป
 */

const SECRET_TOKEN = ''; // เว้นว่างไว้ได้ หรือตั้งรหัสลับ เช่น 'ino-2026-secret'

const BOOK_HEADERS = ['id', 'bookName', 'pages', 'date', 'startTime', 'endTime', 'durationMinutes', 'note'];
const VIDEO_HEADERS = ['id', 'instructor', 'clipTitle', 'minutes', 'watchCount', 'date', 'note'];

function getOrCreateSheet(ss, name, headers) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sheet;
}

function isAuthorized(token) {
  if (!SECRET_TOKEN) return true;
  return String(token || '') === String(SECRET_TOKEN);
}

function jsonOutput(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function readRows(sheet, headers) {
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];
  const values = sheet.getRange(2, 1, lastRow - 1, headers.length).getDisplayValues();
  return values
    .filter((row) => row[0] !== '')
    .map((row) => {
      const item = {};
      headers.forEach((h, i) => {
        if (['pages', 'durationMinutes', 'minutes', 'watchCount'].includes(h)) {
          item[h] = Number(row[i]) || 0;
        } else {
          item[h] = row[i] || '';
        }
      });
      return item;
    });
}

function writeRows(sheet, headers, items) {
  sheet.clearContents();
  sheet.appendRow(headers);
  sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  if (items && items.length > 0) {
    const rows = items.map((item) => headers.map((h) => item[h] !== undefined && item[h] !== null ? item[h] : ''));
    sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  }
}

function doGet(e) {
  const token = (e && e.parameter && e.parameter.token) || '';
  if (!isAuthorized(token)) {
    return jsonOutput({ ok: false, error: 'รหัสผ่านซิงก์ไม่ถูกต้อง (Unauthorized)' });
  }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const booksSheet = getOrCreateSheet(ss, 'books', BOOK_HEADERS);
  const videosSheet = getOrCreateSheet(ss, 'videos', VIDEO_HEADERS);
  return jsonOutput({
    ok: true,
    updatedAt: new Date().toISOString(),
    books: readRows(booksSheet, BOOK_HEADERS),
    videos: readRows(videosSheet, VIDEO_HEADERS)
  });
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const payload = JSON.parse(raw);
    if (!isAuthorized(payload.token)) {
      return jsonOutput({ ok: false, error: 'รหัสผ่านซิงก์ไม่ถูกต้อง (Unauthorized)' });
    }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const booksSheet = getOrCreateSheet(ss, 'books', BOOK_HEADERS);
    const videosSheet = getOrCreateSheet(ss, 'videos', VIDEO_HEADERS);

    if (payload.action === 'sync_all') {
      const books = Array.isArray(payload.books) ? payload.books : [];
      const videos = Array.isArray(payload.videos) ? payload.videos : [];
      writeRows(booksSheet, BOOK_HEADERS, books);
      writeRows(videosSheet, VIDEO_HEADERS, videos);
      return jsonOutput({
        ok: true,
        updatedAt: new Date().toISOString(),
        booksCount: books.length,
        videosCount: videos.length
      });
    }

    return jsonOutput({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonOutput({ ok: false, error: String(err) });
  }
}
