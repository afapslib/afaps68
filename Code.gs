/**
 * ระบบส่งงานวิดีโอแนะนำหนังสือน่าอ่าน นตท. ชั้นปีที่ 2
 * Google Sheet: 1YELwuVfYulq99rqLKkyy1nTiWFRJBdohsi_kgBL9vAM
 * Worksheet: 68
 * Columns: A ชื่อ, B นามสกุล, C ชั้นปี, D ตอน, E เลขที่,
 *          F User, G สถานะ (0/1), H Link URL
 */
const SPREADSHEET_ID = '1YELwuVfYulq99rqLKkyy1nTiWFRJBdohsi_kgBL9vAM';
const SHEET_NAME = '68';
const FIRST_DATA_ROW = 2; // แถวที่ 1 เป็นหัวตาราง

function doGet(e) {
  const p = e && e.parameter ? e.parameter : {};
  const callback = String(p.callback || '');
  let result;
  try {
    const action = String(p.action || '');
    const user = String(p.user || '').trim();
    if (!/^\d{4}$/.test(user)) throw new Error('กรุณากรอก User เป็นตัวเลข 4 หลัก');

    if (action === 'lookup') {
      result = lookupStudent_(user);
    } else if (action === 'update') {
      result = updateSubmission_(user, String(p.url || '').trim());
    } else {
      throw new Error('ไม่พบคำสั่งที่ต้องการ');
    }
  } catch (err) {
    result = { ok: false, message: err.message || 'เกิดข้อผิดพลาดในระบบ' };
  }

  const json = JSON.stringify(result);
  // JSONP สำหรับให้ GitHub Pages เรียกใช้งานข้ามโดเมน
  if (callback && /^[A-Za-z_$][0-9A-Za-z_$]*$/.test(callback)) {
    return ContentService.createTextOutput(callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

function lookupStudent_(user) {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < FIRST_DATA_ROW) throw new Error('ยังไม่มีข้อมูลนักเรียนในฐานข้อมูล');

  // ใช้ getDisplayValues() เพื่อรักษาเลข 0 ที่อยู่ด้านหน้า
  const rows = sheet.getRange(FIRST_DATA_ROW, 1, lastRow - FIRST_DATA_ROW + 1, 8).getDisplayValues();
  const matches = [];
  rows.forEach((r, i) => {
    if (String(r[5]).trim() === user) matches.push({ row: FIRST_DATA_ROW + i, values: r });
  });
  if (matches.length === 0) throw new Error('ไม่พบ User นี้ในฐานข้อมูล กรุณาตรวจสอบอีกครั้ง');
  if (matches.length > 1) throw new Error('พบ User ซ้ำในฐานข้อมูล กรุณาติดต่อผู้ดูแลระบบ');

  const r = matches[0].values;
  return {
    ok: true,
    student: {
      first: r[0], last: r[1], year: r[2], platoon: r[3], number: r[4],
      status: r[6] || '0', url: r[7] || ''
    }
  };
}

function updateSubmission_(user, url) {
  if (!/^https?:\/\/\S+$/i.test(url)) throw new Error('กรุณากรอก Link URL ที่ถูกต้อง');
  if (url.length > 2000) throw new Error('URL มีความยาวเกินกำหนด');

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < FIRST_DATA_ROW) throw new Error('ไม่พบข้อมูลนักเรียน');
    const rows = sheet.getRange(FIRST_DATA_ROW, 1, lastRow - FIRST_DATA_ROW + 1, 8).getDisplayValues();
    const matches = [];
    rows.forEach((r, i) => { if (String(r[5]).trim() === user) matches.push(FIRST_DATA_ROW + i); });
    if (matches.length === 0) throw new Error('ไม่พบ User นี้ในฐานข้อมูล');
    if (matches.length > 1) throw new Error('พบ User ซ้ำในฐานข้อมูล กรุณาติดต่อผู้ดูแลระบบ');

    const row = matches[0];
    sheet.getRange(row, 8).setNumberFormat('@').setValue(url); // H: Link URL
    sheet.getRange(row, 7).setValue(1);                        // G: สถานะส่งงาน
    SpreadsheetApp.flush();
    return { ok: true, message: 'ส่งงานเรียบร้อย' };
  } finally {
    lock.releaseLock();
  }
}

function getSheet_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) throw new Error('ไม่พบชีตชื่อ ' + SHEET_NAME);
  return sheet;
}

/** ทดสอบการเชื่อมต่อจากหน้า Apps Script ด้วยการกด Run */
function testConnection() {
  const sheet = getSheet_();
  Logger.log('Connected: ' + sheet.getName() + ', rows=' + sheet.getLastRow());
}