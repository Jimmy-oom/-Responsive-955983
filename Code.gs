/**
 * ============================================================================
 * นวัตกรรมการเรียนรู้ วิทยาการคำนวณ ม.4 — Google Apps Script Backend
 * ----------------------------------------------------------------------------
 * - รับข้อมูลลงทะเบียน/ผลการเรียนจาก Index.html ผ่าน doPost (no-cors)
 * - บันทึก/อัปเดตลง Google Sheet (แท็บ "records")
 * - doGet() เปิดหน้าเว็บแอป
 * - ต้องตั้งค่า SPREADSHEET_ID ใน Script Properties ก่อนใช้งาน
 * ============================================================================
 */

const PROP = {
  SPREADSHEET_ID: 'SPREADSHEET_ID',
  SHEET_NAME: 'SHEET_NAME',
  ORG_NAME: 'ORG_NAME',
  ADMIN_TOKEN: 'ADMIN_TOKEN'
};
const SHEET_HEADERS = [
  'userId', 'วันที่บันทึก', 'ชื่อ', 'นามสกุล', 'เลขที่/รหัส', 'ห้องเรียน/หน่วยงาน', 'บทบาท',
  'บทเรียนที่อ่าน', 'คะแนนก่อนเรียน', 'คะแนนหลังเรียน', 'คะแนนเกม',
  'ผลการประเมิน', 'ข้อเสนอแนะ', 'รหัสเกียรติบัตร', 'วันที่ออกบัตร', 'อัปเดตล่าสุด'
];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('นวัตกรรมการเรียนรู้ วิทยาการคำนวณ ม.4')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  try {
    const body = JSON.parse(e && e.postData && e.postData.contents ? e.postData.contents : '{}');
    if (body.action === 'saveRecord') {
      return json({ ok: true, saved: saveRecord(body.record || {}) });
    }
    if (body.action === 'listRecords') {
      return json(listRecords(body.token));
    }
    if (body.action === 'ping') {
      return json({ ok: true, message: 'connected' });
    }
    return json({ ok: false, message: 'action ไม่รู้จัก' });
  } catch (err) {
    return json({ ok: false, message: err && err.message ? err.message : String(err) });
  }
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function prop(key, fallback) {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  return (v === null || v === undefined || v === '') ? fallback : v;
}

function getSheet() {
  const id = prop(PROP.SPREADSHEET_ID, '');
  if (!id || id.indexOf('PASTE_') === 0) {
    throw new Error('ยังไม่ได้ตั้งค่า SPREADSHEET_ID ใน Script Properties');
  }
  const ss = SpreadsheetApp.openById(id);
  const name = prop(PROP.SHEET_NAME, 'records');
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function ensureHeaders(sheet) {
  const lastCol = sheet.getLastColumn();
  if (lastCol < SHEET_HEADERS.length) {
    sheet.getRange(1, 1, 1, SHEET_HEADERS.length).setValues([SHEET_HEADERS]);
  }
}

function saveRecord(r) {
  const sheet = getSheet();
  ensureHeaders(sheet);
  const values = sheet.getDataRange().getValues();
  const id = String(r.userId || '').trim();
  if (!id) throw new Error('ไม่พบ userId ของผู้เรียน');

  let row = -1;
  for (let i = 1; i < values.length; i++) {
    if (String(values[i][0]).trim() === id) { row = i + 1; break; }
  }
  const data = [[
    id,
    r.createdAt || new Date().toISOString(),
    r.firstName || '', r.lastName || '', r.studentId || '', r.classroom || '', r.role || '',
    Array.isArray(r.lessonRead) ? r.lessonRead.join(', ') : '',
    r.preScore === null || r.preScore === undefined ? '' : r.preScore,
    r.postScore === null || r.postScore === undefined ? '' : r.postScore,
    r.gameScore === null || r.gameScore === undefined ? '' : r.gameScore,
    r.evaluation ? JSON.stringify(r.evaluation) : '',
    r.suggestion || '', r.certId || '', r.certDate || '', r.updatedAt || new Date().toISOString()
  ]];
  if (row === -1) {
    sheet.appendRow(data[0]);
  } else {
    sheet.getRange(row, 1, 1, SHEET_HEADERS.length).setValues(data);
  }
  return row === -1 ? 'created' : 'updated';
}

/** อ่านข้อมูลทั้งหมดสำหรับหน้ารายงานผู้ดูแล (ต้องใช้ ADMIN_TOKEN ถ้าตั้งค่าไว้) */
function listRecords(token) {
  const expected = prop(PROP.ADMIN_TOKEN, '');
  if (expected && String(token || '') !== expected) {
    return { ok: false, message: 'รหัสผู้ดูแลไม่ถูกต้อง' };
  }
  const sheet = getSheet();
  if (sheet.getLastRow() < 2) return { ok: true, records: [] };
  const values = sheet.getDataRange().getValues();
  const headers = values[0].map(function (h) { return String(h).trim(); });
  const pos = {};
  headers.forEach(function (h, i) { pos[h] = i; });
  const num = function (v) { return v === '' || v === null || v === undefined ? null : Number(v); };
  const records = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const id = String(row[pos['userId']] || '').trim();
    if (!id) continue;
    let evaluation = null;
    try {
      const raw = row[pos['ผลการประเมิน']];
      if (raw) evaluation = JSON.parse(raw);
    } catch (e) { evaluation = null; }
    records.push({
      userId: id,
      createdAt: String(row[pos['วันที่บันทึก']] || ''),
      firstName: String(row[pos['ชื่อ']] || ''),
      lastName: String(row[pos['นามสกุล']] || ''),
      studentId: String(row[pos['เลขที่/รหัส']] || ''),
      classroom: String(row[pos['ห้องเรียน/หน่วยงาน']] || ''),
      role: String(row[pos['บทบาท']] || ''),
      lessonRead: String(row[pos['บทเรียนที่อ่าน']] || '').split(',').map(function (s) { return s.trim(); }).filter(Boolean).map(Number),
      preScore: num(row[pos['คะแนนก่อนเรียน']]),
      postScore: num(row[pos['คะแนนหลังเรียน']]),
      gameScore: num(row[pos['คะแนนเกม']]),
      evaluation: evaluation,
      suggestion: String(row[pos['ข้อเสนอแนะ']] || ''),
      certId: String(row[pos['รหัสเกียรติบัตร']] || ''),
      certDate: String(row[pos['วันที่ออกบัตร']] || ''),
      updatedAt: String(row[pos['อัปเดตล่าสุด']] || '')
    });
  }
  return { ok: true, records: records };
}

/** รันครั้งแรกจาก Editor เพื่อสร้างหัวตาราง */
function setupSheet() {
  const sheet = getSheet();
  ensureHeaders(sheet);
  return 'สร้าง/ตรวจสอบหัวตารางเรียบร้อย: ' + sheet.getName();
}

/** ตั้งค่าครั้งแรก: QUICK_SETUP('SpreadsheetIDจริง', 'รหัสผู้ดูแลที่สุ่ม') */
function QUICK_SETUP(spreadsheetId, adminToken) {
  if (!spreadsheetId || spreadsheetId.indexOf('PASTE_') === 0) {
    throw new Error('กรุณาส่ง Spreadsheet ID จริง เช่น QUICK_SETUP("1AbC...xyz")');
  }
  PropertiesService.getScriptProperties().setProperties({
    SPREADSHEET_ID: spreadsheetId,
    SHEET_NAME: 'records',
    ORG_NAME: 'โรงเรียนตัวอย่าง',
    ADMIN_TOKEN: adminToken || ''
  });
  Logger.log('ตั้งค่าแล้ว — แนะนำให้รัน setupSheet() ครั้งแรกด้วย');
}
