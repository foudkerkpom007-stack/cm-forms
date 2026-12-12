/* Apps Script (Web App) สำหรับรับรายงานประจำวันจากหน้าผู้รับจ้าง
 * วิธีตั้งค่า (ทำครั้งเดียวโดยผู้ควบคุมงาน):
 *  1. สร้าง Google Sheet ใหม่ แล้วเปิด Extensions > Apps Script วางโค้ดนี้
 *  2. Deploy > New deployment > Web app
 *     Execute as: Me   |   Who has access: Anyone
 *  3. คัดลอก URL ที่ลงท้ายด้วย /exec ไปวางในตัวแปร SHEET_URL ของหน้าผู้รับจ้าง
 * ข้อมูลทุกรายการจะถูกเก็บเป็นแถวในชีต "reports" พร้อม JSON ดิบ
 *
 * ความปลอดภัย (ปรับ 12 ธ.ค. 69):
 *  - รหัสลิงก์ sig() คำนวณได้จากโค้ดสาธารณะ จึงใช้กันพิมพ์ผิดได้เท่านั้น ไม่ใช่รหัสลับ
 *  - การอ่านรายงาน (?action=list) ต้องมีรหัสลับ READ_KEY ที่ตั้งใน
 *    Project Settings > Script properties เท่านั้น ถ้าไม่ตั้ง จะปิดการอ่านทั้งหมด
 *  - ห้ามใส่ READ_KEY ในไฟล์ใดๆ ของ repo นี้ เพราะ repo เป็นสาธารณะ
 *  - รับเฉพาะรายงานขนาดไม่เกิน MAX_BYTES และวันที่รูปแบบ YYYY-MM-DD
 */

const SHEET_NAME = 'reports';
const HEADERS = ['received_at', 'pid', 'date', 'by', 'json'];
const MAX_BYTES = 20000;

function readKey_() {
  return PropertiesService.getScriptProperties().getProperty('READ_KEY') || '';
}

/* ลายเซ็นของโครงการ ต้องตรงกับฟังก์ชัน sig() ในหน้าผู้รับจ้าง (FNV-1a บน 'cmr-link|' + รหัส) */
function sig_(p) {
  var h = 2166136261;
  var s = 'cmr-link|' + p;
  for (var i = 0; i < s.length; i++) {
    h ^= s.charCodeAt(i);
    h = Math.imul(h, 16777619) >>> 0;
  }
  var t = (h >>> 0).toString(36);
  while (t.length < 7) t = '0' + t;
  return t.slice(-5);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    var raw = (e && e.postData && e.postData.contents) || '';
    if (raw.length > MAX_BYTES) return json_({ ok: false, error: 'too_large' });
    var d = JSON.parse(raw);
    if (!d || d.v !== 1 || !/^p\d{2}$/.test(d.p || '')) return json_({ ok: false, error: 'bad_payload' });
    if (d.d && !/^\d{4}-\d{2}-\d{2}$/.test(d.d)) return json_({ ok: false, error: 'bad_date' });
    if (d.s !== sig_(d.p)) return json_({ ok: false, error: 'bad_signature' });

    var sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = SpreadsheetApp.getActive().insertSheet(SHEET_NAME);
      sheet.appendRow(HEADERS);
    }
    sheet.appendRow([new Date(), d.p, d.d || '', d.by || '', JSON.stringify(d)]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: 'server_error' });
  }
}

/* ตรวจว่า Web App ทำงาน หรืออ่านรายงานของโครงการ
 * ?action=list&p=p02&key=<READ_KEY> คืนรายการรายงานทั้งหมดของโครงการนั้น
 * (เดิมใช้ลายเซ็นโครงการ ซึ่งใครก็คำนวณได้ จึงเปลี่ยนเป็นรหัสลับใน Script properties)
 */
function doGet(e) {
  var q = (e && e.parameter) || {};
  if (q.action !== 'list') return json_({ ok: true, service: 'cm-reports' });
  var k = readKey_();
  if (!k || q.key !== k) return json_({ ok: false, error: 'forbidden' });
  if (!/^p\d{2}$/.test(q.p || '')) return json_({ ok: false, error: 'bad_project' });
  var sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) return json_({ ok: true, rows: [] });
  var rows = sheet.getDataRange().getValues().slice(1)
    .filter(function (r) { return r[1] === q.p; })
    .map(function (r) { return { received_at: r[0], pid: r[1], date: r[2], by: r[3], data: JSON.parse(r[4] || '{}') }; });
  return json_({ ok: true, rows: rows });
}
