/* Apps Script (Web App) สำหรับรับรายงานประจำวันจากหน้าผู้รับจ้าง
 * วิธีตั้งค่า (ทำครั้งเดียวโดยผู้ควบคุมงาน):
 *  1. สร้าง Google Sheet ใหม่ แล้วเปิด Extensions > Apps Script วางโค้ดนี้
 *  2. Deploy > New deployment > Web app
 *     Execute as: Me   |   Who has access: Anyone
 *  3. คัดลอก URL ที่ลงท้ายด้วย /exec ไปวางในตัวแปร SHEET_URL ของหน้าผู้รับจ้าง
 * ข้อมูลทุกรายการจะถูกเก็บเป็นแถวในชีต "reports" พร้อม JSON ดิบ
 */

const SHEET_NAME = 'reports';
const HEADERS = ['received_at', 'pid', 'date', 'by', 'json'];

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
    var d = JSON.parse(e.postData.contents);
    if (!d || d.v !== 1 || !/^p\d{2}$/.test(d.p || '')) return json_({ ok: false, error: 'bad_payload' });
    if (d.s !== sig_(d.p)) return json_({ ok: false, error: 'bad_signature' });

    var sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = SpreadsheetApp.getActive().insertSheet(SHEET_NAME);
      sheet.appendRow(HEADERS);
    }
    sheet.appendRow([new Date(), d.p, d.d || '', d.by || '', JSON.stringify(d)]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}

/* ตรวจว่า Web App ทำงาน หรืออ่านรายงานของโครงการ
 * ?action=list&p=p02&s=<ลายเซ็นโครงการ> คืนรายการรายงานทั้งหมดของโครงการนั้น
 */
function doGet(e) {
  var q = (e && e.parameter) || {};
  if (q.action !== 'list') return json_({ ok: true, service: 'cm-reports' });
  if (!/^p\d{2}$/.test(q.p || '') || q.s !== sig_(q.p)) return json_({ ok: false, error: 'bad_signature' });
  var sheet = SpreadsheetApp.getActive().getSheetByName(SHEET_NAME);
  if (!sheet) return json_({ ok: true, rows: [] });
  var rows = sheet.getDataRange().getValues().slice(1)
    .filter(function (r) { return r[1] === q.p; })
    .map(function (r) { return { received_at: r[0], pid: r[1], date: r[2], by: r[3], data: JSON.parse(r[4] || '{}') }; });
  return json_({ ok: true, rows: rows });
}
