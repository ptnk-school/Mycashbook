// ===== บัญชีรายรับรายจ่าย (Google Apps Script) =====
// วางไฟล์นี้ใน Extensions > Apps Script ของ Google Sheet

var DEFAULT_ITEMS = [
  'เงินเดือน', 'บัตรเครดิต', 'Shopee SPay', 'ผ่อนรถ', 'ค่าโทรศัพท์',
  'ให้แม่', 'เงินเก็บของเรา', 'ค่าใช้จ่ายในเดือน', 'เก็บใน Kept', 'รับเงินอื่นๆ'
];
var HEADERS = ['รายการ', 'รายรับ', 'รายจ่าย', 'คงเหลือ', 'รายการย่อย', 'โน้ต'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('บัญชีรายรับรายจ่าย')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// รายชื่อเดือนที่มีอยู่ (ชื่อแท็บรูปแบบ yyyy-MM)
function listMonths() {
  return SpreadsheetApp.getActive().getSheets()
    .map(function (s) { return s.getName(); })
    .filter(function (n) { return /^\d{4}-\d{2}$/.test(n); })
    .sort().reverse();
}

// โหลดข้อมูลเดือน ถ้ายังไม่มี จะสร้างจากรายการประจำ
function getMonth(key) {
  var sh = SpreadsheetApp.getActive().getSheetByName(key);
  if (!sh) {
    return DEFAULT_ITEMS.map(function (n) {
      return { name: n, income: '', expense: '', balance: '', subs: [], note: '' };
    });
  }
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 6).getValues().map(function (r) {
    return {
      name: String(r[0]), income: r[1], expense: r[2], balance: r[3],
      subs: parseSubs(String(r[4])), note: String(r[5])
    };
  });
}

// บันทึกทั้งเดือน
function saveMonth(key, rows) {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(key) || ss.insertSheet(key);
  sh.clear();
  var data = [HEADERS].concat(rows.map(function (r) {
    return [r.name, num(r.income), num(r.expense), num(r.balance),
      (r.subs || []).map(function (s) { return s.name + ': ' + s.amount; }).join(' | '),
      r.note || ''];
  }));
  sh.getRange(1, 1, data.length, 6).setValues(data);
  sh.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#e9e3ff');
  sh.getRange(2, 2, Math.max(rows.length, 1), 3).setNumberFormat('#,##0.00');
  sh.setFrozenRows(1);
  return true;
}

function parseSubs(t) {
  if (!t) return [];
  return t.split('|').map(function (p) {
    var i = p.lastIndexOf(':');
    return { name: p.slice(0, i).trim(), amount: Number(p.slice(i + 1)) || 0 };
  }).filter(function (s) { return s.name; });
}

// รูปพื้นหลัง: ดึงไฟล์จาก Google Drive ตามชื่อไฟล์
var BG_FILE = 'S__3555340.jpg';
function getBg() {
  var files = DriveApp.getFilesByName(BG_FILE);
  if (!files.hasNext()) return '';
  var blob = files.next().getBlob();
  return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
}

function num(v) { return v === '' || v == null ? '' : Number(v); }
