/**
 * ที่รับข้อมูล "แจ้งอัปเดต" สำหรับหน้า GitHub Pages ของ CRZ3CT
 * ใช้คู่กับ Google Sheet 1 ไฟล์ (ดูขั้นตอนใน SETUP.md)
 *
 * - ผู้เข้าชมส่งข้อมูลเข้ามาที่แท็บ Suggestions (ยังไม่ขึ้นในหน้าเว็บ)
 * - เจ้าของติ๊กช่อง "อนุมัติ" (คอลัมน์ H) ข้อมูลจึงขึ้นในหน้าเว็บ
 * - รับเฉพาะลำดับ 1-121 และสถานะ called / waived / revoked
 *   (หน้าเว็บจะใช้ข้อมูลที่อนุมัติแล้วกับคนที่ยังอยู่ในสถานะ "รอเรียก" เท่านั้น)
 */
var SHEET_NAME = 'Suggestions';
var HEADERS = ['เวลาที่ส่ง', 'ลำดับ', 'ชื่อ (จากหน้าเว็บ)', 'สถานะ', 'รอบ', 'สถานที่เรียกบรรจุ', 'ที่มา/หมายเหตุ', 'อนุมัติ', 'เวลาอนุมัติ'];
var STATUSES = ['called', 'waived', 'revoked'];
var MAX_PER_MINUTE = 20;

/** รันฟังก์ชันนี้ 1 ครั้งหลังวางโค้ด เพื่อสร้างแท็บและช่องติ๊กอนุมัติ */
function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange(2, 8, 998, 1).insertCheckboxes();
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function clean_(v, max) {
  v = (v == null ? '' : String(v)).replace(/[\u0000-\u001f]/g, ' ').trim();
  // กันสูตรในชีต (=, +, -, @) ไม่ให้ถูกรันเมื่อเปิดดู
  if (/^[=+\-@]/.test(v)) v = "'" + v;
  return v.slice(0, max);
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var d = JSON.parse(e.postData.contents);

    if (d.website) return json_({ ok: true }); // ช่องดักบอท: คนจริงไม่กรอก

    var cache = CacheService.getScriptCache();
    var key = 'n' + Math.floor(Date.now() / 60000);
    var n = Number(cache.get(key) || 0);
    if (n >= MAX_PER_MINUTE) return json_({ ok: false, error: 'rate_limited' });
    cache.put(key, String(n + 1), 120);

    var rank = Number(d.rank);
    if (!(rank >= 1 && rank <= 121) || Math.floor(rank) !== rank) return json_({ ok: false, error: 'bad_rank' });
    if (STATUSES.indexOf(d.status) < 0) return json_({ ok: false, error: 'bad_status' });
    var round = d.round === null || d.round === '' || d.round === undefined ? '' : Number(d.round);
    if (round !== '' && !(round >= 1 && round <= 30 && Math.floor(round) === round)) return json_({ ok: false, error: 'bad_round' });
    var place = clean_(d.place, 80);
    if (d.status === 'called' && (round === '' || !place)) return json_({ ok: false, error: 'missing_fields' });

    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sh) return json_({ ok: false, error: 'not_setup' });
    var row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 7).setValues([[new Date(), rank, clean_(d.name, 120), d.status, round, place, clean_(d.note, 200)]]);
    sh.getRange(row, 8).insertCheckboxes();
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: 'server_error' });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function doGet(e) {
  if (!e || !e.parameter || e.parameter.action !== 'approved') return json_({ ok: true });
  var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
  if (!sh || sh.getLastRow() < 2) return json_({ ok: true, updates: [] });
  var values = sh.getRange(2, 1, sh.getLastRow() - 1, 9).getValues();
  var out = [];
  values.forEach(function (r) {
    if (r[7] === true) {
      out.push({ rank: r[1], status: r[3], round: r[4] === '' ? null : r[4], place: r[5], note: r[6] });
    }
  });
  return json_({ ok: true, updates: out });
}
