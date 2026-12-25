/**
 * ที่รับข้อมูล "แจ้งอัปเดต / แก้ไขข้อมูลผู้ที่ยังรอเรียก" สำหรับหน้า GitHub Pages ของ CRZ3CT
 * ใช้คู่กับ Google Sheet 1 ไฟล์ (ดูขั้นตอนใน SETUP.md)
 *
 * - ผู้เข้าชมส่งข้อมูลเข้ามาที่แท็บ Suggestions (ยังไม่ขึ้นในหน้าเว็บ)
 * - เจ้าของติ๊กช่อง "อนุมัติ" (คอลัมน์ H) ข้อมูลจึงขึ้นในหน้าเว็บ
 * - รับเฉพาะลำดับ 1-121 ที่ยังรอเรียก (รอบ 6 เป็นต้นไป)
 *   รองรับทั้งการอัปเดตสถานะ/รอบ/สถานที่ และข้อมูลเพิ่มเติม (เป้าหมายจังหวัด 1-3, จังหวัดที่อยู่, คะแนน ก/ข/ค, หมายเหตุ)
 */
var SHEET_NAME = 'Suggestions';
var HEADERS = [
  'เวลาที่ส่ง', 'ลำดับ', 'ชื่อ (จากหน้าเว็บ)', 'สถานะ', 'รอบ',
  'สถานที่เรียกบรรจุ', 'ที่มา/หมายเหตุ', 'อนุมัติ', 'เวลาอนุมัติ',
  'จังหวัดหน่วยงาน', 'จังหวัดที่อยู่', 'เป้าหมาย 1', 'เป้าหมาย 2', 'เป้าหมาย 3',
  'ภาค ก', 'ภาค ข', 'ภาค ค'
];
var STATUSES = ['waiting', 'called', 'waived', 'revoked'];
var PROVINCES = ['กาญจนบุรี', 'นครปฐม', 'ประจวบคีรีขันธ์', 'เพชรบุรี', 'ราชบุรี', 'สมุทรสงคราม', 'สมุทรสาคร', 'สุพรรณบุรี'];
var MIN_ROUND = 6;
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

function cleanProv_(v) {
  v = (v == null ? '' : String(v)).trim();
  return PROVINCES.indexOf(v) >= 0 ? v : '';
}

function cleanScore_(v) {
  if (v === '' || v === null || v === undefined) return '';
  var n = Number(v);
  return (isFinite(n) && n >= 0 && n <= 100) ? Math.round(n * 100) / 100 : '';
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
    if (d.status === 'called' || d.status === 'waived') {
      if (round !== '' && !(round >= MIN_ROUND && round <= 30 && Math.floor(round) === round)) {
        return json_({ ok: false, error: 'bad_round' });
      }
    } else {
      round = '';
    }

    var place = d.status === 'called' ? clean_(d.place, 80) : '';
    var placeProv = d.status === 'called' ? cleanProv_(d.placeProv) : '';
    if (d.status === 'called' && (round === '' || !place)) {
      return json_({ ok: false, error: 'missing_fields' });
    }

    var province = clean_(d.province, 40);
    var wish1 = cleanProv_(d.wish1);
    var wish2 = cleanProv_(d.wish2);
    var wish3 = cleanProv_(d.wish3);
    var a = cleanScore_(d.a);
    var b = cleanScore_(d.b);
    var c = cleanScore_(d.c);
    var note = clean_(d.note, 200);

    if (d.status === 'waiting') {
      var hasAny = !!(wish1 || wish2 || wish3 || province || a !== '' || b !== '' || c !== '' || note);
      if (!hasAny) return json_({ ok: false, error: 'missing_fields' });
    }

    var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sh) return json_({ ok: false, error: 'not_setup' });
    var row = sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 7).setValues([[new Date(), rank, clean_(d.name, 120), d.status, round, place, note]]);
    sh.getRange(row, 8).insertCheckboxes();
    sh.getRange(row, 10, 1, 8).setValues([[placeProv, province, wish1, wish2, wish3, a, b, c]]);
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
  var cols = Math.max(sh.getLastColumn(), HEADERS.length);
  var values = sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues();
  var out = [];
  values.forEach(function (r) {
    if (r[7] === true) {
      out.push({
        rank: r[1],
        status: r[3] || 'waiting',
        round: r[4] === '' ? null : r[4],
        place: r[5] || '',
        note: r[6] || '',
        placeProv: r[9] || '',
        province: r[10] || '',
        wish1: r[11] || '',
        wish2: r[12] || '',
        wish3: r[13] || '',
        a: r[14] === '' || r[14] === undefined ? null : r[14],
        b: r[15] === '' || r[15] === undefined ? null : r[15],
        c: r[16] === '' || r[16] === undefined ? null : r[16]
      });
    }
  });
  return json_({ ok: true, updates: out });
}
