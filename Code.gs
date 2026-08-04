/**
 * ═══════════════════════════════════════════════════════════
 *  Code.gs — แดชบอร์ดบัญชีรายรับ-รายจ่าย (Google Apps Script)
 * ═══════════════════════════════════════════════════════════
 *  อ่านข้อมูลสดจากชีตบัญชี แล้วเสิร์ฟเป็นหน้าเว็บแดชบอร์ด
 *  ดูวิธีติดตั้งใน README.md
 * ═══════════════════════════════════════════════════════════
 */

// ───────── ตั้งค่า ─────────

/** ชื่อชีตต้นทาง (แท็บล่างสุดของ Google Sheet) */
var SOURCE_SHEET = 'ชีต1';

/** ชื่อชีตปลายทางสำหรับ Looker Studio (สร้างอัตโนมัติ) */
var FLAT_SHEET = 'Data';

/**
 * บล็อกบัญชีที่วางเคียงกันในชีต
 * startCol = คอลัมน์แรกของบล็อก (A=1, B=2, ... H=8)
 * แต่ละบล็อกต้องมี 5 คอลัมน์เรียงกัน: วันที่ | รายการ | รายรับ | รายจ่าย | คงเหลือ
 */
var BLOCKS = [
  { startCol: 1, account: 'บัญชีน้องนิว' },   // A–E
  { startCol: 8, account: 'บัญชีชมรม'   }    // H–L
];

/** คำที่บ่งบอกว่าแถวนั้นเป็น "ยอดยกมา" ไม่ใช่รายรับจริง */
var CARRY_KEYWORDS = ['โยกเงิน', 'ยกมา', 'ยอดยกมา'];

/** หมวดหมู่อัตโนมัติ — ถ้ารายการมีคำเหล่านี้ จะจัดหมวดให้เอง */
var CATEGORY_RULES = [
  { cat: 'ค่าซ่อมอุปกรณ์', words: ['ซ่อม'] },
  { cat: 'อุปกรณ์',        words: ['สายไมค์', 'ช๊อค', 'ช็อค', 'สาย'] },
  { cat: 'ติดลม',          words: ['ติดลม'] },
  { cat: 'เสื้อชมรม',      words: ['เสื้อ', 'โฟค'] },
  { cat: 'อาหาร/เครื่องดื่ม', words: ['อาหาร', 'น้ำ', 'เค้ก', 'ข้าว', 'ขนม', 'ซอส', 'น้ำแข็ง', 'ช้อน'] },
  { cat: 'ค่าโฆษณา/ซอฟต์แวร์', words: ['แอด', 'Canva', 'แคปคัท', 'capcut'] },
  { cat: 'งานแสดง',        words: ['band', 'ซุ้ม', 'เปิดโลก', 'ออดิชั่น'] },
  { cat: 'ดอกเบี้ย',       words: ['ดอกเบี้ย'] },
  { cat: 'ยอดยกมา',        words: ['โยกเงิน', 'ยกมา'] }
];

var THAI_MONTHS = {
  'มกราคม': 1, 'กุมภาพันธ์': 2, 'มีนาคม': 3, 'เมษายน': 4,
  'พฤษภาคม': 5, 'มิถุนายน': 6, 'กรกฎาคม': 7, 'สิงหาคม': 8,
  'กันยายน': 9, 'ตุลาคม': 10, 'พฤศจิกายน': 11, 'ธันวาคม': 12
};
var MONTH_NAMES = ['มกราคม','กุมภาพันธ์','มีนาคม','เมษายน','พฤษภาคม','มิถุนายน',
                   'กรกฎาคม','สิงหาคม','กันยายน','ตุลาคม','พฤศจิกายน','ธันวาคม'];


// ───────── Web App ─────────

/** จุดเข้าเว็บแอป — เปิด URL แล้วจะได้หน้านี้ */
function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('แดชบอร์ดบัญชีชมรม')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** ให้ Index.html เรียกไฟล์ย่อยได้ (ถ้าแยก CSS/JS ในอนาคต) */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}


// ───────── อ่านข้อมูล ─────────

/**
 * ฟังก์ชันหลักที่หน้าเว็บเรียกใช้
 * คืนค่า { rows: [...], accounts: [...], updated: 'ISO string', sheetUrl: '...' }
 */
function getLedgerData() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SOURCE_SHEET);
  if (!sheet) {
    throw new Error('ไม่พบชีตชื่อ "' + SOURCE_SHEET + '" — แก้ค่า SOURCE_SHEET ใน Code.gs');
  }

  var values = sheet.getDataRange().getValues();
  var rows = [];
  var accountsSeen = {};

  BLOCKS.forEach(function (block) {
    var c = block.startCol - 1;              // แปลงเป็น 0-indexed
    if (c + 4 >= values[0].length) return;   // บล็อกนี้อยู่นอกช่วงข้อมูล

    var account = block.account;
    var monthName = '';
    var monthNum = 0;

    for (var r = 0; r < values.length; r++) {
      var a = asText(values[r][c]);
      if (!a) continue;

      if (THAI_MONTHS[a]) {                       // แถวชื่อเดือน
        monthName = a;
        monthNum = THAI_MONTHS[a];
        continue;
      }
      if (a === 'วัน/เดือน/ปี') continue;          // แถวหัวตาราง
      if (a.indexOf('บัญชี') === 0) {              // แถวชื่อบัญชี
        account = a;
        continue;
      }

      var d = parseDate(values[r][c]);
      if (!d) continue;

      var income  = asNumber(values[r][c + 2]);
      var expense = asNumber(values[r][c + 3]);
      if (income === 0 && expense === 0) continue;  // ข้ามแถวว่าง

      var balCell = values[r][c + 4];
      var balance = (balCell === '' || balCell === null) ? null : asNumber(balCell);
      if (balance === 0 && asText(balCell) === '') balance = null;

      var item = asText(values[r][c + 1]);
      var mn = monthNum || (d.getMonth() + 1);

      rows.push({
        date:     Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd'),
        dateTh:   Utilities.formatDate(d, Session.getScriptTimeZone(), 'dd.MM.yyyy'),
        year:     d.getFullYear(),
        month:    monthName || MONTH_NAMES[d.getMonth()],
        monthNum: mn,
        account:  account,
        item:     item,
        category: categorize(item, income, expense),
        income:   income,
        expense:  expense,
        balance:  balance,
        carry:    isCarry(item)
      });
      accountsSeen[account] = true;
    }
  });

  rows.sort(function (x, y) {
    return x.date < y.date ? -1 : x.date > y.date ? 1 : 0;
  });

  return {
    rows:     rows,
    accounts: Object.keys(accountsSeen),
    updated:  new Date().toISOString(),
    sheetUrl: ss.getUrl()
  };
}


// ───────── ชีตแบนสำหรับ Looker Studio ─────────

/**
 * สร้าง/อัปเดตชีต "Data" เป็นตารางแบน — ใช้เป็น data source ของ Looker Studio
 * ตั้ง Trigger แบบ "On change" เพื่อให้อัปเดตเองทุกครั้งที่แก้ข้อมูล
 */
function buildFlatData() {
  var data = getLedgerData();
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var header = ['วันที่','ปี','เดือน','เลขเดือน','บัญชี','รายการ','หมวดหมู่',
                'ประเภท','รายรับ','รายจ่าย','จำนวนเงิน','คงเหลือ','เป็นยอดยกมา'];

  var out = [header];
  data.rows.forEach(function (r) {
    var parts = r.date.split('-');
    out.push([
      new Date(+parts[0], +parts[1] - 1, +parts[2]),
      r.year,
      r.month,
      r.monthNum,
      r.account,
      r.item || '(ไม่ระบุรายการ)',
      r.category,
      r.income > 0 ? 'รายรับ' : 'รายจ่าย',
      r.income,
      r.expense,
      r.income > 0 ? r.income : -r.expense,
      r.balance === null ? '' : r.balance,
      r.carry ? 'ใช่' : 'ไม่ใช่'
    ]);
  });

  var tgt = ss.getSheetByName(FLAT_SHEET) || ss.insertSheet(FLAT_SHEET);
  tgt.clearContents();
  tgt.getRange(1, 1, out.length, header.length).setValues(out);
  tgt.getRange(2, 1, Math.max(out.length - 1, 1), 1).setNumberFormat('yyyy-mm-dd');
  tgt.setFrozenRows(1);

  return out.length - 1;   // จำนวนแถวข้อมูล
}


// ───────── เมนูในชีต ─────────

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('แดชบอร์ด')
    .addItem('อัปเดตชีต Data (สำหรับ Looker)', 'menuBuildFlat')
    .addItem('เปิดแดชบอร์ดในหน้าต่าง', 'openDashboardDialog')
    .addToUi();
}

function menuBuildFlat() {
  var n = buildFlatData();
  SpreadsheetApp.getActiveSpreadsheet().toast('อัปเดตชีต "' + FLAT_SHEET + '" แล้ว ' + n + ' แถว', 'สำเร็จ', 5);
}

function openDashboardDialog() {
  var html = HtmlService.createTemplateFromFile('Index').evaluate()
    .setWidth(1200).setHeight(800);
  SpreadsheetApp.getUi().showModalDialog(html, 'แดชบอร์ดบัญชี');
}


// ───────── ตัวช่วย ─────────

function asText(v) {
  return (v === null || v === undefined) ? '' : String(v).trim();
}

function asNumber(v) {
  if (v === null || v === undefined || v === '' || v === '-') return 0;
  if (typeof v === 'number') return v;
  var n = parseFloat(String(v).replace(/,/g, '').replace(/[^\d.\-]/g, ''));
  return isNaN(n) ? 0 : n;
}

/** รองรับ Date object และ string: DD.MM.YYYY, DD/MM/YYYY, DD-MM-YYYY (ทั้ง ค.ศ. และ พ.ศ.) */
function parseDate(v) {
  if (Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v)) return v;
  var s = asText(v);
  var m = s.match(/^(\d{1,2})[.\/-](\d{1,2})[.\/-](\d{4})$/);
  if (!m) return null;
  var day  = parseInt(m[1], 10);
  var mon  = parseInt(m[2], 10);
  var year = parseInt(m[3], 10);
  if (day < 1 || day > 31 || mon < 1 || mon > 12) return null;
  if (year > 2400) year -= 543;               // แปลง พ.ศ. เป็น ค.ศ.
  return new Date(year, mon - 1, day);
}

function isCarry(item) {
  var s = item || '';
  for (var i = 0; i < CARRY_KEYWORDS.length; i++) {
    if (s.indexOf(CARRY_KEYWORDS[i]) !== -1) return true;
  }
  return false;
}

function categorize(item, income, expense) {
  var s = (item || '').toLowerCase();
  if (!s) return 'ไม่ระบุ';
  for (var i = 0; i < CATEGORY_RULES.length; i++) {
    var rule = CATEGORY_RULES[i];
    for (var j = 0; j < rule.words.length; j++) {
      if (s.indexOf(rule.words[j].toLowerCase()) !== -1) return rule.cat;
    }
  }
  return 'อื่นๆ';
}
