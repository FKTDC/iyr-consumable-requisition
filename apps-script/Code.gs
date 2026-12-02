/**
 * IYR Consumable – ฟอร์มเบิกวัสดุสิ้นเปลือง (Google Apps Script backend)
 *
 * วิธีใช้: เปิดชีต IYR Consumable 2027 → Extensions → Apps Script
 *   วางไฟล์นี้เป็น Code.gs → Deploy → New deployment → Web app
 *   (Execute as: Me, Who has access: Anyone) แล้วนำ URL /exec ไปใส่ใน config.js บน GitHub
 *
 * โครงสร้างชีตหลักที่อ่าน:
 *   แถว 2  = ชื่อสินค้า (หัวกลุ่ม 1 ชื่อ ต่อหลายคอลัมน์)
 *   แถว 3  = หัวคอลัมน์ย่อย (รับเข้า / เบิก / ดวง / คงเหลือ)
 *   คอลัมน์ B ตั้งแต่แถว 4 = วันที่
 * ข้อมูลการเบิกบันทึกลงแท็บ "Log" (สร้างให้อัตโนมัติ) ไม่แตะตารางเดิม
 */

// ===== ตั้งค่า =====
const CONFIG = {
  MAIN_SHEET: 'IYR_Consumable 2026', // ชื่อแท็บตารางหลัก (ถ้าไม่เจอจะใช้แท็บแรก)
  HEADER_ROW: 2,                     // แถวชื่อสินค้า
  SUBHEADER_ROW: 3,                  // แถว รับเข้า/เบิก/คงเหลือ
  DATE_COL: 2,                       // คอลัมน์วันที่ (B)
  FIRST_DATA_ROW: 4,
  BALANCE_LABEL: 'คงเหลือ',
  EXCLUDE: ['Sum'],                  // หัวกลุ่มที่ขึ้นต้นด้วยคำเหล่านี้จะไม่แสดง
  LOG_SHEET: 'Log',
  SETTINGS_SHEET: 'Settings',
  SIGNATURE_FOLDER: 'IYR Consumable – ลายเซ็น',
  TIMEZONE: 'Asia/Bangkok',
  DEFAULT_DEPARTMENTS: ['Packing', 'Picking', 'QC', 'Receiving', 'Dispatch', 'Office'],
};

const LOG_HEADERS = ['Timestamp', 'เลขที่ใบเบิก', 'วันที่', 'กะ', 'แผนก', 'ชื่อผู้เบิก',
  'รายการ', 'จำนวน', 'ลายเซ็นผู้เบิก', 'ชื่อผู้จ่าย', 'ลายเซ็นผู้จ่าย', 'สถานะ'];

// ===== Web app API (หน้าเว็บอยู่บน GitHub Pages เรียกมาที่นี่) =====
// GET  ?action=init               → แผนก + รายการสินค้า
// GET  ?action=getBill&billNo=... → ใบเบิกเดิมสำหรับแก้ไข
// POST {action:'submit', ...}     → บันทึกใบเบิก (ส่งเป็น text/plain เพื่อเลี่ยง CORS preflight)
function doGet(e) {
  const p = (e && e.parameter) || {};
  return respond_(() => {
    if (p.action === 'init') return getInitData();
    if (p.action === 'getBill') return getBill(p.billNo);
    return { status: 'IYR Consumable API พร้อมใช้งาน' };
  });
}

function doPost(e) {
  return respond_(() => {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action === 'submit') return submitRequisition(body);
    throw new Error('action ไม่ถูกต้อง');
  });
}

/** ห่อผลลัพธ์เป็น JSON {ok, data} หรือ {ok:false, error} */
function respond_(fn) {
  let out;
  try { out = { ok: true, data: fn() }; }
  catch (err) { out = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

/** ข้อมูลเริ่มต้นของหน้าเว็บ: แผนก + รายการสินค้าพร้อมยอดคงเหลือ */
function getInitData() {
  return { departments: getDepartments_(), items: getItems_() };
}

/** แผนกอ่านจากแท็บ Settings คอลัมน์ A (สร้างให้พร้อมค่าตั้งต้นถ้ายังไม่มี) */
function getDepartments_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CONFIG.SETTINGS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.SETTINGS_SHEET);
    sh.getRange(1, 1).setValue('แผนก (แก้ไขรายชื่อได้ที่คอลัมน์นี้)').setFontWeight('bold');
    sh.getRange(2, 1, CONFIG.DEFAULT_DEPARTMENTS.length, 1)
      .setValues(CONFIG.DEFAULT_DEPARTMENTS.map(d => [d]));
  }
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, 1).getDisplayValues()
    .map(r => String(r[0]).trim()).filter(Boolean);
}

function getMainSheet_() {
  const ss = SpreadsheetApp.getActive();
  return ss.getSheetByName(CONFIG.MAIN_SHEET) || ss.getSheets()[0];
}

/** อ่านรายการสินค้าทุกกลุ่มคอลัมน์ + ยอดคงเหลือล่าสุด (ณ วันนี้) */
function getItems_() {
  const sh = getMainSheet_();
  const lastCol = sh.getLastColumn();
  const lastRow = sh.getLastRow();
  const headers = sh.getRange(CONFIG.HEADER_ROW, 1, 1, lastCol).getDisplayValues()[0];
  const subs = sh.getRange(CONFIG.SUBHEADER_ROW, 1, 1, lastCol).getDisplayValues()[0];
  const imgFormulas = sh.getRange(1, 1, 1, lastCol).getFormulas()[0];
  const imgValues = sh.getRange(1, 1, 1, lastCol).getValues()[0];

  // หาแถวของวันนี้ (หรือแถวล่าสุดที่วันที่ <= วันนี้)
  const nData = Math.max(0, lastRow - CONFIG.FIRST_DATA_ROW + 1);
  const dates = nData ? sh.getRange(CONFIG.FIRST_DATA_ROW, CONFIG.DATE_COL, nData, 1).getValues() : [];
  const today = new Date(); today.setHours(23, 59, 59, 999);
  let todayIdx = -1;
  for (let i = 0; i < dates.length; i++) {
    const d = dates[i][0];
    if (d instanceof Date && d <= today) todayIdx = i;
  }
  const block = nData ? sh.getRange(CONFIG.FIRST_DATA_ROW, 1, nData, lastCol).getValues() : [];

  // แบ่งกลุ่มคอลัมน์ตามหัวข้อแถว 2 (ช่องที่ merge จะมีค่าเฉพาะช่องแรก)
  const groups = [];
  for (let c = 0; c < lastCol; c++) {
    const name = String(headers[c] || '').trim();
    if (!name || c < CONFIG.DATE_COL) continue;
    if (groups.length) groups[groups.length - 1].end = c - 1;
    groups.push({ name: name, start: c, end: lastCol - 1 });
  }

  const items = [];
  groups.forEach((g, gi) => {
    if (CONFIG.EXCLUDE.some(x => g.name.indexOf(x) === 0)) return;
    let balCol = -1;
    for (let c = g.start; c <= g.end; c++) {
      if (String(subs[c]).indexOf(CONFIG.BALANCE_LABEL) >= 0) balCol = c;
    }
    // ยอดคงเหลือ: ค่าล่าสุดที่ไม่ว่าง ไล่ย้อนจากแถววันนี้
    let balance = null;
    if (balCol >= 0) {
      for (let i = todayIdx; i >= 0; i--) {
        const v = block[i][balCol];
        if (v !== '' && v !== null && !isNaN(Number(v))) { balance = Number(v); break; }
      }
    }
    items.push({
      id: 'C' + (g.start + 1),            // อ้างอิงเลขคอลัมน์เริ่มของกลุ่ม
      name: g.name,
      balance: balance,
      image: findImage_(imgFormulas, imgValues, g.start, g.end),
    });
  });
  return items;
}

/** รูปสินค้าในแถว 1: รองรับสูตร =IMAGE("url") หรือรูปในเซลล์ */
function findImage_(formulas, values, start, end) {
  for (let c = start; c <= end; c++) {
    const m = String(formulas[c] || '').match(/IMAGE\(\s*"([^"]+)"/i);
    if (m) return m[1];
    const v = values[c];
    if (v && typeof v === 'object' && v.getContentUrl) {
      try { const u = v.getContentUrl(); if (u) return u; } catch (e) {}
    }
  }
  return '';
}

// ===== บันทึกใบเบิก =====
/**
 * payload = { shift, department, requester, issuer,
 *             items:[{id,name,qty}], sigRequester, sigIssuer (dataURL),
 *             editBillNo (ถ้าเป็นการแก้ไข) }
 */
function submitRequisition(payload) {
  if (!payload || !payload.items || !payload.items.length) throw new Error('ไม่มีรายการที่เบิก');
  if (!payload.shift || !payload.department || !payload.requester) throw new Error('ข้อมูลผู้เบิกไม่ครบ');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getLogSheet_();
    const now = new Date();
    const tz = CONFIG.TIMEZONE;
    let billNo = payload.editBillNo;

    if (billNo) {
      markBill_(sh, billNo, 'ยกเลิก (แก้ไข)');
    } else {
      billNo = nextBillNo_(sh, now);
    }

    const folder = getSigFolder_();
    const sigReq = saveSignature_(folder, payload.sigRequester, billNo + '_ผู้เบิก');
    const sigIss = saveSignature_(folder, payload.sigIssuer, billNo + '_ผู้จ่าย');
    const dateStr = Utilities.formatDate(now, tz, 'dd/MM/yyyy');

    const rows = payload.items
      .filter(it => Number(it.qty) > 0)
      .map(it => [now, billNo, dateStr, payload.shift, payload.department, payload.requester,
        it.name, Number(it.qty), sigReq, payload.issuer || '', sigIss, 'ใช้งาน']);
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, LOG_HEADERS.length).setValues(rows);

    return {
      billNo: billNo,
      date: Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm'),
      edited: !!payload.editBillNo,
    };
  } finally {
    lock.releaseLock();
  }
}

/** ดึงใบเบิกเดิม (สถานะใช้งาน) เพื่อนำมาแก้ไข */
function getBill(billNo) {
  billNo = String(billNo || '').trim().toUpperCase();
  const sh = getLogSheet_();
  const last = sh.getLastRow();
  if (last < 2) throw new Error('ไม่พบใบเบิก ' + billNo);
  const data = sh.getRange(2, 1, last - 1, LOG_HEADERS.length).getDisplayValues();
  const rows = data.filter(r => r[1].toUpperCase() === billNo && r[11] === 'ใช้งาน');
  if (!rows.length) throw new Error('ไม่พบใบเบิก ' + billNo + ' (หรือถูกยกเลิกแล้ว)');
  const f = rows[0];
  return {
    billNo: f[1], date: f[2], shift: f[3], department: f[4], requester: f[5], issuer: f[9],
    items: rows.map(r => ({ name: r[6], qty: Number(r[7]) })),
  };
}

function getLogSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CONFIG.LOG_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.LOG_SHEET);
    sh.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS])
      .setFontWeight('bold').setBackground('#1e7a46').setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm:ss');
  }
  return sh;
}

/** เลขที่ใบเบิกรูปแบบ REQ-YYMMDD-001 นับใหม่ทุกวัน */
function nextBillNo_(sh, now) {
  const prefix = 'REQ-' + Utilities.formatDate(now, CONFIG.TIMEZONE, 'yyMMdd') + '-';
  const last = sh.getLastRow();
  let max = 0;
  if (last >= 2) {
    sh.getRange(2, 2, last - 1, 1).getValues().forEach(r => {
      const s = String(r[0]);
      if (s.indexOf(prefix) === 0) max = Math.max(max, Number(s.slice(prefix.length)) || 0);
    });
  }
  return prefix + ('00' + (max + 1)).slice(-3);
}

function markBill_(sh, billNo, status) {
  const last = sh.getLastRow();
  if (last < 2) throw new Error('ไม่พบใบเบิก ' + billNo);
  const nos = sh.getRange(2, 2, last - 1, 1).getValues();
  const st = sh.getRange(2, 12, last - 1, 1).getValues();
  let found = false;
  nos.forEach((r, i) => {
    if (String(r[0]) === billNo && st[i][0] === 'ใช้งาน') { st[i][0] = status; found = true; }
  });
  if (!found) throw new Error('ไม่พบใบเบิก ' + billNo);
  sh.getRange(2, 12, last - 1, 1).setValues(st);
}

function getSigFolder_() {
  const it = DriveApp.getFoldersByName(CONFIG.SIGNATURE_FOLDER);
  return it.hasNext() ? it.next() : DriveApp.createFolder(CONFIG.SIGNATURE_FOLDER);
}

/** บันทึกลายเซ็น (dataURL PNG) เป็นไฟล์ใน Drive แล้วคืนลิงก์ */
function saveSignature_(folder, dataUrl, name) {
  if (!dataUrl) return '';
  const b64 = String(dataUrl).split(',')[1];
  const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/png', name + '.png');
  return folder.createFile(blob).getUrl();
}
