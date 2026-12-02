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
 * ข้อมูลการเบิกบันทึกลงแท็บ "Raw_Data" (transaction log, สร้างให้อัตโนมัติ) ไม่แตะตารางเดิม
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
  RAW_SHEET: 'Raw_Data',            // แท็บเก็บ transaction log
  SETTINGS_SHEET: 'Settings',
  SIGNATURE_FOLDER: 'IYR Consumable – ลายเซ็น',
  TIMEZONE: 'Asia/Bangkok',
  DEFAULT_DEPARTMENTS: ['Packing', 'Picking', 'QC', 'Receiving', 'Dispatch', 'Office'],
};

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
  getRawSheet_(); // สร้างแท็บ Raw_Data ไว้ก่อน (ครั้งแรก)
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

// ===== บันทึกใบเบิก (Raw_Data = transaction log แบบเพิ่มแถวอย่างเดียว) =====
// 1 แถว = 1 รายการสินค้าใน 1 ใบเบิก
// การแก้ไขใบเบิกจะไม่ลบ/ทับแถวเดิม แต่เพิ่มแถว "กลับรายการ" (จำนวนติดลบ) แล้วเพิ่มเวอร์ชันใหม่
// ดังนั้นรวมคอลัมน์ "จำนวน" ได้ยอดเบิกสุทธิที่ถูกต้องเสมอ (ใช้ทำ Pivot ได้ทันที)
const RAW = {
  TXN: 0, TS: 1, DATE: 2, TIME: 3, MONTH: 4, BILL: 5, VER: 6, TYPE: 7, SHIFT: 8, DEPT: 9,
  REQ: 10, ISS: 11, ITEM_ID: 12, ITEM: 13, QTY: 14, BAL: 15, SIG_REQ: 16, SIG_ISS: 17, SOURCE: 18, NOTE: 19,
};
const RAW_HEADERS = ['Txn ID', 'Timestamp', 'วันที่', 'เวลา', 'เดือน', 'เลขที่ใบเบิก', 'Version', 'ประเภท',
  'กะ', 'แผนก', 'ผู้เบิก', 'ผู้จ่าย', 'รหัสสินค้า (คอลัมน์)', 'รายการ', 'จำนวน', 'คงเหลือในชีต ณ ตอนเบิก',
  'ลายเซ็นผู้เบิก', 'ลายเซ็นผู้จ่าย', 'ช่องทาง', 'หมายเหตุ'];
const TYPE_ISSUE = 'เบิก';
const TYPE_REVERSE = 'กลับรายการ (แก้ไข)';

/**
 * payload = { shift, department, requester, issuer,
 *             items:[{id,name,qty}], sigRequester, sigIssuer (dataURL),
 *             editBillNo (ถ้าเป็นการแก้ไข) }
 */
function submitRequisition(payload) {
  if (!payload || !payload.items || !payload.items.length) throw new Error('ไม่มีรายการที่เบิก');
  if (!payload.shift || !payload.department || !payload.requester) throw new Error('ข้อมูลผู้เบิกไม่ครบ');
  const items = payload.items.filter(it => Number(it.qty) > 0);
  if (!items.length) throw new Error('ไม่มีรายการที่เบิก');

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getRawSheet_();
    const data = readRaw_(sh);
    const now = new Date();
    const tz = CONFIG.TIMEZONE;
    const stamp = Utilities.formatDate(now, tz, 'yyMMddHHmmss');
    const rnd = Utilities.getUuid().slice(0, 4).toUpperCase();   // กันซ้ำเมื่อส่งพร้อมกันในวินาทีเดียว
    let seq = 0;
    const txn = () => 'TXN-' + stamp + '-' + rnd + '-' + ('00' + (++seq)).slice(-3);
    const base = (billNo, ver, type) => {
      const r = new Array(RAW_HEADERS.length).fill('');
      r[RAW.TS] = now;
      r[RAW.DATE] = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
      r[RAW.TIME] = Utilities.formatDate(now, tz, 'HH:mm:ss');
      r[RAW.MONTH] = Utilities.formatDate(now, tz, 'yyyy-MM');
      r[RAW.BILL] = billNo; r[RAW.VER] = ver; r[RAW.TYPE] = type;
      r[RAW.SOURCE] = 'Web form';
      return r;
    };

    const rows = [];
    let billNo, ver = 1;
    if (payload.editBillNo) {
      billNo = String(payload.editBillNo).trim().toUpperCase();
      const active = activeRows_(data, billNo);
      if (!active.rows.length) throw new Error('ไม่พบใบเบิก ' + billNo);
      ver = active.ver + 1;
      // กลับรายการของเวอร์ชันเดิม (จำนวนติดลบ)
      active.rows.forEach(o => {
        const r = o.slice();
        r[RAW.TXN] = txn(); r[RAW.TS] = now;
        r[RAW.DATE] = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
        r[RAW.TIME] = Utilities.formatDate(now, tz, 'HH:mm:ss');
        r[RAW.MONTH] = Utilities.formatDate(now, tz, 'yyyy-MM');
        r[RAW.TYPE] = TYPE_REVERSE; r[RAW.QTY] = -Number(o[RAW.QTY]);
        r[RAW.NOTE] = 'แก้ไขเป็น Version ' + ver;
        rows.push(r);
      });
    } else {
      billNo = nextBillNo_(data, now);
    }

    const folder = getSigFolder_();
    const sigReq = saveSignature_(folder, payload.sigRequester, billNo + '_v' + ver + '_ผู้เบิก');
    const sigIss = saveSignature_(folder, payload.sigIssuer, billNo + '_v' + ver + '_ผู้จ่าย');

    // ยอดคงเหลือในชีต ณ ตอนเบิก (อ้างอิง)
    const bal = {};
    try { getItems_().forEach(it => bal[it.id] = it.balance); } catch (e) {}

    items.forEach(it => {
      const r = base(billNo, ver, TYPE_ISSUE);
      r[RAW.TXN] = txn();
      r[RAW.SHIFT] = payload.shift; r[RAW.DEPT] = payload.department;
      r[RAW.REQ] = payload.requester; r[RAW.ISS] = payload.issuer || '';
      r[RAW.ITEM_ID] = it.id || ''; r[RAW.ITEM] = String(it.name).replace(/\s+/g, ' ').trim();
      r[RAW.QTY] = Number(it.qty);
      r[RAW.BAL] = bal[it.id] === undefined || bal[it.id] === null ? '' : bal[it.id];
      r[RAW.SIG_REQ] = sigReq; r[RAW.SIG_ISS] = sigIss;
      if (ver > 1) r[RAW.NOTE] = 'แก้ไขจาก Version ' + (ver - 1);
      rows.push(r);
    });

    sh.getRange(sh.getLastRow() + 1, 1, rows.length, RAW_HEADERS.length).setValues(rows);

    return {
      billNo: billNo,
      version: ver,
      date: Utilities.formatDate(now, tz, 'dd/MM/yyyy HH:mm'),
      edited: ver > 1,
    };
  } finally {
    lock.releaseLock();
  }
}

/** ดึงใบเบิกเดิม (เวอร์ชันล่าสุด) เพื่อนำมาแก้ไข */
function getBill(billNo) {
  billNo = String(billNo || '').trim().toUpperCase();
  const active = activeRows_(readRaw_(getRawSheet_()), billNo);
  if (!active.rows.length) throw new Error('ไม่พบใบเบิก ' + billNo);
  const f = active.rows[0];
  return {
    billNo: billNo, version: active.ver, date: f[RAW.DATE], shift: f[RAW.SHIFT], department: f[RAW.DEPT],
    requester: f[RAW.REQ], issuer: f[RAW.ISS],
    items: active.rows.map(r => ({ id: r[RAW.ITEM_ID], name: r[RAW.ITEM], qty: Number(r[RAW.QTY]) })),
  };
}

/** แถว "เบิก" ของเวอร์ชันล่าสุดของใบเบิก */
function activeRows_(data, billNo) {
  const issues = data.filter(r => String(r[RAW.BILL]).toUpperCase() === billNo && r[RAW.TYPE] === TYPE_ISSUE);
  if (!issues.length) return { ver: 0, rows: [] };
  const ver = Math.max.apply(null, issues.map(r => Number(r[RAW.VER]) || 1));
  return { ver: ver, rows: issues.filter(r => (Number(r[RAW.VER]) || 1) === ver) };
}

function readRaw_(sh) {
  const last = sh.getLastRow();
  return last < 2 ? [] : sh.getRange(2, 1, last - 1, RAW_HEADERS.length).getValues();
}

/** สร้างแท็บ Raw_Data พร้อมหัวตาราง/รูปแบบ ถ้ายังไม่มี */
function getRawSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(CONFIG.RAW_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CONFIG.RAW_SHEET);
    sh.getRange(1, 1, 1, RAW_HEADERS.length).setValues([RAW_HEADERS])
      .setFontWeight('bold').setBackground('#0b1210').setFontColor('#b8ff5c').setVerticalAlignment('middle');
    sh.setFrozenRows(1);
    sh.setRowHeight(1, 30);
    sh.getRange('B:B').setNumberFormat('dd/MM/yyyy HH:mm:ss');
    sh.getRange('C:E').setNumberFormat('@');           // เก็บวันที่/เวลา/เดือน เป็นข้อความ ISO ไว้กรองง่าย
    sh.getRange('O:P').setNumberFormat('#,##0;[Red]-#,##0');
    sh.getRange(1, 1, 1, RAW_HEADERS.length).createFilter();
    sh.autoResizeColumns(1, RAW_HEADERS.length);
    const extra = sh.getMaxColumns() - RAW_HEADERS.length;
    if (extra > 0) sh.deleteColumns(RAW_HEADERS.length + 1, extra);
  }
  return sh;
}

/** เลขที่ใบเบิกรูปแบบ REQ-YYMMDD-001 นับใหม่ทุกวัน */
function nextBillNo_(data, now) {
  const prefix = 'REQ-' + Utilities.formatDate(now, CONFIG.TIMEZONE, 'yyMMdd') + '-';
  let max = 0;
  data.forEach(r => {
    const s = String(r[RAW.BILL]);
    if (s.indexOf(prefix) === 0) max = Math.max(max, Number(s.slice(prefix.length)) || 0);
  });
  return prefix + ('00' + (max + 1)).slice(-3);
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
