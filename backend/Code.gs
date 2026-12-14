/**
 * TMW Gold – ระบบหลังบ้าน (Apps Script) สำหรับเว็บบันทึกออเดอร์ + เว็บโลจิสติกส์
 * ผูกกับ Google Sheet "Admin TMW" (แยกจาก Sheet ของ HD Expert)
 *
 * ติดตั้ง:
 * 1) เปิด Sheet "Admin TMW" > ส่วนขยาย > Apps Script > วางไฟล์นี้แทน Code.gs ทั้งหมด
 * 2) เลือกฟังก์ชัน setup แล้วกด ▶ เรียกใช้ 1 ครั้ง (อนุญาตสิทธิ์) ระบบจะสร้างแท็บทั้งหมดให้
 * 3) ไปที่แท็บ "PIN" ใส่ PIN ของแต่ละคน
 * 4) การทำให้ใช้งานได้ > การทำให้ใช้งานได้รายการใหม่ > เว็บแอป
 *    ดำเนินการในฐานะ: ฉัน · ผู้มีสิทธิ์เข้าถึง: ทุกคน > คัดลอก URL ไปใส่ config.js ของเว็บ
 */

// ======================= ตั้งค่าหลัก (แก้ตรงนี้) =======================
const BRAND = 'TMW Gold';
const ID_PREFIX = 'TMW';
const ADMINS = ['โบ', 'น้ำ', 'แพรว', 'ฝ้าย', 'ออย', 'ฟิลม์'];   // ชื่อแอดมินที่รับออเดอร์ (ได้ค่าคอม)
const VIEWERS = ['เจ้าของ', 'Head ฝ่าย', 'HR'];                 // ดูได้ทุกคน (เจ้าของ/Head ฝ่ายเห็นแดชบอร์ด)
const TEAM = ['ทีมโลจิส'];                                     // PIN ทีมสำหรับหน้าโลจิสติกส์
const CHANNELS = ['Facebook', 'LINE'];
const COMMISSION_RATE = 0.04;                                   // ค่าคอม 4% ของยอดที่จัดส่งแล้ว
// สินค้า: id ห้ามซ้ำ และไม่ควรเปลี่ยนลำดับ/ลบหลังเริ่มใช้งานจริง (เพิ่มต่อท้ายได้ แล้วรัน setup อีกครั้ง)
const PRODUCTS = [
  { id: 'a1', name: 'สินค้า A (ตัวอย่าง)', price: 150 },
  { id: 'a6', name: 'สินค้า A ยกลัง 6 ชิ้น (ตัวอย่าง)', price: 790 },
  { id: 'b1', name: 'สินค้า B (ตัวอย่าง)', price: 490 },
  { id: 'b6', name: 'สินค้า B ยกลัง 6 ชิ้น (ตัวอย่าง)', price: 2600 }
];
// =====================================================================

const SHEET_NAME = 'ออเดอร์', SHIP_SHEET = 'จัดส่ง', HIST_SHEET = 'ประวัติ', PIN_SHEET = 'PIN';
const ROLE_LABEL = { admin: 'แอดมิน', all: 'ดูทั้งหมด', team: 'ทีมโลจิส' };

// ตำแหน่งคอลัมน์แท็บ "ออเดอร์" (เริ่มที่ 1)
const COL = { ID: 1, CREATED: 2, DATE: 3, ADMIN: 4, NAME: 5, PHONE: 6, ADDRESS: 7, CHANNEL: 8, FIRST_QTY: 9 };
const COL_ITEMS = COL.FIRST_QTY + PRODUCTS.length;
const COL_DISC = COL_ITEMS + 1;
const COL_TOTAL = COL_DISC + 1;
const COL_EDITED = COL_TOTAL + 1;
const COL_BY = COL_EDITED + 1;
const NUM_COLS = COL_BY;

// แท็บ "จัดส่ง" (ผูกกับรหัสออเดอร์)
const SCOL = { ID: 1, TRACK: 2, STATUS: 3, SHIP: 4, RET: 5, NOTE: 6, UPDATED: 7 };
const S_NUM = 7;
const ST_WAIT = 'รอจัดส่ง', ST_SHIP = 'จัดส่งแล้ว', ST_RET = 'ตีกลับ', ST_CX = 'ยกเลิก';

const BLUE = '#1D4ED8', GOLD = '#FFC21A', NAVY = '#0B2152';

function headers_() {
  return ['รหัสออเดอร์', 'เวลาบันทึก', 'วันที่รับออเดอร์', 'แอดมิน', 'ชื่อลูกค้า', 'เบอร์โทร', 'ที่อยู่', 'ช่องทาง']
    .concat(PRODUCTS.map(p => p.name + ' (' + p.price + '฿) จำนวน'))
    .concat(['รายการที่สั่ง', 'ส่วนลด (บาท)', 'ยอดรวม (บาท)', 'แก้ไขล่าสุด', 'บันทึก/แก้ไขโดย']);
}

// ======================= สร้างแท็บ (รันครั้งแรก) =======================
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss.getName() !== 'Admin TMW') ss.rename('Admin TMW');
  const sh = getSheet_();
  sh.getRange(1, 1, 1, NUM_COLS).setValues([headers_()]);   // อัปเดตหัวตาราง (เช่น เพิ่มสินค้าใหม่)
  getShipSheet_(); getHistSheet_(); getPinSheet_();
  const def = ss.getSheetByName('Sheet1') || ss.getSheetByName('แผ่นงาน1');
  if (def && def.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(def);
  CacheService.getScriptCache().remove('pin_map_v1');
  return 'ตั้งค่าเรียบร้อย ไปใส่ PIN ในแท็บ "PIN" แล้ว Deploy เป็นเว็บแอป';
}

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME, 0);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, NUM_COLS).setValues([headers_()])
      .setFontWeight('bold').setBackground(BLUE).setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('F:F').setNumberFormat('@');
    sh.getRange('C:C').setNumberFormat('dd/MM/yyyy');
    sh.getRange('B:B').setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange(1, COL_EDITED, sh.getMaxRows(), 1).setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange(1, COL_DISC, sh.getMaxRows(), 2).setNumberFormat('#,##0');
  }
  return sh;
}

function getShipSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHIP_SHEET);
  if (!sh) sh = ss.insertSheet(SHIP_SHEET);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, S_NUM).setValues([['รหัสออเดอร์', 'เลขพัสดุ', 'สถานะ', 'วันที่จัดส่ง', 'วันที่ตีกลับ', 'หมายเหตุ / เหตุผล', 'อัปเดตล่าสุด']])
      .setFontWeight('bold').setBackground(GOLD).setFontColor(NAVY);
    sh.setFrozenRows(1);
    sh.getRange('B:B').setNumberFormat('@');
    sh.getRange('D:E').setNumberFormat('dd/MM/yyyy');
    sh.getRange('G:G').setNumberFormat('dd/MM/yyyy HH:mm');
  }
  return sh;
}

function getHistSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(HIST_SHEET);
  if (!sh) sh = ss.insertSheet(HIST_SHEET);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 7).setValues([['เวลา', 'รหัสออเดอร์', 'การกระทำ', 'โดย', 'ชื่อลูกค้า', 'ยอด (บาท)', 'รายละเอียด']])
      .setFontWeight('bold').setBackground(NAVY).setFontColor(GOLD);
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('dd/MM/yyyy HH:mm');
    sh.getRange('F:F').setNumberFormat('#,##0');
  }
  return sh;
}

function getPinSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(PIN_SHEET);
  if (!sh) sh = ss.insertSheet(PIN_SHEET);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 3).setValues([['ชื่อ', 'PIN', 'สิทธิ์']])
      .setFontWeight('bold').setBackground(NAVY).setFontColor('#ffffff');
    sh.setFrozenRows(1);
    sh.getRange('B:B').setNumberFormat('@');
    const rows = ADMINS.map(a => [a, '', ROLE_LABEL.admin])
      .concat(VIEWERS.map(a => [a, '', ROLE_LABEL.all]))
      .concat(TEAM.map(a => [a, '', ROLE_LABEL.team]));
    sh.getRange(2, 1, rows.length, 3).setValues(rows);
    sh.getRange(2, 3, 200, 1).setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList([ROLE_LABEL.admin, ROLE_LABEL.all, ROLE_LABEL.team], true).build());
    sh.getRange(rows.length + 3, 1).setValue('แอดมิน = เห็นและบันทึกเฉพาะออเดอร์ตัวเอง · ดูทั้งหมด = เห็นทุกคน (เจ้าของ / Head ฝ่าย เห็นแดชบอร์ด) · ทีมโลจิส = ใช้หน้าโลจิสติกส์').setFontColor('#64748b');
    sh.setColumnWidth(1, 160);
  }
  return sh;
}

// ======================= PIN / สิทธิ์ =======================
function pinMap_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('pin_map_v1');
  if (hit) return JSON.parse(hit);
  const sh = getPinSheet_();
  const last = sh.getLastRow();
  const map = {};
  if (last >= 2) {
    sh.getRange(2, 1, last - 1, 3).getDisplayValues().forEach(r => {
      const who = String(r[0]).trim(), pin = String(r[1]).trim(), lab = String(r[2]).trim();
      if (!who || !pin) return;
      let role = lab === ROLE_LABEL.team ? 'team' : lab === ROLE_LABEL.all ? 'all' : lab === ROLE_LABEL.admin ? 'admin'
        : (ADMINS.indexOf(who) >= 0 ? 'admin' : TEAM.indexOf(who) >= 0 ? 'team' : 'all');
      map[pin] = { who: who, role: role };
    });
  }
  cache.put('pin_map_v1', JSON.stringify(map), 300);
  return map;
}

function auth_(pin) {
  pin = String(pin || '').trim();
  const me = pin && pinMap_()[pin];
  if (!me) { Utilities.sleep(700); throw new Error('รหัส PIN ไม่ถูกต้อง'); }
  return me;
}

function need_(me, roles) {
  if (roles.indexOf(me.role) < 0) {
    throw new Error(me.role === 'team' ? 'PIN นี้เป็น PIN ทีมโลจิสติกส์ ใช้หน้านี้ไม่ได้' : 'PIN นี้ไม่มีสิทธิ์ใช้หน้านี้');
  }
}

/** แก้ PIN ในชีตแล้วอยากให้มีผลทันที: รันฟังก์ชันนี้ (ปกติรอ 5 นาที) */
function clearPinCache() { CacheService.getScriptCache().remove('pin_map_v1'); }

let CURRENT_ = null;

// ======================= ออเดอร์ =======================
function saveOrder(data) {
  const me = CURRENT_;
  if (!data || !data.date) throw new Error('กรุณาเลือกวันที่รับออเดอร์');
  const name = String(data.name || '').trim();
  if (!name) throw new Error('กรุณากรอกชื่อลูกค้า');
  const phone = String(data.phone || '').replace(/\D/g, '');
  if (!/^0\d{8,9}$/.test(phone)) throw new Error('เบอร์โทรต้องเป็นตัวเลข 9-10 หลัก ขึ้นต้นด้วย 0');
  const address = String(data.address || '').trim();
  if (CHANNELS.indexOf(data.channel) < 0) throw new Error('กรุณาเลือกช่องทางการรับออเดอร์');

  const qty = PRODUCTS.map(p => Math.max(0, Math.floor(Number((data.qty || {})[p.id]) || 0)));
  if (qty.every(q => q === 0)) throw new Error('กรุณาเลือกสินค้าอย่างน้อย 1 รายการ');

  let subtotal = 0;
  const items = [];
  PRODUCTS.forEach((p, i) => { if (qty[i] > 0) { subtotal += qty[i] * p.price; items.push(p.name + ' x' + qty[i]); } });
  const discount = Math.max(0, Math.floor(Number(data.discount) || 0));
  if (discount > subtotal) throw new Error('ส่วนลดต้องไม่เกินยอดรวมสินค้า');
  const total = subtotal - discount;

  const orderDate = parseDate_(data.date);
  const now = new Date();

  return withLock_(() => {
    const sh = getSheet_();
    let row, id, created, edited = '', admin, old = null;
    if (data.id) {
      row = findRowById_(sh, data.id);
      if (!row) throw new Error('ไม่พบออเดอร์ ' + data.id + ' (อาจถูกลบไปแล้ว)');
      id = data.id;
      old = sh.getRange(row, 1, 1, NUM_COLS).getDisplayValues()[0];
      created = sh.getRange(row, COL.CREATED).getValue();
      edited = now;
      admin = me.role === 'admin' ? old[COL.ADMIN - 1] : data.admin;   // แอดมินแก้ได้ แต่ชื่อเจ้าของออเดอร์คงเดิม
    } else {
      row = sh.getLastRow() + 1;
      id = ID_PREFIX + Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyMMdd-HHmmss') + Math.floor(Math.random() * 90 + 10);
      created = now;
      admin = me.role === 'admin' ? me.who : data.admin;
    }
    if (ADMINS.indexOf(admin) < 0) throw new Error('กรุณาเลือกชื่อแอดมิน');

    const values = [id, created, orderDate, admin, name, phone, address, data.channel]
      .concat(qty).concat([items.join(', '), discount, total, edited, me.who]);
    sh.getRange(row, COL.PHONE).setNumberFormat('@');
    sh.getRange(row, 1, 1, NUM_COLS).setValues([values]);

    if (old) {
      const fresh = sh.getRange(row, 1, 1, NUM_COLS).getDisplayValues()[0];
      const label = { [COL.DATE]: 'วันที่', [COL.ADMIN]: 'แอดมิน', [COL.NAME]: 'ชื่อ', [COL.PHONE]: 'เบอร์', [COL.ADDRESS]: 'ที่อยู่',
        [COL.CHANNEL]: 'ช่องทาง', [COL_ITEMS]: 'สินค้า', [COL_DISC]: 'ส่วนลด', [COL_TOTAL]: 'ยอด' };
      const diff = Object.keys(label).filter(c => String(old[c - 1]) !== String(fresh[c - 1]))
        .map(c => label[c] + ': ' + (old[c - 1] || '-') + ' → ' + (fresh[c - 1] || '-'));
      logHist_(id, 'แก้ไข', me.who, name, total, diff.length ? diff.join(' · ') : 'ไม่มีการเปลี่ยนแปลงข้อมูล');
    } else {
      logHist_(id, 'สร้าง', me.who, name, total, items.join(', ') + (discount ? ' · ส่วนลด ' + discount : ''));
    }
    return { id: id, total: total, subtotal: subtotal, discount: discount, updated: !!data.id };
  });
}

function logHist_(id, action, by, name, total, detail) {
  getHistSheet_().appendRow([new Date(), id, action, by || '', name || '', Number(total) || 0, detail || '']);
}

function listHistory(limit, id) {
  limit = Math.min(500, Math.max(1, Number(limit) || 50));
  const sh = getHistSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, 7).getValues();
  const tz = Session.getScriptTimeZone();
  const out = [];
  for (let i = vals.length - 1; i >= 0 && out.length < limit; i--) {
    const v = vals[i];
    if (id && String(v[1]) !== String(id)) continue;
    if (v[2] === 'สร้าง') continue;                   // แสดงเฉพาะแก้ไข / ยกเลิก / กู้คืน (การสร้างเก็บไว้ในชีตเป็นหลักฐาน)
    out.push({ time: v[0] instanceof Date ? Utilities.formatDate(v[0], tz, 'dd/MM/yy HH:mm') : String(v[0]),
      id: String(v[1]), action: String(v[2]), by: String(v[3]), name: String(v[4]), total: Number(v[5]) || 0, detail: String(v[6]) });
  }
  return out;
}

function cancelOrder(id, by, reason) {
  id = String(id || '');
  const me = CURRENT_;
  return withLock_(() => {
    const o = allOrders_().find(x => x.id === id);
    if (!o) throw new Error('ไม่พบออเดอร์ ' + id);
    if (o.status === ST_SHIP) throw new Error('ออเดอร์นี้จัดส่งแล้ว ยกเลิกไม่ได้ ให้ฝ่ายโลจิสบันทึกเป็น "ตีกลับ"');
    if (o.status === ST_CX) return { id: id };
    const note = String(reason || '').trim();
    upsertShip_(getShipSheet_(), shipMap_(), id, { status: ST_CX, shipDate: '', returnDate: '', returnNote: note });
    logHist_(id, 'ยกเลิก', me.who, o.name, o.total, note ? 'เหตุผล: ' + note : '');
    return { id: id };
  });
}

function restoreOrder(id, by) {
  id = String(id || '');
  const me = CURRENT_;
  return withLock_(() => {
    const o = allOrders_().find(x => x.id === id);
    if (!o) throw new Error('ไม่พบออเดอร์ ' + id);
    upsertShip_(getShipSheet_(), shipMap_(), id, { status: ST_WAIT, shipDate: '', returnDate: '', returnNote: '' });
    logHist_(id, 'กู้คืน', me.who, o.name, o.total, 'กลับเป็น "รอจัดส่ง"');
    return { id: id };
  });
}

function findRowById_(sh, id) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const ids = sh.getRange(2, COL.ID, last - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

function parseDate_(s) {
  const parts = String(s).split('-').map(Number);
  if (parts.length !== 3 || parts.some(isNaN)) throw new Error('วันที่ไม่ถูกต้อง');
  return new Date(parts[0], parts[1] - 1, parts[2]);
}
function ymd_(d) { return d instanceof Date ? Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd') : ''; }
function normTrack_(s) { return String(s || '').toUpperCase().replace(/[^0-9A-Z\-]/g, ''); }
function trackList_(v) {
  const arr = Array.isArray(v) ? v : String(v || '').split(/[,\s]+/);
  const out = [];
  arr.map(normTrack_).forEach(t => { if (t && out.indexOf(t) < 0) out.push(t); });
  return out;
}

function shipMap_() {
  const sh = getShipSheet_();
  const last = sh.getLastRow();
  const map = {};
  if (last < 2) return map;
  sh.getRange(2, 1, last - 1, S_NUM).getValues().forEach((v, i) => {
    if (!v[0]) return;
    map[String(v[0])] = {
      row: i + 2,
      tracking: String(v[SCOL.TRACK - 1] || ''),
      status: String(v[SCOL.STATUS - 1] || '') || ST_WAIT,
      shipDate: ymd_(v[SCOL.SHIP - 1]),
      returnDate: ymd_(v[SCOL.RET - 1]),
      returnNote: String(v[SCOL.NOTE - 1] || '')
    };
  });
  return map;
}

/** ออเดอร์ทั้งหมดพร้อมข้อมูลจัดส่ง (ล่าสุดก่อน) */
function allOrders_() {
  const sh = getSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const range = sh.getRange(2, 1, last - 1, NUM_COLS);
  const vals = range.getValues(), disp = range.getDisplayValues();
  const ship = shipMap_();
  const out = [];
  for (let i = vals.length - 1; i >= 0; i--) {
    const v = vals[i];
    if (!v[COL.ID - 1]) continue;
    const id = String(v[COL.ID - 1]);
    const s = ship[id] || {};
    const qty = {};
    PRODUCTS.forEach((p, k) => { qty[p.id] = Number(v[COL.FIRST_QTY - 1 + k]) || 0; });
    const d = v[COL.DATE - 1];
    out.push({
      id: id,
      date: d instanceof Date ? ymd_(d) : String(d),
      dateText: disp[i][COL.DATE - 1],
      admin: String(v[COL.ADMIN - 1]),
      name: String(v[COL.NAME - 1]),
      phone: disp[i][COL.PHONE - 1],
      address: String(v[COL.ADDRESS - 1] || ''),
      channel: String(v[COL.CHANNEL - 1]),
      qty: qty,
      items: String(v[COL_ITEMS - 1]),
      discount: Number(v[COL_DISC - 1]) || 0,
      total: Number(v[COL_TOTAL - 1]) || 0,
      tracking: s.tracking || '',
      status: s.status || ST_WAIT,
      shipDate: s.shipDate || '',
      returnDate: s.returnDate || '',
      returnNote: s.returnNote || ''
    });
  }
  return out;
}

/** แอดมินต้องค้นหา/แก้ออเดอร์ของทุกคนได้ (หน้า "ออเดอร์ของฉัน" กรองฝั่งเว็บ) */
function allOrders() { return allOrders_(); }

function searchOrders(query) {
  const q = String(query || '').trim().toLowerCase();
  if (!q) return [];
  const qDigits = q.replace(/\D/g, '');
  const qTrack = normTrack_(q);
  const out = [];
  const list = allOrders_();
  for (let i = 0; i < list.length && out.length < 50; i++) {
    const o = list[i];
    const phone = String(o.phone).replace(/\D/g, '');
    const hit = o.name.toLowerCase().indexOf(q) >= 0
      || (qDigits.length >= 3 && phone.indexOf(qDigits) >= 0)
      || (qTrack.length >= 4 && o.tracking && o.tracking.toUpperCase().indexOf(qTrack) >= 0)
      || o.id.toLowerCase() === q;
    if (hit) out.push(o);
  }
  return out;
}

// ======================= โลจิสติกส์ =======================
function listLogistics(f) {
  f = f || {};
  const q = String(f.q || '').trim().toLowerCase();
  const qDigits = q.replace(/\D/g, '');
  const qTrack = normTrack_(q);
  const inRange = (v, a, b) => (!a || (v && v >= a)) && (!b || (v && v <= b));
  const out = [];
  const list = allOrders_();
  for (let i = 0; i < list.length && out.length < 500; i++) {
    const o = list[i];
    if (f.status && f.status !== o.status) continue;
    if (!inRange(o.date, f.orderFrom, f.orderTo)) continue;
    if ((f.shipFrom || f.shipTo) && !inRange(o.shipDate, f.shipFrom, f.shipTo)) continue;
    if (q) {
      const phone = String(o.phone).replace(/\D/g, '');
      const hit = o.name.toLowerCase().indexOf(q) >= 0
        || (qDigits.length >= 3 && phone.indexOf(qDigits) >= 0)
        || (qTrack.length >= 3 && o.tracking.toUpperCase().indexOf(qTrack) >= 0)
        || o.id.toLowerCase().indexOf(q) >= 0;
      if (!hit) continue;
    }
    out.push(o);
  }
  return out;
}

function findByTracking(code) {
  const t = normTrack_(code);
  if (!t) return null;
  const list = allOrders_();
  for (let i = 0; i < list.length; i++) if (trackList_(list[i].tracking).indexOf(t) >= 0) return list[i];
  return null;
}

function upsertShip_(sh, map, id, patch) {
  const cur = map[id] || { tracking: '', status: ST_WAIT, shipDate: '', returnDate: '', returnNote: '' };
  const n = Object.assign({}, cur, patch);
  const row = cur.row || (sh.getLastRow() + 1);
  const toD = s => s ? parseDate_(s) : '';
  sh.getRange(row, SCOL.TRACK).setNumberFormat('@');
  sh.getRange(row, 1, 1, S_NUM).setValues([[id, n.tracking, n.status, toD(n.shipDate), toD(n.returnDate), n.returnNote, new Date()]]);
  n.row = row;
  map[id] = n;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { const r = fn(); SpreadsheetApp.flush(); return r; }
  finally { lock.releaseLock(); }
}

function checkIds_(ids) {
  if (!ids || !ids.length) throw new Error('กรุณาเลือกออเดอร์อย่างน้อย 1 รายการ');
  const sh = getSheet_();
  const last = sh.getLastRow();
  const have = {};
  if (last >= 2) sh.getRange(2, COL.ID, last - 1, 1).getValues().forEach(r => have[String(r[0])] = 1);
  ids.forEach(id => { if (!have[id]) throw new Error('ไม่พบออเดอร์ ' + id); });
}

/** ตั้งเลขพัสดุของออเดอร์ (ส่งเป็นรายการ ได้หลายกล่อง / ส่งรายการว่างเพื่อลบทั้งหมด) */
function setTracking(id, tracking) {
  id = String(id || '');
  const list = trackList_(tracking);
  checkIds_([id]);
  return withLock_(() => {
    const sh = getShipSheet_();
    const map = shipMap_();
    for (const k in map) {
      if (k === id || !map[k].tracking) continue;
      const other = trackList_(map[k].tracking);
      list.forEach(t => { if (other.indexOf(t) >= 0) throw new Error('เลขพัสดุ ' + t + ' ถูกใช้กับออเดอร์ ' + k + ' แล้ว'); });
    }
    const joined = list.join(',');
    upsertShip_(sh, map, id, { tracking: joined });
    return { id: id, tracking: joined };
  });
}

function markShipped(ids, shipDate) {
  if (!shipDate) throw new Error('กรุณาเลือกวันที่จัดส่ง');
  parseDate_(shipDate);
  ids = (ids || []).map(String);
  checkIds_(ids);
  return withLock_(() => {
    const sh = getShipSheet_();
    const map = shipMap_();
    let n = 0;
    ids.forEach(id => {
      if (map[id] && map[id].status === ST_CX) return;   // ข้ามออเดอร์ที่ยกเลิก
      upsertShip_(sh, map, id, { status: ST_SHIP, shipDate: shipDate, returnDate: '', returnNote: '' }); n++;
    });
    return { count: n };
  });
}

function markReturned(ids, returnDate, note) {
  if (!returnDate) throw new Error('กรุณาเลือกวันที่ตีกลับ');
  parseDate_(returnDate);
  ids = (ids || []).map(String);
  checkIds_(ids);
  note = String(note || '').trim();
  return withLock_(() => {
    const sh = getShipSheet_();
    const map = shipMap_();
    ids.forEach(id => upsertShip_(sh, map, id, { status: ST_RET, returnDate: returnDate, returnNote: note }));
    return { count: ids.length };
  });
}

function resetStatus(ids) {
  ids = (ids || []).map(String);
  checkIds_(ids);
  return withLock_(() => {
    const sh = getShipSheet_();
    const map = shipMap_();
    ids.forEach(id => upsertShip_(sh, map, id, { status: ST_WAIT, shipDate: '', returnDate: '', returnNote: '' }));
    return { count: ids.length };
  });
}

// ======================= ค่าคอม =======================
/** ค่าคอมรายเดือน (month = 'yyyy-MM') นับตามวันที่รับออเดอร์ · คิดจากยอดสุทธิที่จัดส่งแล้ว */
function commission(month, pin) {
  const me = auth_(pin);
  if (me.role === 'team') throw new Error('PIN นี้เป็น PIN ทีมโลจิสติกส์ ไม่มีค่าคอม');
  month = String(month || '');
  if (!/^\d{4}-\d{2}$/.test(month)) throw new Error('เดือนไม่ถูกต้อง');
  const owner = me.role !== 'admin';
  const names = owner ? ADMINS.slice() : [me.who];
  const rows = {};
  names.forEach(a => rows[a] = { admin: a, n: 0, ship: 0, shipN: 0, wait: 0, waitN: 0, ret: 0, retN: 0, com: 0 });
  allOrders_().forEach(o => {
    if (String(o.date).slice(0, 7) !== month || o.status === ST_CX) return;
    if (!owner && o.admin !== me.who) return;
    const r = rows[o.admin] || (rows[o.admin] = { admin: o.admin, n: 0, ship: 0, shipN: 0, wait: 0, waitN: 0, ret: 0, retN: 0, com: 0 });
    r.n++;
    if (o.status === ST_SHIP) { r.ship += o.total; r.shipN++; }
    else if (o.status === ST_RET) { r.ret += o.total; r.retN++; }
    else { r.wait += o.total; r.waitN++; }
  });
  const list = Object.keys(rows).map(k => { const r = rows[k]; r.com = Math.round(r.ship * COMMISSION_RATE * 100) / 100; return r; });
  return { who: me.who, owner: owner, month: month, rate: COMMISSION_RATE, rows: list };
}

// ======================= API (เรียกจากเว็บบน GitHub Pages) =======================
const ANY = ['admin', 'all', 'team'], OFFICE = ['admin', 'all'], LOGI = ['team', 'all'];
const API_ = {
  config:        { roles: ANY,    fn: () => ({ brand: BRAND, admins: ADMINS, channels: CHANNELS, products: PRODUCTS, rate: COMMISSION_RATE, me: CURRENT_ }) },
  allOrders:     { roles: OFFICE, fn: allOrders },
  searchOrders:  { roles: ANY,    fn: searchOrders },
  saveOrder:     { roles: OFFICE, fn: saveOrder },
  listHistory:   { roles: OFFICE, fn: listHistory },
  cancelOrder:   { roles: OFFICE, fn: cancelOrder },
  restoreOrder:  { roles: OFFICE, fn: restoreOrder },
  listLogistics: { roles: LOGI,   fn: listLogistics },
  findByTracking:{ roles: LOGI,   fn: findByTracking },
  setTracking:   { roles: LOGI,   fn: setTracking },
  markShipped:   { roles: LOGI,   fn: markShipped },
  markReturned:  { roles: LOGI,   fn: markReturned },
  resetStatus:   { roles: LOGI,   fn: resetStatus }
};

function doPost(e) {
  let out;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (req.action === 'commission') {
      out = { ok: true, data: commission.apply(null, req.args || []) };
    } else {
      const a = API_[req.action];
      if (!a) throw new Error('ไม่รู้จักคำสั่ง ' + req.action);
      CURRENT_ = auth_(req.pin);
      need_(CURRENT_, a.roles);
      out = { ok: true, data: a.fn.apply(null, req.args || []) };
    }
  } catch (err) {
    out = { ok: false, error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function doGet() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true, app: BRAND + ' API', sheet: SpreadsheetApp.getActiveSpreadsheet().getName() }))
    .setMimeType(ContentService.MimeType.JSON);
}
