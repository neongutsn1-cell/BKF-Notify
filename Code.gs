/**
 * BKF MAINTENANCE - Backend (Google Apps Script)
 *
 * แยกเก็บใบแจ้งซ่อมตามประเภทเครื่องจักร (จัดอัตโนมัติจากแผนก/เครื่องจักรย่อย)
 *   เครื่องจักร A -> ชีต Tickets_A
 *   เครื่องจักร B -> ชีต Tickets_B
 *
 * ถ้ามีข้อมูลเก่าอยู่ในชีต "Tickets" ให้รันฟังก์ชัน setup() หนึ่งครั้งเพื่อย้ายข้อมูลเข้า A/B
 *
 * หมายเหตุเรื่องล็อก: ฟังก์ชันที่เขียนข้อมูล (create/update/nudge) ถือล็อกเฉพาะช่วงที่เขียนชีตเท่านั้น
 * งานที่ช้า (อัปโหลดรูป, อ่านใบงานทั้งหมดส่งกลับแอป, ส่ง Push) ทำนอกล็อก เพื่อไม่ให้คนอื่นต้องรอจน Lock timeout
 */
const TICKET_PREFIX = 'BKF';
const SPREADSHEET_ID = '';
const SHEET_NAMES   = { A: 'Tickets_A', B: 'Tickets_B' };
const PHOTO_FOLDER  = 'BKF_Maintenance_Photos';
const ID_DIGITS     = 4;
const LOCK_WAIT_MS  = 30000;              // รอคิวล็อกได้นานสุดกี่มิลลิวินาที

/**
 * เครื่องจักร A  (นอกนั้นเป็น B ทั้งหมด)
 *   '*'      = ทุกเครื่องย่อยในแผนกนั้นเป็น A
 *   [ ... ]  = เฉพาะเครื่องย่อยที่ระบุเป็น A
 * ต้องตรงกับ CLASS_A ใน Index.html
 */
const POWER_A = ['Hotoil','Stream Gen','ปั้มลม Hitachi','ปั้มลม TU Fusheng','ปั้มลม TI Fusheng','ปั้มลม Herta','เครื่องผลิตในโตรเจน N2','Booster N2','Vacum Pump','ปั้มน้ำCooling'];
const CLASS_A = {
  'ห้องพลังงาน': POWER_A,
  'ห้องพลังงาน เตา': POWER_A,   // ชื่อแผนกใหม่ในหน้าแอป (ชื่อเดิมด้านบนเก็บไว้สำหรับใบงานเก่า)
  'แผนกตียาง TM': ['เครื่องBathoff','SPM75','BM3'],
  'แผนกออกยางแผ่นมอเตอร์ไซค์':['Berstorff'],
  'แผนกออกยางแผ่นจักรยาน':['HV90'],
  'แผนกเคลือบผ้าใบ/ในล่อน TEN':['Calender','ตัดไนล่อน'],
  'แผนกออกท่อยางใน TEU':['RCM'],
};

const HEADERS = [
  'id', 'createdAt', 'reporter', 'mainDept', 'subDept', 'category', 'machineNo',
  'symptom', 'detail', 'urgency', 'status', 'technician', 'acceptedAt',
  'startedAt', 'completedAt', 'repairNote', 'cancelReason', 'photoUrl',
  'nudgeCount', 'nudgeAt', 'machineStopped', 'archivedAt'
];
// คอลัมน์คำนวณอัตโนมัติ (เวลาไทย + รวมเวลาซ่อม) ต่อท้ายตาราง แอปไม่ได้อ่านค่าจากตรงนี้
const HEADER_TH = ['เลขใบงาน','วันเวลาแจ้ง','ผู้แจ้ง','แผนก','เครื่องจักรย่อย','ประเภทปัญหา','เครื่องที่',
  'อาการเสีย','รายละเอียด','ความเร่งด่วน','สถานะ','ช่าง','เวลารับงาน','เวลาเริ่มซ่อม','เวลาซ่อมเสร็จ',
  'บันทึกการซ่อม','เหตุผลยกเลิก','รูปภาพ','จำนวนครั้งที่เร่ง','เวลาที่เร่งล่าสุด','หยุดเครื่อง','เวลาที่ซ่อนจากแอป'];
const DERIVED_HEADERS = ['รวมเวลาซ่อม'];
const ALL_HEADERS = HEADER_TH.concat(DERIVED_HEADERS);
const SUMMARY_SHEET = 'สรุปเวลาซ่อม';
const ARCHIVE_STATUSES = ['done', 'cancelled'];   // สถานะที่ถูกซ่อนจากแอปทุกต้นเดือน (เพิ่ม 'cancelled' ได้ถ้าต้องการ)
const DATE_FIELDS    = ['createdAt', 'acceptedAt', 'startedAt', 'completedAt', 'nudgeAt'];
const LOCKED_FIELDS  = ['id', 'photoUrl', 'nudgeCount', 'nudgeAt', 'archivedAt'];
const REPORTER_FIELDS = ['mainDept', 'subDept', 'machineNo', 'symptom', 'detail'];   // ผู้แจ้งแก้ได้เฉพาะช่องเหล่านี้
const NUDGE_COOLDOWN_MIN = 15;
const URGENCIES      = ['urgent', 'high', 'normal', 'holiday', 'pm'];
const STATUSES       = ['waiting', 'accepted', 'fixing', 'parts', 'done', 'holiday', 'cancelled'];
const MAX_TEXT       = 2000;

// ===== การแจ้งเตือนแบบ Push ผ่าน OneSignal (ดังแม้ปิดแอป) =====
// ว่างไว้ = ไม่ส่งการแจ้งเตือน (ระบบอื่นทำงานปกติ)
const ONESIGNAL_APP_ID   = 'c9d7857e-a66e-4796-93bf-bdf6a735ea0c';   // App ID จาก OneSignal
const ONESIGNAL_REST_KEY = PropertiesService.getScriptProperties().getProperty('ONESIGNAL_REST_KEY') || '';   // REST API Key จาก OneSignal
const APP_URL            = 'https://neongutsn1-cell.github.io/BKF-Notify/app.html';   // ลิงก์ที่จะเปิดเมื่อกดการแจ้งเตือน (ว่างไว้ได้)
const PUSH_QUEUE_ = [];

// เปิดหน้าเว็บ (ไฟล์ Index.html ในโปรเจกต์) หน้าเว็บเรียกฟังก์ชันด้านล่างผ่าน google.script.run
// หมายเหตุ: ช่องทาง API สำหรับหน้าเว็บที่โฮสต์ภายนอก (doPost / คำสั่งใน doGet) ถูกเอาออกไว้ก่อน จะเพิ่มกลับตอนเชื่อมต่อภายนอก
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('BKF MAINTENANCE - ระบบแจ้งซ่อมโรงงาน')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/* ===== ประกาศจากช่าง ===== */
function getAnnouncement_() {
  const raw = PropertiesService.getScriptProperties().getProperty('TECH_ANNOUNCEMENT');
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (e) { return null; }
}
function setAnnouncement(text, author, token) {
  if (!techFromToken_(token)) return { success: false, message: 'ต้องเข้าสู่ระบบช่างก่อน' };
  const cleanText = clean_(text);
  const props = PropertiesService.getScriptProperties();
  if (!cleanText) {
    props.deleteProperty('TECH_ANNOUNCEMENT');
    bumpVer_();
    return { success: true, announcement: null };
  }
  const obj = { text: cleanText, author: clean_(author), updatedAt: new Date().toISOString() };
  props.setProperty('TECH_ANNOUNCEMENT', JSON.stringify(obj));
  bumpVer_();
  return { success: true, announcement: obj };
}


/* ===== รหัสผ่านช่าง + token (ตรวจที่หลังบ้าน ไม่มีรหัสในหน้าเว็บ) ===== */
const TOKEN_DAYS = 180;   // เข้าสู่ระบบช่างค้างไว้ในเครื่องได้กี่วัน

function sha256Hex_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 0xff).toString(16)).slice(-2); }).join('');
}
function pwHash_(pw) {
  const props = PropertiesService.getScriptProperties();
  let salt = props.getProperty('TECH_SALT');
  if (!salt) { salt = Utilities.getUuid(); props.setProperty('TECH_SALT', salt); }
  return sha256Hex_(salt + '|' + pw);
}
// ตั้งรหัส: ใส่ Script Property ชื่อ NEW_TECH_PASSWORD แล้วรันฟังก์ชันนี้
function setTechPassword() {
  assertOwner_();
  const props = PropertiesService.getScriptProperties();
  const pw = props.getProperty('NEW_TECH_PASSWORD') || '';
  if (pw.length < 8) throw new Error('ตั้ง NEW_TECH_PASSWORD อย่างน้อย 8 ตัวอักษร');
  props.setProperty('TECH_PW_HASH', pwHash_(pw));
  props.setProperty('TOKEN_SECRET', Utilities.getUuid());
  props.deleteProperty('NEW_TECH_PASSWORD');
}
function tokenKey_() {
  const props = PropertiesService.getScriptProperties();
  let secret = props.getProperty('TOKEN_SECRET');
  if (!secret) { secret = Utilities.getUuid(); props.setProperty('TOKEN_SECRET', secret); }
  return secret + (props.getProperty('TECH_PW_HASH') || '');
}
function makeToken_(name) {
  const payload = Utilities.base64EncodeWebSafe(
    Utilities.newBlob(JSON.stringify({ n: name, e: Date.now() + TOKEN_DAYS * 86400000 })).getBytes());
  return payload + '.' + Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, tokenKey_()));
}
// คืนชื่อช่างถ้า token ถูกต้องและยังไม่หมดอายุ ไม่งั้นคืน ''
function techFromToken_(token) {
  try {
    const p = String(token || '').split('.');
    if (p.length !== 2) return '';
    if (Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(p[0], tokenKey_())) !== p[1]) return '';
    const d = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(p[0])).getDataAsString());
    return d.e > Date.now() ? String(d.n || 'ช่าง') : '';
  } catch (e) { return ''; }
}
function techLogin(name, password) {
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('tech_fail') || 0);
  if (fails >= 8) return { success: false, message: 'ใส่รหัสผิดหลายครั้ง กรุณารอ 10 นาทีแล้วลองใหม่' };
  const stored = PropertiesService.getScriptProperties().getProperty('TECH_PW_HASH');
  if (!stored) return { success: false, message: 'ยังไม่ได้ตั้งรหัสผ่านช่างที่หลังบ้าน (รันฟังก์ชัน setTechPassword)' };
  if (pwHash_(String(password == null ? '' : password)) !== stored) {
    cache.put('tech_fail', String(fails + 1), 600);
    return { success: false, message: 'รหัสผ่านไม่ถูกต้อง กรุณาลองใหม่อีกครั้ง' };
  }
  cache.remove('tech_fail');
  const n = clean_(name);
  return { success: true, name: n, token: makeToken_(n) };
}
function techCheck(token) {
  const n = techFromToken_(token);
  return n ? { success: true, name: n } : { success: false };
}

/* ===== เวอร์ชันข้อมูล / เบอร์โทรช่าง / ข้อมูลรวมสำหรับแอป ===== */
function bumpVer_() {
  const v = Date.now() + '-' + Math.floor(Math.random() * 1e6);
  PropertiesService.getScriptProperties().setProperty('DATA_VER', v);
  CacheService.getScriptCache().put('DATA_VER', v, 600);
}
function getVersion() {
  const c = CacheService.getScriptCache();
  let v = c.get('DATA_VER');
  if (!v) {
    v = PropertiesService.getScriptProperties().getProperty('DATA_VER') || '0';
    c.put('DATA_VER', v, 600);
  }
  return v;
}
function getPhone_() { return PropertiesService.getScriptProperties().getProperty('TECH_PHONE') || ''; }
function setPhone(phone, token) {
  if (!techFromToken_(token)) return { success: false, message: 'ต้องเข้าสู่ระบบช่างก่อน' };
  const p = String(phone == null ? '' : phone).replace(/[^0-9+]/g, '').slice(0, 15);
  if (p.replace(/\D/g, '').length < 8) return { success: false, message: 'เบอร์โทรไม่ถูกต้อง' };
  PropertiesService.getScriptProperties().setProperty('TECH_PHONE', p);
  bumpVer_();
  return { success: true, phone: p };
}
// ใบงานทั้งหมดรวมที่ซ่อนจากแอปแล้ว (ใช้เฉพาะหน้าสถิติของช่าง)
function getStatsTickets(token) {
  if (!techFromToken_(token)) return { success: false, message: 'ต้องเข้าสู่ระบบช่างก่อน' };
  return { success: true, tickets: readAllTickets_(true) };
}

/* ===== ประเภทเครื่องจักร A / B ===== */
function norm_(s) { return String(s == null ? '' : s).replace(/\s+/g, '').toLowerCase(); }

const CLASS_A_N = (function () {
  const out = {};
  Object.keys(CLASS_A).forEach(function (k) {
    const v = CLASS_A[k];
    out[norm_(k)] = v === '*' ? '*' : v.map(norm_);
  });
  return out;
})();

/* ===== สร้าง / แก้ไข / เร่ง =====
 * รูปแบบเดียวกันทั้ง 3 ฟังก์ชัน: ตรวจข้อมูล/อัปโหลดรูป (นอกล็อก) -> เขียนชีต (ในล็อก สั้นที่สุด)
 * -> ปล่อยล็อก -> ส่ง Push / อ่านใบงานทั้งหมดส่งกลับแอป (นอกล็อก)
 */
function createTicket(payload) {
  payload = payload || {};
  if (!clean_(payload.reporter) || !clean_(payload.mainDept) || !clean_(payload.category) || !clean_(payload.symptom)) {
    return { success: false, message: 'ข้อมูลไม่ครบ' };
  }
  // อัปโหลดรูปก่อนเข้าล็อก (ขั้นตอนนี้ช้าที่สุด) ใช้ชื่อชั่วคราว แล้วค่อยเปลี่ยนเป็นเลขใบงานทีหลัง
  const photo = savePhoto_(payload.photoBase64, 'tmp_' + Utilities.getUuid().slice(0, 8));
  const lock = LockService.getScriptLock();
  try { lock.waitLock(LOCK_WAIT_MS); }
  catch (e) { trashFile_(photo.file); throw e; }
  let res;
  try {
    res = createLocked_(payload, photo.url);
  } catch (err) {
    trashFile_(photo.file);
    res = { success: false, message: String(err) };
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
  flushPush_();
  if (!res.success) return res;
  try { if (photo.file) photo.file.setName(res.id + '.jpg'); } catch (e) {}
  res.tickets = readAllTickets_();
  res.photoFailed = !!payload.photoBase64 && !photo.url;
  return res;
}

function createLocked_(payload, photoUrl) {
  const reporter = clean_(payload.reporter);
  const mainDept = clean_(payload.mainDept);
  const category = clean_(payload.category);
  const symptom  = clean_(payload.symptom);
  let urgency = URGENCIES.indexOf(payload.urgency) >= 0 ? payload.urgency : 'normal';
  if (urgency === 'pm' && !techFromToken_(payload.token)) urgency = 'normal';   // งาน PM สร้างได้เฉพาะช่าง
  const initialStatus = urgency === 'holiday' ? 'holiday' : 'waiting';
  const subDept = clean_(payload.subDept);
  const cls = machineClassOf_(mainDept, subDept);
  const sheet = getSheet_(cls);
  const id = nextId_();
  const t = {
    id: id, createdAt: new Date().toISOString(), reporter: reporter, mainDept: mainDept,
    subDept: subDept, category: category, machineNo: clean_(payload.machineNo),
    symptom: symptom, detail: clean_(payload.detail), urgency: urgency, status: initialStatus,
    technician: '', acceptedAt: '', startedAt: '', completedAt: '', repairNote: '', cancelReason: '',
    photoUrl: photoUrl || '', nudgeCount: '0', nudgeAt: '', machineStopped: '', archivedAt: ''
  };
  writeRow_(sheet, sheet.getLastRow() + 1, t);
  queueNewTicketPush_(t);
  return { success: true, id: id };
}

function updateTicket(item, token) {
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_WAIT_MS);
  let res;
  try {
    res = updateLocked_(item, token);
  } catch (err) {
    res = { success: false, message: String(err) };
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
  flushPush_();
  if (res.success) res.tickets = readAllTickets_();
  return res;
}

function updateLocked_(item, token) {
  if (!item || !item.id) return { success: false, message: 'ไม่พบเลขใบงาน' };
  const loc = locate_(item.id);
  if (!loc) return { success: false, message: 'ไม่พบใบงาน ' + item.id };
  const current = rowToObj_(loc.sheet.getRange(loc.row, 1, 1, HEADERS.length).getValues()[0]);
  const oldStatus = current.status;
  const isTech = !!techFromToken_(token);
  if (!isTech) {   // ผู้แจ้ง: แก้ได้เฉพาะใบงานของตัวเองที่ยังไม่ปิด และเฉพาะช่องข้อมูลทั่วไป
    if (current.status === 'done' || current.status === 'cancelled') return { success: false, message: 'ใบงานปิดแล้ว แก้ไขไม่ได้' };
    if (!item.editor || clean_(item.editor) !== current.reporter) return { success: false, message: 'แก้ไขได้เฉพาะผู้แจ้งหรือช่างเท่านั้น' };
  }
  HEADERS.forEach(function (k) {
    if (LOCKED_FIELDS.indexOf(k) >= 0 || !(k in item) || (!isTech && REPORTER_FIELDS.indexOf(k) < 0)) return;
    let v = item[k];
    if (DATE_FIELDS.indexOf(k) >= 0) v = normalizeDate_(v, current[k]);
    else if (k === 'status') v = STATUSES.indexOf(v) >= 0 ? v : current.status;
    else if (k === 'urgency') v = URGENCIES.indexOf(v) >= 0 ? v : current.urgency;
    else v = clean_(v);
    current[k] = v;
  });
  // ถ้าแก้แผนก/เครื่องย่อยแล้วประเภทเปลี่ยน A <-> B ให้ย้ายแถวไปชีตที่ถูกต้อง
  const newCls = machineClassOf_(current.mainDept, current.subDept);
  if (newCls === loc.cls) {
    writeRow_(loc.sheet, loc.row, current);
  } else {
    const dest = getSheet_(newCls, loc.ss);
    writeRow_(dest, dest.getLastRow() + 1, current);   // เขียนปลายทางก่อน แล้วค่อยลบต้นทาง
    loc.sheet.deleteRow(loc.row);
  }
  if (current.status !== oldStatus) queueStatusPush_(current);
  return { success: true };
}

function nudgeTicket(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_WAIT_MS);
  let res;
  try {
    res = nudgeLocked_(id);
  } catch (err) {
    res = { success: false, message: String(err) };
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
  flushPush_();
  if (res.success) res.tickets = readAllTickets_();
  return res;
}

function nudgeLocked_(id) {
  const loc = locate_(id);
  if (!loc) return { success: false, message: 'ไม่พบใบงาน' };
  const t = rowToObj_(loc.sheet.getRange(loc.row, 1, 1, HEADERS.length).getValues()[0]);
  if (t.status !== 'waiting') return { success: false, message: 'ช่างรับงานนี้แล้ว' };
  const last = t.nudgeAt ? new Date(t.nudgeAt) : null;
  if (last && !isNaN(last)) {
    const left = NUDGE_COOLDOWN_MIN - Math.floor((Date.now() - last) / 60000);
    if (left > 0) return { success: false, message: 'เพิ่งเร่งไปแล้ว รออีก ' + left + ' นาที' };
  }
  t.nudgeCount = String((Number(t.nudgeCount) || 0) + 1);
  t.nudgeAt = new Date().toISOString();
  writeRow_(loc.sheet, loc.row, t);
  queuePush_(techFilter_(), '🔔 ผู้แจ้งเร่งงาน ' + t.id, ticketLine_(t, true));
  return { success: true };
}

/* ===== แจ้งเตือน Push (OneSignal) ===== */
function techFilter_() { return [{ field: 'tag', key: 'role', relation: '=', value: 'tech' }]; }
function reporterFilter_(name) { return [{ field: 'tag', key: 'reporter', relation: '=', value: name }]; }

function ticketLine_(t, withReporter) {
  return t.mainDept + (t.subDept ? ' • ' + t.subDept : '') + (t.machineNo ? ' (' + t.machineNo + ')' : '') +
    ' — ' + t.symptom + (withReporter && t.reporter ? ' · โดย ' + t.reporter : '');
}

function queuePush_(filters, title, body) { PUSH_QUEUE_.push({ filters: filters, title: title, body: body }); }

function queueNewTicketPush_(t) {
  if (t.status !== 'waiting' || t.urgency === 'pm') return;   // วันหยุด/PM ไม่ต้องปลุกช่าง
  const head = t.urgency === 'urgent' ? '🚨 ฉุกเฉิน! ใบแจ้งซ่อมใหม่ '
             : t.urgency === 'high'   ? '🟠 ด่วน ใบแจ้งซ่อมใหม่ '
             : '🔧 ใบแจ้งซ่อมใหม่ ';
  queuePush_(techFilter_(), head + t.id, ticketLine_(t, true));
}

function queueStatusPush_(t) {
  if (!t.reporter) return;
  const heads = { accepted: '📋 ช่างรับงานแล้ว ', fixing: '🔧 กำลังซ่อม ', parts: '⏳ รออะไหล่ ', done: '✅ ซ่อมเสร็จแล้ว ', cancelled: '🚫 ยกเลิกใบงาน ' };
  const head = heads[t.status];
  if (!head) return;
  let body = (t.technician ? 'ช่าง' + t.technician + ' · ' : '') + ticketLine_(t, false);
  if (t.status === 'parts' && t.repairNote) body += ' (' + t.repairNote + ')';
  if (t.status === 'cancelled' && t.cancelReason) body += ' (เหตุผล: ' + t.cancelReason + ')';
  queuePush_(reporterFilter_(t.reporter), head + t.id, body);
}

function flushPush_() {
  while (PUSH_QUEUE_.length) {
    const m = PUSH_QUEUE_.shift();
    sendPush_(m.filters, m.title, m.body);
  }
}

function sendPush_(filters, title, body) {
  if (!ONESIGNAL_APP_ID || !ONESIGNAL_REST_KEY) return;
  try {
    const payload = {
      app_id: ONESIGNAL_APP_ID, target_channel: 'push', filters: filters,
      headings: { en: title }, contents: { en: body }
    };
    if (APP_URL) payload.url = APP_URL;
    const res = UrlFetchApp.fetch('https://api.onesignal.com/notifications?c=push', {
      method: 'post', contentType: 'application/json; charset=utf-8',
      headers: { Authorization: 'Key ' + ONESIGNAL_REST_KEY },
      payload: JSON.stringify(payload), muteHttpExceptions: true
    });
    Logger.log('OneSignal ' + res.getResponseCode() + ': ' + res.getContentText());
  } catch (err) {
    Logger.log('OneSignal error: ' + err);   // ส่งแจ้งเตือนไม่ได้ ต้องไม่ทำให้การบันทึกใบงานล้มเหลว
  }
}

// รันจาก Apps Script Editor เพื่อทดสอบ (และอนุญาตสิทธิ์ "เชื่อมต่อบริการภายนอก" ครั้งแรก)
function testPush() {
  assertOwner_();
  sendPush_(techFilter_(), '✅ ทดสอบการแจ้งเตือน', 'ถ้าเห็นข้อความนี้ แปลว่าระบบแจ้งเตือนทำงานแล้ว');
}

/* ===== Spreadsheet / Sheet ===== */
function getSpreadsheet_() {
  const bound = SpreadsheetApp.getActiveSpreadsheet();
  if (bound) return bound;
  const props = PropertiesService.getScriptProperties();
  const id = SPREADSHEET_ID || props.getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  const ss = SpreadsheetApp.create('BKF Maintenance - ใบแจ้งซ่อม');
  props.setProperty('SPREADSHEET_ID', ss.getId());
  return ss;
}

// cls = 'A' หรือ 'B' (ค่าอื่นถือเป็น B)
function getSheet_(cls, ss) {
  ss = ss || getSpreadsheet_();
  const name = SHEET_NAMES[cls === 'A' ? 'A' : 'B'];
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    ensureHeaders_(sheet);
  }
  return sheet;
}

function ensureHeaders_(sheet) {
  if (sheet.getMaxColumns() < ALL_HEADERS.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), ALL_HEADERS.length - sheet.getMaxColumns());
  sheet.getRange(1, 1, 1, ALL_HEADERS.length).setValues([ALL_HEADERS]).setFontWeight('bold');
  sheet.setFrozenRows(1);
}

/* ===== เวลาไทย + รวมเวลาซ่อม (คอลัมน์ท้ายตาราง) ===== */
const SHEET_TIME_FIELDS = DATE_FIELDS.concat(['archivedAt']);

function thaiStamp_(iso) {
  if (!iso) return '';
  const ms = new Date(iso).getTime();
  if (isNaN(ms)) return '';
  return Utilities.formatDate(new Date(ms), 'Asia/Bangkok', 'dd/MM/') +
    (new Date(ms + 7 * 3600000).getUTCFullYear() + 543) +
    Utilities.formatDate(new Date(ms), 'Asia/Bangkok', ' HH:mm:ss');
}
function fromThai_(v) {
  const m = String(v).match(/^(\d{1,2})\/(\d{1,2})\/(\d{4}) (\d{1,2}):(\d{2})(?::(\d{2}))?$/);
  if (!m) return v;   // ข้อมูลเก่าที่ยังเป็น UTC ใช้ได้ตามเดิม
  return new Date(Date.UTC(m[3] - 543, m[2] - 1, m[1], m[4] - 7, m[5], m[6] || 0)).toISOString();
}
function sheetValues_(obj) {
  return HEADERS.map(function (k) {
    const v = obj[k] == null ? '' : obj[k];
    return SHEET_TIME_FIELDS.indexOf(k) >= 0 ? (thaiStamp_(v) || v) : v;
  });
}
function repairMinutes_(t) {   // นับจากเริ่มซ่อม (ถ้าไม่มีใช้เวลารับงาน) ถึงซ่อมเสร็จ
  if (!t.completedAt) return '';
  const s = new Date(t.startedAt || t.acceptedAt).getTime(), e = new Date(t.completedAt).getTime();
  return (isNaN(s) || isNaN(e) || e < s) ? '' : Math.round((e - s) / 60000);
}
function durText_(m) {
  if (m === '' || m == null) return '';
  return m < 60 ? m + ' นาที' : Math.floor(m / 60) + ' ชม.' + (m % 60 ? ' ' + (m % 60) + ' นาที' : '');
}
function derivedCols_(t) { return [durText_(repairMinutes_(t))]; }

function refreshDerived_(sheet) {   // เติมคอลัมน์เวลาไทย/รวมเวลาซ่อมให้ใบงานเก่าทั้งชีต
  const last = sheet.getLastRow();
  if (last < 2) return;
  const rows = sheet.getRange(2, 1, last - 1, HEADERS.length).getValues()
    .map(function (r) { return derivedCols_(rowToObj_(r)); });
  const rg = sheet.getRange(2, HEADERS.length + 1, rows.length, DERIVED_HEADERS.length);
  rg.setNumberFormat('@');
  rg.setValues(rows);
}

function writeRow_(sheet, row, obj) {
  if (sheet.getMaxColumns() < ALL_HEADERS.length) sheet.insertColumnsAfter(sheet.getMaxColumns(), ALL_HEADERS.length - sheet.getMaxColumns());
  const range = sheet.getRange(row, 1, 1, ALL_HEADERS.length);
  range.setNumberFormat('@');
  range.setValues([sheetValues_(obj).concat(derivedCols_(obj))]);
  bumpVer_();   // บอกแอปทุกเครื่องว่ามีข้อมูลเปลี่ยน
}

function rowToObj_(row) {
  const o = {};
  HEADERS.forEach(function (k, i) {
    let v = row[i];
    if (v instanceof Date) v = v.toISOString();
    if (SHEET_TIME_FIELDS.indexOf(k) >= 0) v = fromThai_(v);
    o[k] = v == null ? '' : String(v);
  });
  return o;
}

function idNo_(id) {
  const m = String(id).match(/(\d+)$/);
  return m ? Number(m[1]) : 0;
}

// อ่านทั้ง 2 ชีตรวมกัน เรียงเลขใบงานใหม่ -> เก่า และใส่ machineClass ตามชีตที่เก็บอยู่
function readAllTickets_(includeArchived) {
  const ss = getSpreadsheet_();
  const out = [];
  ['A', 'B'].forEach(function (cls) {
    const sheets = [getSheet_(cls, ss)];
    if (includeArchived) sheets.push(getArchive_(cls, ss));
    sheets.forEach(function (sheet) {
    const last = sheet.getLastRow();
    if (last < 2) return;
    sheet.getRange(2, 1, last - 1, HEADERS.length).getValues().forEach(function (r) {
      const o = rowToObj_(r);
      if (!o.id || (o.archivedAt && !includeArchived)) return;   // ใบงานที่ซ่อนจากแอปแล้วจะไม่ถูกส่งไป
      o.machineClass = cls;
      out.push(o);
    });
    });
  });
  out.sort(function (a, b) {
    const d = idNo_(b.id) - idNo_(a.id);
    if (d) return d;
    return a.createdAt < b.createdAt ? 1 : (a.createdAt > b.createdAt ? -1 : 0);
  });
  return out;
}

function findRow_(sheet, id) {
  const last = sheet.getLastRow();
  if (last < 2) return 0;
  const ids = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

// หาใบงานในทั้ง 2 ชีต -> { cls, sheet, row, ss } หรือ null
function locate_(id) {
  const ss = getSpreadsheet_();
  const classes = ['A', 'B'];
  for (let i = 0; i < classes.length; i++) {
    const sheet = getSheet_(classes[i], ss);
    const row = findRow_(sheet, id);
    if (row) return { cls: classes[i], sheet: sheet, row: row, ss: ss };
  }
  return null;
}

/* ===== เลขใบงาน (รันต่อเนื่องร่วมกันทั้ง A และ B) ===== */
function maxIdNo_() {
  let n = 0;
  readAllTickets_(true).forEach(function (t) { n = Math.max(n, idNo_(t.id)); });
  return n;
}

function nextId_() {
  const props = PropertiesService.getScriptProperties();
  let n = Number(props.getProperty('LAST_NO')) || 0;
  if (!n) n = maxIdNo_();
  n += 1;
  props.setProperty('LAST_NO', String(n));
  return TICKET_PREFIX + '-' + String(n).padStart(ID_DIGITS, '0');
}

/* ===== รูปภาพ ===== */
function getPhotoFolder_() {
  const props = PropertiesService.getScriptProperties();
  const saved = props.getProperty('PHOTO_FOLDER_ID');
  if (saved) { try { return DriveApp.getFolderById(saved); } catch (e) {} }
  const folder = DriveApp.createFolder(PHOTO_FOLDER);
  props.setProperty('PHOTO_FOLDER_ID', folder.getId());
  return folder;
}

// คืน { url, file } (ถ้าไม่มีรูปหรือบันทึกไม่สำเร็จ คืน url ว่าง) เรียกนอกล็อกเสมอ
function savePhoto_(dataUrl, name) {
  const none = { url: '', file: null };
  if (!dataUrl) return none;
  try {
    const m = String(dataUrl).match(/^data:(image\/[a-zA-Z0-9.+-]+);base64,(.+)$/);
    if (!m) return none;
    const blob = Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name + '.jpg');
    const file = getPhotoFolder_().createFile(blob);
    file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    return { url: 'https://drive.google.com/thumbnail?id=' + file.getId() + '&sz=w1000', file: file };
  } catch (err) { Logger.log('savePhoto error: ' + err); return none; }
}
function trashFile_(file) {
  if (!file) return;
  try { file.setTrashed(true); } catch (e) {}
}

/* ===== Utils ===== */
function clean_(v) { return String(v == null ? '' : v).trim().slice(0, MAX_TEXT); }
function normalizeDate_(v, fallback) {
  if (v === '' || v == null) return '';
  const d = new Date(v);
  return isNaN(d) ? (fallback || '') : d.toISOString();
}

/* ===== ติดตั้ง / ย้ายข้อมูลเก่า ===== */
// รันครั้งเดียวจาก Apps Script Editor หลังวางโค้ดใหม่
function setup() {
  assertOwner_();
  const ss = getSpreadsheet_();
  ['A', 'B'].forEach(function (cls) { ensureHeaders_(getSheet_(cls, ss)); });
  getPhotoFolder_();
  ['A', 'B'].forEach(function (cls) { refreshDerived_(getSheet_(cls, ss)); });
  rebuildSummary_();
  bumpVer_();
}

// ซ่อนใบงานที่ซ่อมเสร็จแล้วออกจากแอป (ข้อมูลในชีตอยู่ครบ แค่ใส่เวลาในคอลัมน์ archivedAt)
// หน้าสถิติของช่างยังดึงข้อมูลที่ซ่อนไปแล้วมานับรวมให้ครบ
function archiveDoneTickets(e) {
  // รันได้จาก trigger ของโปรเจกต์ หรือเจ้าของระบบเท่านั้น
  const fromTrigger = e && ScriptApp.getProjectTriggers().some(function (t) { return t.getUniqueId() === e.triggerUid; });
  if (!fromTrigger) assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(LOCK_WAIT_MS);
  try {
    const ss = getSpreadsheet_(), now = new Date().toISOString();
    ['A', 'B'].forEach(function (cls) {
      const sh = getSheet_(cls, ss), dest = getArchive_(cls, ss);
      for (let row = sh.getLastRow(); row >= 2; row--) {
        const o = rowToObj_(sh.getRange(row, 1, 1, HEADERS.length).getValues()[0]);
        if (!o.id || (!o.archivedAt && ARCHIVE_STATUSES.indexOf(o.status) < 0)) continue;
        o.archivedAt = o.archivedAt || now;
        writeRow_(dest, dest.getLastRow() + 1, o);
        SpreadsheetApp.flush();
        sh.deleteRow(row);
      }
    });
    rebuildSummary_();
    bumpVer_();
  } finally {
    lock.releaseLock();
  }
}

function getArchive_(cls, ss) {
  const name = SHEET_NAMES[cls] + '_Archive';
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); ensureHeaders_(sh); }
  return sh;
}

// รันครั้งเดียว: ตั้งให้ซ่อนใบงานที่ซ่อมเสร็จอัตโนมัติ วันที่ 1 ของทุกเดือน ประมาณตี 1 (เวลาไทย)
function setupMonthlyArchive() {
  assertOwner_();
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'archiveDoneTickets') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('archiveDoneTickets').timeBased().onMonthDay(2).atHour(1).inTimezone('Asia/Bangkok').create();
  Logger.log('ตั้งเวลาซ่อนใบงานรายเดือนเรียบร้อย');
}

// ตารางสรุปรวมเวลาซ่อม แยกเดือน (ตามวันที่ซ่อมเสร็จ) และประเภทเครื่องจักร A/B
function rebuildSummary_() {
  const ss = getSpreadsheet_(), agg = {};
  readAllTickets_(true).forEach(function (t) {
    const m = repairMinutes_(t);
    if (t.status !== 'done' || m === '') return;
    const th = new Date(new Date(t.completedAt).getTime() + 7 * 3600000);
    const key = th.getUTCFullYear() + '-' + ('0' + (th.getUTCMonth() + 1)).slice(-2) + '|' + t.machineClass;
    const a = agg[key] || (agg[key] = { n: 0, min: 0 });
    a.n++; a.min += m;
  });
  const rows = Object.keys(agg).sort().reverse().map(function (k) {
    const p = k.split('|'), a = agg[k];
    return [p[0].slice(5) + '/' + (Number(p[0].slice(0, 4)) + 543), 'เครื่องจักร ' + p[1], String(a.n), String(a.min),
      durText_(a.min), durText_(Math.round(a.min / a.n))];
  });
  const head = ['เดือน/ปี พ.ศ. (ตามวันซ่อมเสร็จ)', 'ประเภทเครื่องจักร', 'จำนวนใบงานที่ซ่อมเสร็จ', 'รวมเวลาซ่อม (นาที)', 'รวมเวลาซ่อม', 'เฉลี่ยต่อใบ'];
  const sh = ss.getSheetByName(SUMMARY_SHEET) || ss.insertSheet(SUMMARY_SHEET);
  sh.clear();
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (rows.length) {
    const rg = sh.getRange(2, 1, rows.length, head.length);
    rg.setNumberFormat('@');
    rg.setValues(rows);
  }
  sh.setFrozenRows(1);
}

function assertOwner_() {
  const a = Session.getActiveUser().getEmail();
  if (!a || a !== Session.getEffectiveUser().getEmail()) throw new Error('เฉพาะเจ้าของระบบ');
}
/* ===== รายชื่อจาก Google Sheet ===== */
function setupLists() {
  assertOwner_();
  const ss = getSpreadsheet_();
  function make(name, rows) {
    if (ss.getSheetByName(name)) return;   // มีแล้วไม่เขียนทับ
    const sh = ss.insertSheet(name);
    sh.getRange(1, 1, rows.length, rows[0].length).setNumberFormat('@').setValues(rows);
    sh.getRange(1, 1, 1, rows[0].length).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  const rep = 'บัณฑิต,เฉลิมศักดิ์,นันทินี,มานพ,ฉัตรชัย,สนม,ภูวดล,สำเริง,สมบูรณ์,ปัญญา,ธนาศรี,สุขฤทัย,ปิ่นแก้ว,ธวัชชัย,ฉัทนา,สมศักดิ์,เทวินทร์,สุวัฒน์,พารา,ศักดิ์สิน,ไพรลริน,สาวิตรี,รจนา,จินตนาภรณ์,โสภา,นัยนา,จิตตราวดี,ทรงศักดิ์,สุพัตรา,รัชนี,จันทร์ทา,ดารุณี,จิฑาภรณ์,พิชัย,นเรศ,อิทธิพล,บุษบา,นิตยา,เทวา,อานัติ,เก๋,ณัฐพงษ์,พงษ์วิทย์,มนัส,วีระดา,ศักดินา'.split(',');
  const tech = 'บัณฑิต,มานพ,ฉัตรชัย,ศักดินา,ณัฐพงษ์,พงษ์วิทย์,วีระดา,มนัส'.split(',');
  make('รายชื่อ', [['ผู้แจ้งซ่อม', 'ช่าง']].concat(rep.map(function (n, i) {
    return ['คุณ' + n, tech[i] ? 'คุณ' + tech[i] : ''];
  })));
  const depts = [
    'แผนกตียาง TM:ปั้มน้ำCooling,ลิฟ,Tworollmill,เครื่องBathoff,สายพานลากยาง,เครื่องยกยาง,เครื่องตัดยาง,BM3,เครื่องKneader 35L,เครื่องKneader 55L,XJ200,ลากยางก๋วยเตี๋ยว,SPM75,XK-450A,บัคเกตกระเช้าส่งยาง',
    'แผนกออกท่อยางใน TEU:RCM',
    'แผนกออกยางแผ่นมอเตอร์ไซค์:Berstorff,สายพานรางน้ำ,แอร์ชิลเลอร์,ตู้น้ำร้อน,เครื่องตัดยางแผ่น',
    'แผนกออกยางแผ่นจักรยาน:HV90,เครื่องม้วนยาง,เครื่องตัดยางแผ่น,สายพานรางน้ำ,ตู้น้ำร้อน',
    'แผนกเคลือบผ้าใบ/ในล่อน TEN:Calender,ตัดไนล่อน,XJD120',
    'แผนกขึ้นโครงมอเตอร์ไซค์:SK,SC,SN,TF',
    'แผนกขึ้นโครงจักรยาน:FT,TB,STB',
    'แผนกอบยางนอก:BOM S,BOM A,PCI,พ้นน้ำยา TI,พ้นน้ำยา BI,กลิ้งตะปู',
    'แผนกอบยางใน:A/E,A/W,B/E,C/E,C/W,D/W',
    'แผนกตัดต่อยางใน:SM',
    'แผนกออกลวด:BW,เครื่องวัดลวด,ตู้น้ำร้อน',
    'แผนกแพคกิ้งยางนอก:มัดยาง,พันยาง',
    'แผนกแพคกิ้งยางใน:เครื่องชิลถุง,เครื่องขันศร,จักรเย็บกระสอบ',
    'ห้องแล็ป Lab:MV3000,MDR3000,Tenso,Drumtest TI,Drumtest BI,ประกอบยาง,เครื่องตียาง6,Punchger,เครื่องชั่ง,เครื่องทดสอบความกลมของยาง,Universal Testing,เครื่องอบโอริง',
    'QC:', 'คลังสินค้าและวัตถุดิบ:',
    'ห้องพลังงาน เตา:' + POWER_A.join(',')
  ];
  const rows = [['แผนก', 'เครื่องจักรย่อย', 'ประเภท (A/B)']];
  depts.forEach(function (line) {
    const p = line.split(':'), rule = CLASS_A_N[norm_(p[0])] || [];
    p[1].split(',').forEach(function (s) {
      rows.push([p[0], s, rule.indexOf(norm_(s)) >= 0 ? 'A' : 'B']);
    });
  });
  make('เครื่องจักร', rows);
  CacheService.getScriptCache().remove('LISTS');
}

function getLists_() {
  const cache = CacheService.getScriptCache(), hit = cache.get('LISTS');
  if (hit) return JSON.parse(hit);
  const ss = getSpreadsheet_();
  const p = ss.getSheetByName('รายชื่อ'), m = ss.getSheetByName('เครื่องจักร');
  if (!p || !m) return null;
  const people = p.getDataRange().getDisplayValues().slice(1);
  function col(i) { return people.map(function (r) { return r[i].trim(); }).filter(String); }
  const map = {};
  m.getDataRange().getDisplayValues().slice(1).forEach(function (r) {
    const main = r[0].trim(), sub = r[1].trim();
    if (!main) return;
    const d = map[main] || (map[main] = { main: main, subs: [], a: [] });
    if (sub) d.subs.push(sub);
    if (r[2].trim().toUpperCase() === 'A') d.a.push(sub);
  });
  const lists = { reporters: col(0), technicians: col(1), departments: Object.keys(map).map(function (k) { return map[k]; }) };
  cache.put('LISTS', JSON.stringify(lists), 60);
  return lists;
}

// สองฟังก์ชันนี้ใช้แทนของเดิมโดยอัตโนมัติ
function machineClassOf_(mainDept, subDept) {
  const lists = getLists_();
  const d = lists && lists.departments.filter(function (x) { return norm_(x.main) === norm_(mainDept); })[0];
  const rule = d ? d.a.map(norm_) : (CLASS_A_N[norm_(mainDept)] || []);
  return rule.indexOf(norm_(subDept)) >= 0 ? 'A' : 'B';
}
function getBoard() {
  const ver = getVersion();
  return { success: true, tickets: readAllTickets_(), announcement: getAnnouncement_(), phone: getPhone_(), ver: ver, lists: getLists_() };
}
