/**
 * ระบบแบบคำร้องขอย้าย (ข้าราชการครู) – กรอกแล้วพิมพ์ได้
 * - รัน setup ครั้งแรก: สร้างโฟลเดอร์ + Google Sheet ฐานข้อมูลใน Drive
 * - อัปโหลด index.html เข้าโฟลเดอร์นั้น แล้ว Deploy เป็น Web app
 * - แก้หน้าเว็บ: เปลี่ยนไฟล์ index.html ในโฟลเดอร์ ไม่ต้อง Deploy ใหม่
 */

const APP_NAME = 'ระบบแบบคำร้องขอย้าย';          // ชื่อระบบ ใช้ตั้งชื่อโฟลเดอร์และฐานข้อมูล
const INDEX_FILE = 'index.html';

// ชีตและหัวคอลัมน์ของฐานข้อมูล (คอลัมน์ id, createdAt, updatedAt เติมให้อัตโนมัติ)
// requests: 1 แถว = คำร้อง 1 ฉบับ (ข้อมูลทั้งฟอร์มเก็บเป็น JSON ในคอลัมน์ data)
const SCHEMA = {
  requests: ['name', 'idcard', 'school', 'fileDate', 'data']
};

/* ========== ติดตั้งครั้งแรก ========== */
function setup() {
  const props = PropertiesService.getScriptProperties();
  let folder = tryFolder_(props.getProperty('FOLDER_ID'));
  if (!folder) {
    folder = DriveApp.createFolder(APP_NAME);
    props.setProperty('FOLDER_ID', folder.getId());
  }
  let ss = trySheet_(props.getProperty('DB_ID'));
  if (!ss) {
    ss = SpreadsheetApp.create(APP_NAME + ' - ฐานข้อมูล');
    DriveApp.getFileById(ss.getId()).moveTo(folder);
    props.setProperty('DB_ID', ss.getId());
  }
  ensureSheets_(ss);
  Logger.log('โฟลเดอร์: ' + folder.getUrl());
  Logger.log('ฐานข้อมูล: ' + ss.getUrl());
  Logger.log('ขั้นต่อไป: อัปโหลดไฟล์ ' + INDEX_FILE + ' เข้าโฟลเดอร์นี้ แล้ว Deploy เป็น Web app');
  return { folderUrl: folder.getUrl(), dbUrl: ss.getUrl() };
}

function ensureSheets_(ss) {
  Object.keys(SCHEMA).forEach(function (name) {
    let sh = ss.getSheetByName(name);
    const head = ['id'].concat(SCHEMA[name], ['createdAt', 'updatedAt']);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
    // เก็บทุกช่องเป็นข้อความ กัน Sheets แปลงเลขบัตร/วันที่/เบอร์โทรเอง
    sh.getRange(1, 1, sh.getMaxRows(), head.length).setNumberFormat('@');
  });
  ['Sheet1', 'แผ่นงาน1'].forEach(function (n) {
    const s = ss.getSheetByName(n);
    if (s && ss.getSheets().length > 1 && s.getLastRow() === 0) ss.deleteSheet(s);
  });
}

function tryFolder_(id) { try { return id ? DriveApp.getFolderById(id) : null; } catch (e) { return null; } }
function trySheet_(id)  { try { return id ? SpreadsheetApp.openById(id) : null; } catch (e) { return null; } }

function getFolder_() {
  const f = tryFolder_(PropertiesService.getScriptProperties().getProperty('FOLDER_ID'));
  if (!f) throw new Error('ยังไม่ได้ติดตั้งระบบ กรุณารันฟังก์ชัน setup ก่อน');
  return f;
}
function getDb_() {
  const s = trySheet_(PropertiesService.getScriptProperties().getProperty('DB_ID'));
  if (!s) throw new Error('ไม่พบฐานข้อมูล กรุณารันฟังก์ชัน setup อีกครั้ง');
  return s;
}

/* ========== แสดงหน้าเว็บจากโฟลเดอร์ ========== */
function doGet(e) {
  let page = (e && e.parameter && e.parameter.page) || 'index';
  page = String(page).replace(/[^A-Za-z0-9_\-]/g, '') || 'index';
  let folder;
  try { folder = getFolder_(); } catch (err) { return notice_(err.message); }

  const html = readHtml_(folder, page + '.html');
  if (html === null) {
    return notice_('ไม่พบไฟล์ ' + page + '.html ในโฟลเดอร์ "' + folder.getName() +
      '"<br>กรุณาอัปโหลดไฟล์เข้าโฟลเดอร์: <a href="' + folder.getUrl() + '" target="_blank">เปิดโฟลเดอร์</a>');
  }
  const out = /<\?[=!]?/.test(html)
    ? HtmlService.createTemplate(html).evaluate()
    : HtmlService.createHtmlOutput(html);
  return out.setTitle(APP_NAME)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// อ่านไฟล์ HTML (ถ้ามีหลายไฟล์ชื่อซ้ำ ใช้ไฟล์ที่แก้ล่าสุด)
function readHtml_(folder, name) {
  const it = folder.getFilesByName(name);
  let latest = null;
  while (it.hasNext()) {
    const f = it.next();
    if (!latest || f.getLastUpdated() > latest.getLastUpdated()) latest = f;
  }
  return latest ? latest.getBlob().getDataAsString('UTF-8') : null;
}

// ใช้ใน HTML แบบ template: <?!= include('style.html') ?>
function include(name) {
  const h = readHtml_(getFolder_(), name);
  return h === null ? '' : h;
}

function notice_(msg) {
  return HtmlService.createHtmlOutput(
    '<div style="font-family:sans-serif;max-width:560px;margin:60px auto;padding:24px;border:1px solid #ddd;border-radius:12px;line-height:1.7">' +
    '<h3>' + APP_NAME + '</h3><p>' + msg + '</p></div>').setTitle(APP_NAME);
}

/* ========== API ฐานข้อมูล (เรียกจากหน้าเว็บด้วย google.script.run) ========== */
function sheet_(name) {
  if (!SCHEMA[name]) throw new Error('ไม่มีชีตชื่อ ' + name);
  return getDb_().getSheetByName(name);
}
function head_(sh) { return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0]; }
function clean_(v) { return v instanceof Date ? v.toISOString() : v; }

function apiList(name) {
  const sh = sheet_(name);
  const n = sh.getLastRow();
  if (n < 2) return [];
  const head = head_(sh);
  return sh.getRange(2, 1, n - 1, head.length).getValues().map(function (r) {
    const o = {}; head.forEach(function (h, i) { o[h] = clean_(r[i]); }); return o;
  });
}

// ข้อความในเซลล์ Google Sheets ยาวได้ไม่เกิน 50,000 ตัวอักษร
function checkSize_(obj) {
  Object.keys(obj).forEach(function (k) {
    if (String(obj[k] == null ? '' : obj[k]).length > 49000) throw new Error('ข้อมูลยาวเกินที่ Google Sheets เก็บได้ (ช่อง ' + k + ')');
  });
}

function apiAdd(name, obj) {
  checkSize_(obj);
  return withLock_(function () {
    const sh = sheet_(name), head = head_(sh), now = new Date().toISOString();
    const rec = Object.assign({}, obj, { id: Utilities.getUuid(), createdAt: now, updatedAt: now });
    sh.getRange(sh.getLastRow() + 1, 1, 1, head.length).setNumberFormat('@')
      .setValues([head.map(function (h) { return rec[h] !== undefined ? String(rec[h]) : ''; })]);
    return rec;
  });
}

function apiUpdate(name, id, obj) {
  checkSize_(obj);
  return withLock_(function () {
    const sh = sheet_(name), head = head_(sh), row = findRow_(sh, id);
    if (!row) throw new Error('ไม่พบรายการ');
    const cur = sh.getRange(row, 1, 1, head.length).getValues()[0];
    const rec = {}; head.forEach(function (h, i) { rec[h] = cur[i]; });
    Object.keys(obj).forEach(function (k) { if (k !== 'id' && k !== 'createdAt' && head.indexOf(k) >= 0) rec[k] = obj[k]; });
    rec.updatedAt = new Date().toISOString();
    sh.getRange(row, 1, 1, head.length).setValues([head.map(function (h) { return rec[h]; })]);
    return rec;
  });
}

function apiDelete(name, id) {
  return withLock_(function () {
    const sh = sheet_(name), row = findRow_(sh, id);
    if (!row) return false;
    sh.deleteRow(row); return true;
  });
}

function findRow_(sh, id) {
  const n = sh.getLastRow(); if (n < 2) return 0;
  const ids = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return i + 2;
  return 0;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

// ---------- ส่งออก PDF ----------
// หน้าเว็บสร้างไฟล์ PDF เอง แล้วส่งมาเป็น base64 เพื่อเก็บในโฟลเดอร์ย่อย "PDF" ของระบบ
// (เว็บแอปของ Google มักไม่ยอมให้ดาวน์โหลดไฟล์จากในกรอบหน้าเว็บโดยตรง)
function apiSavePdf(name, b64) {
  if (!b64 || typeof b64 !== 'string') throw new Error('ไม่มีข้อมูลไฟล์ PDF');
  const safe = String(name || 'เอกสาร.pdf').replace(/[\\\/:*?"<>|]/g, '').slice(0, 150) || 'เอกสาร.pdf';
  const folder = getFolder_();
  const it = folder.getFoldersByName('PDF');
  const sub = it.hasNext() ? it.next() : folder.createFolder('PDF');
  const bytes = Utilities.base64Decode(b64);
  const head = Utilities.newBlob(bytes.slice(0, 5)).getDataAsString();
  if (head !== '%PDF-') throw new Error('ไฟล์ที่ส่งมาไม่ใช่ PDF');
  const stamp = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HHmm');
  const file = sub.createFile(Utilities.newBlob(bytes, 'application/pdf', safe.replace(/\.pdf$/i, '') + ' ' + stamp + '.pdf'));
  return { name: file.getName(), url: file.getUrl() };
}
