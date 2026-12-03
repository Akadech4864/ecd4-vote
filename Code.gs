/**
 * ระบบโหวตหัวหน้างานสอบสวน กก.4 บก.ปอศ. — Google Apps Script Backend
 *
 * ฐานข้อมูล: Google Sheets (SPREADSHEET_ID ด้านล่าง) — ชีตทั้งหมดสร้างอัตโนมัติ
 *   - Votes  : บันทึกการลงคะแนน
 *   - Config : votingClosed / allowSelfVote / showScores / adminPin / viewPassword / candidatePhotos
 *   - Voters : รายชื่อผู้มีสิทธิ์ลงคะแนน — แก้ไขในชีตได้ทันที (เพิ่มแถว / ลบแถว / ตั้ง Active = FALSE)
 *
 * API (POST body เป็น JSON แบบ text/plain หรือ GET ?action=status)
 *   สาธารณะ : { action: 'status' }
 *             { action: 'vote', voterName, voterType, candidateId }
 *   ดูคะแนน  : { action: 'scores', pw, op?: 'setShowScores', show? }      ← รหัสผ่าน = Config.viewPassword
 *   หลังบ้าน : { action: 'admin', pin, op: 'login' | 'data' | 'setConfig' | 'changePin' | 'clearVotes', ... }
 *
 * ข้อมูล "ใครโหวตใคร" ส่งออกเฉพาะ action 'scores' / 'admin' ที่รหัสถูกต้องเท่านั้น
 * หน้าสาธารณะได้ผลเมื่อปิดโหวตแล้ว: อันดับ (และตัวเลขคะแนนเฉพาะเมื่อ showScores = true)
 */

// ไฟล์ Google Sheets ที่ใช้เก็บข้อมูล (เว้นว่าง = ใช้ชีตที่ผูกกับสคริปต์ หรือสร้างไฟล์ใหม่ให้อัตโนมัติ)
var SPREADSHEET_ID = '1Z4WvrO5axxksX4q155unpsNg0TG_BYiMhly1FlT5c9o';

var SHEET_VOTES = 'Votes';
var SHEET_CONFIG = 'Config';
var SHEET_VOTERS = 'Voters';
var SHEET_LOG = 'Log';          // บันทึกการแก้ไข/ลบ/รีเซ็ตคะแนน
var VOTE_HEADERS = ['Timestamp', 'VoterName', 'VoterKey', 'VoterType', 'CandidateId', 'CandidateName'];
var VOTER_HEADERS = ['Group', 'Name', 'Active', 'Note'];
var DEFAULT_VIEW_PASSWORD = 'Arthur4864';
var DEFAULT_CONFIG = [
  ['votingClosed', 'false', 'true = ปิดโหวตและแสดงหน้าประกาศผล'],
  ['allowSelfVote', 'false', 'true = อนุญาตให้ผู้สมัครโหวตตนเอง'],
  ['showScores', 'false', 'true = หน้าประกาศผลแสดงตัวเลขคะแนน / false = แสดงเฉพาะอันดับ'],
  ['adminPin', '4444', 'รหัส PIN หลังบ้าน (ตัวเลข 4–8 หลัก)'],
  ['viewPassword', DEFAULT_VIEW_PASSWORD, 'รหัสผ่านปุ่ม "ดูคะแนน" (แก้ในช่องนี้ได้โดยตรง)'],
  ['candidatePhotos', '{}', 'JSON: รหัสผู้สมัคร → ลิงก์/ID รูปบน Google Drive']
];
var PIN_MAX_FAILS = 8;          // ใส่รหัสผิดเกินจำนวนนี้ → ล็อก
var PIN_LOCK_SECONDS = 300;     // ระยะเวลาล็อก (วินาที)

// ต้องตรงกับ CANDIDATES ใน index.html (id และชื่อ)
var CANDIDATES = [
  { id: 'c01', no: 1,  name: 'พ.ต.ท. เริงชัย ชุดพิมาย' },
  { id: 'c03', no: 3,  name: 'พ.ต.ท. อดิศักดิ์ เหล่าดี' },
  { id: 'c04', no: 4,  name: 'พ.ต.ท. ณรงค์ศักดิ์ ธงอาญาสิทธิ์' },
  { id: 'c05', no: 5,  name: 'พ.ต.ท.หญิง อัมพร จันทะวงศ์' },
  { id: 'c06', no: 6,  name: 'พ.ต.ท. ถิรภัทร ภัททิยธนสาร' },
  { id: 'c07', no: 7,  name: 'พ.ต.ท. อัคเดช ลัดดาวัลย์' },
  { id: 'c08', no: 8,  name: 'พ.ต.ท. ชาญชล พรหมชนะ' },
  { id: 'c09', no: 9,  name: 'พ.ต.ท.หญิง ปวรี เขื่อนเพ็ชร' },
  { id: 'c10', no: 10, name: 'พ.ต.ท. นภัส หลักคำ' }
];

// รายชื่อผู้มีสิทธิ์เริ่มต้น (ใช้เมื่อสร้างชีต Voters ครั้งแรกเท่านั้น)
// อ้างอิงคำสั่ง บช.ก. ที่ 310–313/2569 ลง 30 พ.ย. 2569 — คัดเฉพาะตำแหน่งที่มีคำว่า "สอบสวน" ใน กก.4 บก.ปอศ.
var VOTER_GROUP_TITLES = [
  'รอง ผกก.(สอบสวน) กก.4 บก.ปอศ.',
  'สว.(สอบสวน) กก.4 บก.ปอศ.',
  'รอง สว.(สอบสวน) กก.4 บก.ปอศ.'
];
var VOTER_SEED = [
  [0, 'พ.ต.ท. เริงชัย ชุดพิมาย'], [0, 'พ.ต.ท. อดิศักดิ์ เหล่าดี'], [0, 'พ.ต.ท. ณรงค์ศักดิ์ ธงอาญาสิทธิ์'],
  [0, 'พ.ต.ท.หญิง อัมพร จันทะวงศ์'], [0, 'พ.ต.ท. ถิรภัทร ภัททิยธนสาร'], [0, 'พ.ต.ท. อัคเดช ลัดดาวัลย์'],
  [0, 'พ.ต.ท. ชาญชล พรหมชนะ'], [0, 'พ.ต.ท.หญิง ปวรี เขื่อนเพ็ชร'], [0, 'พ.ต.ท. นภัส หลักคำ'],
  [0, 'พ.ต.ท. ธนาเศรษฐ์ อภิวัชร์ชัยยังกูร'],
  [1, 'พ.ต.ท. ธนาธิป วังคีรี'], [1, 'ว่าที่ พ.ต.ท.หญิง ณิชากร อุดมทรัพย์'], [1, 'พ.ต.ท. อภิชัย ไชยสุภาพ'],
  [1, 'พ.ต.ต. เจษฎา เหมโก'], [1, 'ว่าที่ พ.ต.ต. สายชล จำนงค์พันธ์'], [1, 'ร.ต.อ. วิวัฒน์ชัย เกษีสังข์'],
  [1, 'ร.ต.อ. สถาพร โสตถิยิ้ม'], [1, 'ว่าที่ พ.ต.ต.หญิง ชนากานต์ นิรัมย์'], [1, 'ว่าที่ พ.ต.ต.หญิง พรรษาวดี คล้อยระยับ'],
  [1, 'ว่าที่ พ.ต.ต. ภัคนิจ ถนอมจิตร'],
  [2, 'ร.ต.อ. ศิริชัย ทองแสง'], [2, 'ร.ต.อ. ทญาภพป ไชยคำ'], [2, 'ร.ต.อ. หลักทรัพย์ ศรีประเสริฐ'],
  [2, 'ร.ต.อ. ธนารักษ์ เข็มกำเนิด'], [2, 'ร.ต.อ. วีระยุทธ์ เพ็งเลิศ'], [2, 'ร.ต.ท. ธนาธรณ์ พรพยุหเกียรติ'],
  [2, 'ร.ต.ท. ภาสกร ชัยอนันต์ตระกูล'], [2, 'ร.ต.ท. เจตน์สฤษฎิ์ เหลี่ยมแก้ว'], [2, 'ร.ต.ท. ฉัตรชัย เดชห่วง']
];

/* ============================== Entry points ============================== */

/** รันครั้งแรกจากเมนู Run เพื่ออนุญาตสิทธิ์และสร้างชีต */
function setup() {
  var ss = getSpreadsheet_();
  ensureSheets_(ss);
  Logger.log('พร้อมใช้งาน: ' + ss.getUrl());
  return ss.getUrl();
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  // GET รองรับเฉพาะข้อมูลสาธารณะ (ไม่รับรหัสผ่านผ่าน URL)
  if (!p.action || p.action === 'status') return respond_(route_({ action: 'status' }));
  return respond_({ ok: false, code: 'BAD_METHOD', error: 'กรุณาใช้ POST' });
}

function doPost(e) {
  var body;
  try {
    body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return respond_({ ok: false, code: 'BAD_REQUEST', error: 'รูปแบบคำขอไม่ถูกต้อง' });
  }
  return respond_(route_(body || {}));
}

function route_(req) {
  try {
    switch (req.action) {
      case 'status': return publicStatus_();
      case 'vote':   return castVote_(req);
      case 'scores': return scoresOp_(req);
      case 'admin':  return adminOp_(req);
      default:       return { ok: false, code: 'BAD_ACTION', error: 'ไม่รู้จักคำสั่ง' };
    }
  } catch (err) {
    return { ok: false, code: 'SERVER_ERROR', error: 'เกิดข้อผิดพลาดที่เซิร์ฟเวอร์: ' + (err && err.message ? err.message : err) };
  }
}

function respond_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ============================== Name normalize ============================== */
// ต้องตรงกับ index.html ทุกตัวอักษร

function collapseName_(s) {
  return String(s == null ? '' : s).replace(/[​-‍﻿]/g, '').replace(/\s+/g, ' ').trim();
}
function normalizeName_(s) { return collapseName_(s).toLowerCase(); }
function stripRank_(s) {
  var out = s.replace(/^(ว่าที่\s*)?(?:[ก-ฮ]{1,3}\.\s*)+(?:หญิง)?\s*/, '');
  return out || s;
}
/** คีย์ตรวจโหวตซ้ำ: trim + collapse spaces + lowercase + ตัดยศ + ตัดช่องว่าง */
function voterKey_(s) { return stripRank_(normalizeName_(s)).replace(/\s+/g, ''); }

/** กันสูตร (formula injection) เมื่อเขียนลงชีต */
function safeCell_(s) {
  s = String(s == null ? '' : s);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

/* ============================== Spreadsheet ============================== */

function getSpreadsheet_() {
  if (SPREADSHEET_ID) return SpreadsheetApp.openById(SPREADSHEET_ID);
  var ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { ss = null; }
  if (ss) return ss;
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('SPREADSHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  ss = SpreadsheetApp.create('ECD4 Vote — ฐานข้อมูลโหวตหัวหน้างานสอบสวน');
  props.setProperty('SPREADSHEET_ID', ss.getId());
  return ss;
}

function ensureSheets_(ss) {
  var votes = ss.getSheetByName(SHEET_VOTES);
  if (!votes) {
    votes = ss.insertSheet(SHEET_VOTES);
    votes.getRange(1, 1, 1, VOTE_HEADERS.length).setValues([VOTE_HEADERS]).setFontWeight('bold');
    votes.setFrozenRows(1);
    votes.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }

  var voters = ss.getSheetByName(SHEET_VOTERS);
  if (!voters) {
    voters = ss.insertSheet(SHEET_VOTERS);
    voters.getRange('A:B').setNumberFormat('@');
    voters.getRange(1, 1, 1, VOTER_HEADERS.length).setValues([VOTER_HEADERS]).setFontWeight('bold');
    voters.setFrozenRows(1);
    var seed = VOTER_SEED.map(function (s) { return [VOTER_GROUP_TITLES[s[0]], s[1], true, '']; });
    voters.getRange(2, 1, seed.length, VOTER_HEADERS.length).setValues(seed);
  }

  var cfg = ss.getSheetByName(SHEET_CONFIG);
  if (!cfg) {
    cfg = ss.insertSheet(SHEET_CONFIG);
    cfg.getRange('B:B').setNumberFormat('@');
    cfg.getRange(1, 1, 1, 3).setValues([['Key', 'Value', 'Description']]).setFontWeight('bold');
    cfg.setFrozenRows(1);
  }
  var map = readConfigMap_(cfg);
  for (var i = 0; i < DEFAULT_CONFIG.length; i++) {
    if (!(DEFAULT_CONFIG[i][0] in map)) {
      var row = cfg.getLastRow() + 1;
      cfg.getRange(row, 2).setNumberFormat('@');
      cfg.getRange(row, 1, 1, 3).setValues([DEFAULT_CONFIG[i]]);
      map[DEFAULT_CONFIG[i][0]] = DEFAULT_CONFIG[i][1];
    }
  }
  return { ss: ss, votes: votes, voters: voters, config: cfg, configMap: map };
}

function readConfigMap_(cfg) {
  var map = {};
  var last = cfg.getLastRow();
  if (last < 2) return map;
  var vals = cfg.getRange(2, 1, last - 1, 2).getValues();
  for (var i = 0; i < vals.length; i++) {
    var k = String(vals[i][0]).trim();
    if (k) map[k] = String(vals[i][1]);
  }
  return map;
}

function getConfig_(sh) {
  var m = sh.configMap;
  var photos = {};
  try { photos = JSON.parse(m.candidatePhotos || '{}') || {}; } catch (e) { photos = {}; }
  var viewPw = String(m.viewPassword == null ? '' : m.viewPassword).trim();
  return {
    votingClosed: toBool_(m.votingClosed),
    allowSelfVote: toBool_(m.allowSelfVote),
    showScores: toBool_(m.showScores),
    adminPin: String(m.adminPin || '4444').trim(),
    viewPassword: viewPw || DEFAULT_VIEW_PASSWORD,   // ห้ามว่าง: ช่องว่างจะกลับไปใช้ค่าเริ่มต้น
    photos: photos
  };
}

function setConfigValue_(sh, key, value) {
  var cfg = sh.config;
  var last = cfg.getLastRow();
  var keys = last >= 2 ? cfg.getRange(2, 1, last - 1, 1).getValues() : [];
  for (var i = 0; i < keys.length; i++) {
    if (String(keys[i][0]).trim() === key) {
      var cell = cfg.getRange(i + 2, 2);
      cell.setNumberFormat('@');
      cell.setValue(String(value));
      sh.configMap[key] = String(value);
      return;
    }
  }
  cfg.getRange(last + 1, 2).setNumberFormat('@');
  cfg.getRange(last + 1, 1, 1, 2).setValues([[key, String(value)]]);
  sh.configMap[key] = String(value);
}

function toBool_(v) { return String(v).trim().toLowerCase() === 'true'; }

function readVotes_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var vals = sheet.getRange(2, 1, last - 1, VOTE_HEADERS.length).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    var r = vals[i];
    if (r[2] === '' || r[2] == null) continue;
    out.push({
      ts: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      voterName: String(r[1]),
      voterKey: String(r[2]),
      voterType: String(r[3]),
      candidateId: String(r[4]),
      candidateName: String(r[5])
    });
  }
  return out;
}

/** รายชื่อผู้มีสิทธิ์จากชีต Voters (ข้ามแถวที่ Active = FALSE และชื่อซ้ำ) */
function readVoters_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var vals = sheet.getRange(2, 1, last - 1, VOTER_HEADERS.length).getValues();
  var out = [], seen = {};
  for (var i = 0; i < vals.length; i++) {
    var name = collapseName_(vals[i][1]);
    var active = String(vals[i][2]).trim().toUpperCase();
    if (!name || active === 'FALSE' || active === 'NO' || active === '0') continue;
    var key = voterKey_(name);
    if (!key || seen[key]) continue;
    seen[key] = true;
    out.push({ name: name, group: collapseName_(vals[i][0]) || 'อื่นๆ', key: key });
  }
  return out;
}

function tally_(votes) {
  var counts = {};
  for (var i = 0; i < votes.length; i++) counts[votes[i].candidateId] = (counts[votes[i].candidateId] || 0) + 1;
  return CANDIDATES.map(function (c) { return { id: c.id, count: counts[c.id] || 0 }; });
}

/** อันดับแบบคะแนนเท่ากันได้อันดับเดียวกัน (1, 1, 3) — withCounts=false จะไม่ส่งตัวเลขคะแนนออกไป */
function rankResults_(votes, withCounts) {
  var rows = tally_(votes);                         // เรียงตามลำดับผู้สมัคร → sort แบบ stable
  rows.sort(function (a, b) { return b.count - a.count; });
  var rank = 0, prev = null;
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].count !== prev) { rank = i + 1; prev = rows[i].count; }
    rows[i].rank = rank;
  }
  return rows.map(function (r) {
    var o = { id: r.id, rank: r.rank };
    if (withCounts) o.count = r.count;
    return o;
  });
}

function findCandidate_(id) {
  for (var i = 0; i < CANDIDATES.length; i++) if (CANDIDATES[i].id === id) return CANDIDATES[i];
  return null;
}

/* ============================== Public API ============================== */

function publicStatus_(sh) {
  sh = sh || ensureSheets_(getSpreadsheet_());
  var cfg = getConfig_(sh);
  var votes = readVotes_(sh.votes);
  var out = {
    ok: true,
    votingClosed: cfg.votingClosed,
    allowSelfVote: cfg.allowSelfVote,
    showScores: cfg.showScores,
    photos: cfg.photos,
    voters: readVoters_(sh.voters),
    votedKeys: votes.map(function (v) { return v.voterKey; }).sort(),   // เฉพาะ "ใครลงแล้ว" — ไม่มีว่าโหวตให้ใคร
    totalVotes: votes.length,
    serverTime: new Date().toISOString()
  };
  if (cfg.votingClosed) out.results = rankResults_(votes, cfg.showScores);
  return out;
}

function castVote_(req) {
  var name = collapseName_(req.voterName);
  if (name.length < 4 || name.length > 120) return { ok: false, code: 'INVALID_NAME', error: 'กรุณาระบุชื่อผู้ลงคะแนนอย่างน้อย 4 ตัวอักษร' };
  var cand = findCandidate_(String(req.candidateId || ''));
  if (!cand) return { ok: false, code: 'INVALID_CANDIDATE', error: 'ไม่พบผู้สมัครที่เลือก' };
  var key = voterKey_(name);

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, code: 'BUSY', error: 'มีผู้ใช้งานพร้อมกันจำนวนมาก กรุณาลองใหม่อีกครั้ง' };
  var sh;
  try {
    sh = ensureSheets_(getSpreadsheet_());
    var cfg = getConfig_(sh);
    if (cfg.votingClosed) return { ok: false, code: 'CLOSED', error: 'ปิดการลงคะแนนแล้ว' };
    if (!cfg.allowSelfVote && key === voterKey_(cand.name)) return { ok: false, code: 'SELF_VOTE', error: 'ไม่อนุญาตให้ลงคะแนนให้ตนเอง' };
    var votes = readVotes_(sh.votes);
    for (var i = 0; i < votes.length; i++) {
      if (votes[i].voterKey === key) return { ok: false, code: 'ALREADY_VOTED', error: 'ชื่อนี้ได้ลงคะแนนไปแล้ว' };
    }
    var type = req.voterType === 'manual' ? 'manual' : 'list';
    sh.votes.appendRow([new Date(), safeCell_(name), safeCell_(key), type, cand.id, cand.name]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  var st = publicStatus_(sh);
  st.voted = true;
  return st;
}

/* ============================== ดูคะแนน (รหัสผ่าน viewPassword) ============================== */

function scoresOp_(req) {
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('pwFails') || 0);
  if (fails >= PIN_MAX_FAILS) return { ok: false, code: 'LOCKED', error: 'ใส่รหัสผ่านผิดหลายครั้ง ระบบล็อกชั่วคราว 5 นาที' };

  var sh = ensureSheets_(getSpreadsheet_());
  var cfg = getConfig_(sh);
  if (String(req.pw == null ? '' : req.pw).trim() !== cfg.viewPassword) {
    cache.put('pwFails', String(fails + 1), PIN_LOCK_SECONDS);
    Utilities.sleep(500);
    return { ok: false, code: 'BAD_PW', error: 'รหัสผ่านไม่ถูกต้อง' };
  }

  if (req.op === 'setShowScores' || VOTE_EDIT_OPS[req.op]) {
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(20000)) return { ok: false, code: 'BUSY', error: 'ระบบกำลังทำงาน กรุณาลองใหม่' };
    try {
      if (req.op === 'setShowScores') setConfigValue_(sh, 'showScores', req.show ? 'true' : 'false');
      else {
        var err = voteEditOp_(sh, req, 'ดูคะแนน');
        if (err) return err;
      }
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
  return adminData_(sh);
}

/* ============================== แก้ไข / ลบ / รีเซ็ตคะแนน ============================== */
// ใช้ได้ทั้งจากหน้า "ดูคะแนน" (รหัสผ่าน) และหลังบ้าน (PIN) — ทุกครั้งจะบันทึกลงชีต Log

var VOTE_EDIT_OPS = { deleteVote: true, updateVote: true, clearVotes: true };

/** คืนค่า null ถ้าสำเร็จ หรือ object error — ต้องเรียกภายใน lock */
function voteEditOp_(sh, req, by) {
  var op = req.op;
  if (op === 'clearVotes') {
    var last = sh.votes.getLastRow();
    var n = Math.max(0, last - 1);
    var backup = '';
    if (last >= 2) {
      // สำรองข้อมูลก่อนล้างทุกครั้ง
      backup = 'Votes_backup_' + Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyyMMdd_HHmmss');
      sh.votes.copyTo(sh.ss).setName(backup);
      sh.votes.getRange(2, 1, last - 1, VOTE_HEADERS.length).clearContent();
    }
    logAction_(sh, by, 'รีเซ็ตคะแนนทั้งหมด', 'ลบ ' + n + ' รายการ' + (backup ? ' · สำรองไว้ที่ ' + backup : ''));
    return null;
  }

  var key = String(req.voterKey == null ? '' : req.voterKey);
  var row = findVoteRow_(sh.votes, key);
  if (!key || !row) return { ok: false, code: 'NOT_FOUND', error: 'ไม่พบรายการนี้ (อาจถูกลบไปแล้ว) กรุณารีเฟรช' };
  var cur = sh.votes.getRange(row, 1, 1, VOTE_HEADERS.length).getValues()[0];

  if (op === 'deleteVote') {
    sh.votes.deleteRow(row);
    logAction_(sh, by, 'ลบคะแนน', cur[1] + ' (เดิมโหวตให้ ' + cur[5] + ')');
    return null;
  }
  if (op === 'updateVote') {
    var cand = findCandidate_(String(req.candidateId || ''));
    if (!cand) return { ok: false, code: 'INVALID_CANDIDATE', error: 'ไม่พบผู้สมัครที่เลือก' };
    if (!getConfig_(sh).allowSelfVote && key === voterKey_(cand.name)) return { ok: false, code: 'SELF_VOTE', error: 'ไม่อนุญาตให้ลงคะแนนให้ตนเอง' };
    if (String(cur[4]) === cand.id) return null;
    sh.votes.getRange(row, 5, 1, 2).setValues([[cand.id, cand.name]]);
    logAction_(sh, by, 'แก้ไขคะแนน', cur[1] + ': ' + cur[5] + ' → ' + cand.name);
    return null;
  }
  return { ok: false, code: 'BAD_OP', error: 'ไม่รู้จักคำสั่ง' };
}

function findVoteRow_(sheet, key) {
  var last = sheet.getLastRow();
  if (last < 2 || !key) return 0;
  var keys = sheet.getRange(2, 3, last - 1, 1).getValues();
  for (var i = 0; i < keys.length; i++) if (String(keys[i][0]) === key) return i + 2;
  return 0;
}

/** บันทึกการกระทำของผู้ดูแลลงชีต Log (สร้างให้อัตโนมัติ) */
function logAction_(sh, by, action, detail) {
  var log = sh.ss.getSheetByName(SHEET_LOG);
  if (!log) {
    log = sh.ss.insertSheet(SHEET_LOG);
    log.getRange(1, 1, 1, 4).setValues([['Timestamp', 'By', 'Action', 'Detail']]).setFontWeight('bold');
    log.setFrozenRows(1);
  }
  log.appendRow([new Date(), by, action, safeCell_(detail)]);
}

/* ============================== Admin API (PIN) ============================== */

function adminOp_(req) {
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('pinFails') || 0);
  if (fails >= PIN_MAX_FAILS) return { ok: false, code: 'LOCKED', error: 'ใส่รหัสผิดหลายครั้ง ระบบล็อกชั่วคราว 5 นาที' };

  var sh = ensureSheets_(getSpreadsheet_());
  var cfg = getConfig_(sh);
  if (String(req.pin == null ? '' : req.pin).trim() !== cfg.adminPin) {
    cache.put('pinFails', String(fails + 1), PIN_LOCK_SECONDS);
    Utilities.sleep(500);
    return { ok: false, code: 'BAD_PIN', error: 'รหัส PIN ไม่ถูกต้อง' };
  }

  var op = req.op || 'data';
  if (op === 'login' || op === 'data') return adminData_(sh);

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, code: 'BUSY', error: 'ระบบกำลังทำงาน กรุณาลองใหม่' };
  try {
    if (op === 'setConfig') {
      if ('votingClosed' in req) setConfigValue_(sh, 'votingClosed', req.votingClosed ? 'true' : 'false');
      if ('allowSelfVote' in req) setConfigValue_(sh, 'allowSelfVote', req.allowSelfVote ? 'true' : 'false');
      if ('showScores' in req) setConfigValue_(sh, 'showScores', req.showScores ? 'true' : 'false');
      if (req.photos && typeof req.photos === 'object') setConfigValue_(sh, 'candidatePhotos', JSON.stringify(sanitizePhotos_(req.photos)));
    } else if (op === 'changePin') {
      var np = String(req.newPin == null ? '' : req.newPin).trim();
      if (!/^\d{4,8}$/.test(np)) return { ok: false, code: 'INVALID_PIN', error: 'PIN ต้องเป็นตัวเลข 4–8 หลัก' };
      setConfigValue_(sh, 'adminPin', np);
    } else if (VOTE_EDIT_OPS[op]) {
      var err = voteEditOp_(sh, req, 'หลังบ้าน');
      if (err) return err;
    } else {
      return { ok: false, code: 'BAD_OP', error: 'ไม่รู้จักคำสั่ง' };
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return adminData_(sh);
}

function sanitizePhotos_(obj) {
  var out = {};
  CANDIDATES.forEach(function (c) {
    var v = obj[c.id];
    if (typeof v !== 'string') return;
    v = v.trim();
    if (!v || v.length > 500) return;
    if (/^https:\/\//i.test(v) || /^[\w-]{20,}$/.test(v)) out[c.id] = v;
  });
  return out;
}

function adminData_(sh) {
  var cfg = getConfig_(sh);
  var votes = readVotes_(sh.votes);
  return {
    ok: true,
    config: { votingClosed: cfg.votingClosed, allowSelfVote: cfg.allowSelfVote, showScores: cfg.showScores, photos: cfg.photos },
    voters: readVoters_(sh.voters),
    votes: votes,
    results: tally_(votes),
    votedKeys: votes.map(function (v) { return v.voterKey; }),
    totalVotes: votes.length,
    serverTime: new Date().toISOString()
  };
}
