/**
 * ระบบโหวตหัวหน้างานสอบสวน กก.4 บก.ปอศ. — Google Apps Script Backend
 *
 * ฐานข้อมูล: Google Sheets (SPREADSHEET_ID ด้านล่าง) — ชีตทั้งหมดสร้างอัตโนมัติ
 *   - Votes  : บันทึกการลงคะแนน
 *   - Config : votingClosed / allowSelfVote / showScores / viewPassword (รหัสผ่านผู้ดูแล) / oneVotePerDevice / candidatePhotos
 *   - Voters : รายชื่อผู้มีสิทธิ์ลงคะแนน — แก้ที่หลังบ้าน (แท็บรายชื่อ) หรือในชีตได้ทันที (เพิ่มแถว / ลบแถว / Active = FALSE คือซ่อน)
 *   - Candidates : ผู้สมัคร (Id, No, Rank, First, Last, Photo, Hidden) — แก้ที่หลังบ้าน (แท็บรายชื่อ) หรือในชีตได้ทันที
 *   คนที่ถูกซ่อน: ไม่แสดงในหน้าโหวต/หน้าประกาศ และลงคะแนน (หรือรับคะแนนใหม่) ไม่ได้ จนกว่าจะเปิดแสดงอีกครั้ง — ข้อมูลและคะแนนเดิมยังอยู่
 *
 * API (POST body เป็น JSON แบบ text/plain หรือ GET ?action=status)
 *   สาธารณะ : { action: 'status' }
 *             { action: 'vote', voterName, voterType, candidateId, deviceId, fingerprint, ip, ua }
 *   ผู้ดูแล  : { action: 'admin', pw, op: 'login' | 'data' | 'setConfig' | 'changePassword' | 'updateVote' | 'deleteVote' | 'clearVotes', ... }
 *              ← รหัสผ่านเดียว = Config.viewPassword (ปุ่ม "ตั้งค่า" บนหน้าเว็บ)
 *              op รายชื่อ: 'addVoter' {name, group} | 'updateVoter' {key, name, group} | 'deleteVoter' {key}
 *                          'addCandidate' {no, rank, first, last, photo} | 'updateCandidate' {id, ...} | 'deleteCandidate' {id}
 *                          'setVoterHidden' {key, hidden} | 'setCandidateHidden' {id, hidden}
 *
 * กันโหวตแกล้ง: 1 เครื่อง (DeviceId) โหวตได้ 1 ครั้ง (Config.oneVotePerDevice) และบันทึกความพยายามโหวตซ้ำลงชีต Log
 *
 * ข้อมูล "ใครโหวตใคร" ส่งออกเฉพาะ action 'admin' ที่รหัสผ่านถูกต้องเท่านั้น
 * หน้าสาธารณะได้ผลเมื่อปิดโหวตแล้ว: อันดับ (และตัวเลขคะแนนเฉพาะเมื่อ showScores = true)
 */

// ไฟล์ Google Sheets ที่ใช้เก็บข้อมูล (เว้นว่าง = ใช้ชีตที่ผูกกับสคริปต์ หรือสร้างไฟล์ใหม่ให้อัตโนมัติ)
var SPREADSHEET_ID = '1Z4WvrO5axxksX4q155unpsNg0TG_BYiMhly1FlT5c9o';

var SHEET_VOTES = 'Votes';
var SHEET_CONFIG = 'Config';
var SHEET_VOTERS = 'Voters';
var SHEET_LOG = 'Log';          // บันทึกการแก้ไข/ลบ/รีเซ็ตคะแนน
// 4 คอลัมน์ท้ายใช้ตรวจจับการโหวตแกล้ง: รหัสเครื่อง (สุ่มเก็บในเบราว์เซอร์), ลายนิ้วมือเครื่อง, IP (เบราว์เซอร์รายงานเอง), User-Agent
var VOTE_HEADERS = ['Timestamp', 'VoterName', 'VoterKey', 'VoterType', 'CandidateId', 'CandidateName', 'DeviceId', 'Fingerprint', 'IP', 'UserAgent'];
var VOTER_HEADERS = ['Group', 'Name', 'Active', 'Note'];
var SHEET_CANDS = 'Candidates';
var CAND_HEADERS = ['Id', 'No', 'Rank', 'First', 'Last', 'Photo', 'Hidden'];
var DEFAULT_VIEW_PASSWORD = 'Arthur4864';
var DEFAULT_CONFIG = [
  ['votingClosed', 'false', 'true = ปิดโหวตและแสดงหน้าประกาศผล'],
  ['allowSelfVote', 'false', 'true = อนุญาตให้ผู้สมัครโหวตตนเอง'],
  ['showScores', 'false', 'true = หน้าประกาศผลแสดงตัวเลขคะแนน / false = แสดงเฉพาะอันดับ'],
  ['viewPassword', DEFAULT_VIEW_PASSWORD, 'รหัสผ่านผู้ดูแล — ใช้กับปุ่ม "ตั้งค่า" (เปลี่ยนในแอปหรือแก้ในช่องนี้ได้โดยตรง)'],
  ['candidatePhotos', '{}', 'JSON: รหัสผู้สมัคร → ลิงก์/ID รูปบน Google Drive'],
  ['oneVotePerDevice', 'true', 'true = 1 เครื่องโหวตได้ 1 ครั้ง (ปิดชั่วคราวได้เมื่อต้องการทดสอบ)']
];
var ALERT_PREFIX = 'แจ้งเตือน: ';   // แถวใน Log ที่ขึ้นต้นด้วยคำนี้จะแสดงในหน้าตรวจจับ
var PIN_MAX_FAILS = 8;          // ใส่รหัสผิดเกินจำนวนนี้ → ล็อก
var PIN_LOCK_SECONDS = 300;     // ระยะเวลาล็อก (วินาที)

// ผู้สมัครเริ่มต้น (ใช้เมื่อสร้างชีต Candidates ครั้งแรกเท่านั้น — หลังจากนั้นแก้ที่หลังบ้านหรือในชีตได้เลย)
// [Id, No, Rank, First, Last, Photo] — Photo = Drive ID / ลิงก์ https / photos/ไฟล์.jpg ใน repo
var CANDIDATE_SEED = [
  ['c01', 1,  'พ.ต.ท.',     'เริงชัย',     'ชุดพิมาย',     ''],
  ['c03', 3,  'พ.ต.ท.',     'อดิศักดิ์',   'เหล่าดี',      '1t5vCj0SCPVanrKxZmSlzQZQqitxjl6by'],
  ['c04', 4,  'พ.ต.ท.',     'ณรงค์ศักดิ์', 'ธงอาญาสิทธิ์', '1yrKmHlOim-dTE4Ccz8vWlSVCANI6wgk3'],
  ['c05', 5,  'พ.ต.ท.หญิง', 'อัมพร',      'จันทะวงศ์',    '1pccSlwzx-Cp3yzAgDjWJfql9KkNo6etb'],
  ['c06', 6,  'พ.ต.ท.',     'ถิรภัทร',     'ภัททิยธนสาร',  ''],
  ['c07', 7,  'พ.ต.ท.',     'อัคเดช',      'ลัดดาวัลย์',    'photos/c07.jpg'],
  ['c08', 8,  'พ.ต.ท.',     'ชาญชล',      'พรหมชนะ',      '1g2hsRko1LzEJCt0oZKNOBeE1oE1YuRjo'],
  ['c09', 9,  'พ.ต.ท.หญิง', 'ปวรี',        'เขื่อนเพ็ชร',   ''],
  ['c10', 10, 'พ.ต.ท.',     'นภัส',        'หลักคำ',       '1q3aSNiCsoPGmuJjKoK2nAYz1jQihtRlE']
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
      case 'report': return reportRepeat_(req);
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
  } else if (votes.getRange(1, VOTE_HEADERS.length).getValue() !== VOTE_HEADERS[VOTE_HEADERS.length - 1]) {
    // ชีตเก่า (6 คอลัมน์) → เติมหัวคอลัมน์ใหม่
    votes.getRange(1, 1, 1, VOTE_HEADERS.length).setValues([VOTE_HEADERS]).setFontWeight('bold');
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

  var cands = ss.getSheetByName(SHEET_CANDS);
  if (!cands) {
    cands = ss.insertSheet(SHEET_CANDS);
    cands.getRange('A:F').setNumberFormat('@');
    cands.getRange('B:B').setNumberFormat('0');
    cands.getRange(1, 1, 1, CAND_HEADERS.length).setValues([CAND_HEADERS]).setFontWeight('bold');
    cands.setFrozenRows(1);
    cands.getRange(2, 1, CANDIDATE_SEED.length, CAND_HEADERS.length).setValues(CANDIDATE_SEED.map(function (r) { return r.concat([false]); }));
  } else if (cands.getRange(1, CAND_HEADERS.length).getValue() !== CAND_HEADERS[CAND_HEADERS.length - 1]) {
    // ชีตเก่า (6 คอลัมน์) → เติมคอลัมน์ Hidden
    cands.getRange(1, 1, 1, CAND_HEADERS.length).setValues([CAND_HEADERS]).setFontWeight('bold');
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
  return { ss: ss, votes: votes, voters: voters, cands: cands, config: cfg, configMap: map };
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
    viewPassword: viewPw || DEFAULT_VIEW_PASSWORD,   // ห้ามว่าง: ช่องว่างจะกลับไปใช้ค่าเริ่มต้น
    oneVotePerDevice: String(m.oneVotePerDevice == null ? 'true' : m.oneVotePerDevice).trim().toLowerCase() !== 'false',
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
      candidateName: String(r[5]),
      deviceId: String(r[6] == null ? '' : r[6]),
      fingerprint: String(r[7] == null ? '' : r[7]),
      ip: String(r[8] == null ? '' : r[8]),
      ua: String(r[9] == null ? '' : r[9])
    });
  }
  return out;
}

function isOff_(v) { var a = String(v).trim().toUpperCase(); return a === 'FALSE' || a === 'NO' || a === '0'; }
function isOn_(v) { var a = String(v).trim().toUpperCase(); return a === 'TRUE' || a === 'YES' || a === '1'; }

/** รายชื่อจากชีต Voters แยกเป็น { visible, hidden } (Active = FALSE คือซ่อน · ชื่อซ้ำนับครั้งเดียว โดยถือแถวที่แสดงก่อน) */
function readVoterLists_(sheet) {
  var visible = [], hidden = [], seen = {};
  var last = sheet.getLastRow();
  if (last < 2) return { visible: visible, hidden: hidden };
  var vals = sheet.getRange(2, 1, last - 1, VOTER_HEADERS.length).getValues();
  for (var pass = 0; pass < 2; pass++) {
    for (var i = 0; i < vals.length; i++) {
      if (isOff_(vals[i][2]) !== (pass === 1)) continue;
      var name = collapseName_(vals[i][1]);
      var key = name && voterKey_(name);
      if (!key || seen[key]) continue;
      seen[key] = true;
      (pass ? hidden : visible).push({ name: name, group: collapseName_(vals[i][0]) || 'อื่นๆ', key: key });
    }
  }
  return { visible: visible, hidden: hidden };
}
/** ผู้มีสิทธิ์ที่แสดงอยู่ (ไม่รวมคนที่ซ่อน) */
function readVoters_(sheet) { return readVoterLists_(sheet).visible; }

/** ผู้สมัครจากชีต Candidates เรียงตามหมายเลข */
function readCandidates_(sheet) {
  var last = sheet.getLastRow();
  if (last < 2) return [];
  var vals = sheet.getRange(2, 1, last - 1, CAND_HEADERS.length).getValues();
  var out = [], seen = {};
  for (var i = 0; i < vals.length; i++) {
    var id = String(vals[i][0]).trim();
    var first = collapseName_(vals[i][3]);
    if (!id || !first || seen[id]) continue;
    seen[id] = true;
    var rank = collapseName_(vals[i][2]), lastName = collapseName_(vals[i][4]);
    out.push({
      id: id, no: Number(vals[i][1]) || 0, rank: rank, first: first, last: lastName,
      photo: String(vals[i][5] == null ? '' : vals[i][5]).trim(),
      hidden: isOn_(vals[i][6]),
      name: collapseName_(rank + ' ' + first + ' ' + lastName)
    });
  }
  out.sort(function (a, b) { return a.no - b.no; });
  return out;
}
/** ผู้สมัครทั้งหมด รวมคนที่ซ่อน — อ่านครั้งเดียวต่อคำขอ (ล้างค่าหลังแก้ไขผู้สมัคร) */
function cands_(sh) {
  if (!sh.candList) sh.candList = readCandidates_(sh.cands);
  return sh.candList;
}
/** ผู้สมัครที่แสดงอยู่ (หน้าโหวต / ผลประกาศ) */
function visibleCands_(sh) { return cands_(sh).filter(function (c) { return !c.hidden; }); }
function candOut_(c) { return { id: c.id, no: c.no, rank: c.rank, first: c.first, last: c.last, photo: c.photo }; }
function publicCands_(sh) { return visibleCands_(sh).map(candOut_); }

function countVotes_(votes) {
  var counts = {};
  for (var i = 0; i < votes.length; i++) counts[votes[i].candidateId] = (counts[votes[i].candidateId] || 0) + 1;
  return counts;
}
function tally_(sh, votes) {
  var counts = countVotes_(votes);
  return visibleCands_(sh).map(function (c) { return { id: c.id, count: counts[c.id] || 0 }; });
}

/** อันดับแบบคะแนนเท่ากันได้อันดับเดียวกัน (1, 1, 3) — withCounts=false จะไม่ส่งตัวเลขคะแนนออกไป */
function rankResults_(sh, votes, withCounts) {
  var rows = tally_(sh, votes);                     // เรียงตามลำดับผู้สมัคร → sort แบบ stable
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

function findCandidate_(sh, id) {
  var list = cands_(sh);
  for (var i = 0; i < list.length; i++) if (list[i].id === id) return list[i];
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
    oneVotePerDevice: cfg.oneVotePerDevice,
    photos: cfg.photos,
    candidates: publicCands_(sh),
    voters: readVoters_(sh.voters),
    votedKeys: votes.map(function (v) { return v.voterKey; }).sort(),   // เฉพาะ "ใครลงแล้ว" — ไม่มีว่าโหวตให้ใคร
    totalVotes: votes.length,
    serverTime: new Date().toISOString()
  };
  if (cfg.votingClosed) out.results = rankResults_(sh, votes, cfg.showScores);
  return out;
}

function castVote_(req) {
  var name = collapseName_(req.voterName);
  if (name.length < 4 || name.length > 120) return { ok: false, code: 'INVALID_NAME', error: 'กรุณาระบุชื่อผู้ลงคะแนนอย่างน้อย 4 ตัวอักษร' };
  if (!String(req.candidateId || '')) return { ok: false, code: 'INVALID_CANDIDATE', error: 'ไม่พบผู้สมัครที่เลือก' };
  var key = voterKey_(name);
  var dev = deviceInfo_(req);

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, code: 'BUSY', error: 'มีผู้ใช้งานพร้อมกันจำนวนมาก กรุณาลองใหม่อีกครั้ง' };
  var sh;
  try {
    sh = ensureSheets_(getSpreadsheet_());
    var cand = findCandidate_(sh, String(req.candidateId));
    if (!cand || cand.hidden) return { ok: false, code: 'INVALID_CANDIDATE', error: 'ไม่พบผู้สมัครที่เลือก (รายชื่ออาจถูกแก้ไข กรุณารีเฟรช)' };
    var cfg = getConfig_(sh);
    if (cfg.votingClosed) return { ok: false, code: 'CLOSED', error: 'ปิดการลงคะแนนแล้ว' };
    var hiddenVoters = readVoterLists_(sh.voters).hidden;
    for (var h = 0; h < hiddenVoters.length; h++) {
      if (hiddenVoters[h].key === key) return { ok: false, code: 'VOTER_HIDDEN', error: 'ชื่อนี้ถูกปิดสิทธิ์ลงคะแนนชั่วคราว กรุณาติดต่อผู้ดูแล' };
    }
    if (!cfg.allowSelfVote && key === voterKey_(cand.name)) return { ok: false, code: 'SELF_VOTE', error: 'ไม่อนุญาตให้ลงคะแนนให้ตนเอง' };
    var votes = readVotes_(sh.votes);
    for (var i = 0; i < votes.length; i++) {
      if (votes[i].voterKey === key) {
        var sameDev = dev.deviceId && votes[i].deviceId === dev.deviceId;
        if (!sameDev) logAction_(sh, 'ระบบ', ALERT_PREFIX + 'โหวตในชื่อที่โหวตแล้ว',
          'มีผู้พยายามโหวตในชื่อ ' + votes[i].voterName + ' จากเครื่องอื่น' + devDesc_(dev));
        return { ok: false, code: 'ALREADY_VOTED', error: sameDev ? 'ท่านได้ลงคะแนนไปแล้ว' : 'ชื่อนี้ถูกใช้ลงคะแนนไปแล้ว หากท่านยังไม่ได้โหวต กรุณาแจ้งผู้ดูแล' };
      }
    }
    // 1 เครื่อง = 1 คะแนน
    if (cfg.oneVotePerDevice && dev.deviceId) {
      for (var j = 0; j < votes.length; j++) {
        if (votes[j].deviceId === dev.deviceId) {
          logAction_(sh, 'ระบบ', ALERT_PREFIX + 'เครื่องเดิมพยายามโหวตซ้ำ',
            'เครื่องที่โหวตในชื่อ ' + votes[j].voterName + ' พยายามโหวตอีกครั้งในชื่อ ' + name + devDesc_(dev));
          return { ok: false, code: 'DEVICE_USED', usedBy: votes[j].voterName,
            error: 'โทรศัพท์เครื่องนี้ใช้ลงคะแนนไปแล้วในชื่อ ' + votes[j].voterName + ' — กรุณาใช้โทรศัพท์ของท่านเอง' };
        }
      }
    }
    var type = req.voterType === 'manual' ? 'manual' : 'list';
    sh.votes.appendRow([new Date(), safeCell_(name), safeCell_(key), type, cand.id, cand.name,
      safeCell_(dev.deviceId), safeCell_(dev.fingerprint), safeCell_(dev.ip), safeCell_(dev.ua)]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  var st = publicStatus_(sh);
  st.voted = true;
  return st;
}

/**
 * หน้าเว็บเตือน "เครื่องนี้โหวตแล้ว" ก่อนส่งคะแนน → แจ้งมาให้บันทึกไว้ใน Log
 * บันทึกเฉพาะเมื่อ deviceId นี้มีคะแนนอยู่จริงและเป็นคนละชื่อ (กันการปลอมแจ้งเตือน) และไม่ถี่กว่า 1 ครั้ง/นาที/เครื่อง
 */
function reportRepeat_(req) {
  var dev = deviceInfo_(req);
  var name = collapseName_(req.voterName).slice(0, 120);
  if (!dev.deviceId || name.length < 4) return { ok: true };
  var cache = CacheService.getScriptCache();
  var ck = 'rep_' + dev.deviceId;
  if (cache.get(ck)) return { ok: true };
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { ok: true };
  try {
    var sh = ensureSheets_(getSpreadsheet_());
    var votes = readVotes_(sh.votes);
    var key = voterKey_(name);
    for (var i = 0; i < votes.length; i++) {
      if (votes[i].deviceId === dev.deviceId && votes[i].voterKey !== key) {
        logAction_(sh, 'ระบบ', ALERT_PREFIX + 'เครื่องเดิมพยายามโหวตซ้ำ',
          'เครื่องที่โหวตในชื่อ ' + votes[i].voterName + ' เลือกชื่อ ' + name + ' เพื่อโหวตอีกครั้ง' + devDesc_(dev));
        cache.put(ck, '1', 60);
        break;
      }
    }
  } finally {
    lock.releaseLock();
  }
  return { ok: true };
}

/** ข้อมูลเครื่องที่ส่งมาจากเบราว์เซอร์ (ตัดความยาว + กรองอักขระ) */
function deviceInfo_(req) {
  var clean = function (v, re, max) { v = String(v == null ? '' : v).trim(); return re.test(v) ? v.slice(0, max) : ''; };
  return {
    deviceId: clean(req.deviceId, /^[\w-]{8,64}$/, 64),
    fingerprint: clean(req.fingerprint, /^[0-9a-f]{4,32}$/i, 32),
    ip: clean(req.ip, /^[0-9a-f.:]{3,45}$/i, 45),
    ua: String(req.ua == null ? '' : req.ua).replace(/[\r\n\t]/g, ' ').slice(0, 300)
  };
}
function devDesc_(dev) {
  return (dev.ip ? ' · IP ' + dev.ip : '') + (dev.deviceId ? ' · เครื่อง ' + dev.deviceId.slice(0, 8) : '');
}

/** แถวแจ้งเตือนล่าสุดจากชีต Log (สำหรับหน้าตรวจจับ) */
function readAlerts_(sh) {
  var log = sh.ss.getSheetByName(SHEET_LOG);
  if (!log) return [];
  var last = log.getLastRow();
  if (last < 2) return [];
  var start = Math.max(2, last - 299);
  var vals = log.getRange(start, 1, last - start + 1, 4).getValues();
  var out = [];
  for (var i = vals.length - 1; i >= 0; i--) {
    var action = String(vals[i][2]);
    if (action.indexOf(ALERT_PREFIX) !== 0) continue;
    out.push({ ts: vals[i][0] instanceof Date ? vals[i][0].toISOString() : String(vals[i][0]), type: action.slice(ALERT_PREFIX.length), detail: String(vals[i][3]) });
    if (out.length >= 50) break;
  }
  return out;
}

/* ============================== แก้ไข / ลบ / รีเซ็ตคะแนน ============================== */
// ทุกครั้งจะบันทึกลงชีต Log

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
    var cand = findCandidate_(sh, String(req.candidateId || ''));
    if (!cand) return { ok: false, code: 'INVALID_CANDIDATE', error: 'ไม่พบผู้สมัครที่เลือก' };
    if (String(cur[4]) === cand.id) return null;
    if (cand.hidden) return { ok: false, code: 'CAND_HIDDEN', error: 'ผู้สมัครคนนี้ถูกซ่อนอยู่ — เปิดแสดงในแท็บรายชื่อก่อน' };
    if (!getConfig_(sh).allowSelfVote && key === voterKey_(cand.name)) return { ok: false, code: 'SELF_VOTE', error: 'ไม่อนุญาตให้ลงคะแนนให้ตนเอง' };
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

/* ============================== ผู้ดูแล (รหัสผ่านเดียว: Config.viewPassword) ============================== */

function adminOp_(req) {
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

  var op = req.op || 'data';
  if (op === 'login' || op === 'data') return adminData_(sh);

  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return { ok: false, code: 'BUSY', error: 'ระบบกำลังทำงาน กรุณาลองใหม่' };
  try {
    if (op === 'setConfig') {
      if ('votingClosed' in req) setConfigValue_(sh, 'votingClosed', req.votingClosed ? 'true' : 'false');
      if ('allowSelfVote' in req) setConfigValue_(sh, 'allowSelfVote', req.allowSelfVote ? 'true' : 'false');
      if ('showScores' in req) setConfigValue_(sh, 'showScores', req.showScores ? 'true' : 'false');
      if ('oneVotePerDevice' in req) setConfigValue_(sh, 'oneVotePerDevice', req.oneVotePerDevice ? 'true' : 'false');
      if (req.photos && typeof req.photos === 'object') setConfigValue_(sh, 'candidatePhotos', JSON.stringify(sanitizePhotos_(sh, req.photos)));
    } else if (op === 'changePassword') {
      var np = String(req.newPassword == null ? '' : req.newPassword).trim();
      if (np.length < 4 || np.length > 64) return { ok: false, code: 'INVALID_PASSWORD', error: 'รหัสผ่านต้องยาว 4–64 ตัวอักษร' };
      setConfigValue_(sh, 'viewPassword', np);
      logAction_(sh, 'ผู้ดูแล', 'เปลี่ยนรหัสผ่าน', '');
    } else if (VOTE_EDIT_OPS[op]) {
      var err = voteEditOp_(sh, req, 'ผู้ดูแล');
      if (err) return err;
    } else if (PEOPLE_OPS[op]) {
      var perr = peopleOp_(sh, req, 'ผู้ดูแล');
      if (perr) return perr;
    } else {
      return { ok: false, code: 'BAD_OP', error: 'ไม่รู้จักคำสั่ง' };
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return adminData_(sh);
}

function sanitizePhotos_(sh, obj) {
  var out = {};
  cands_(sh).forEach(function (c) {
    var v = cleanPhoto_(obj[c.id]);
    if (v) out[c.id] = v;
  });
  return out;
}

/** รูปที่ยอมรับ: ลิงก์ https, Drive ID หรือไฟล์ใน repo (photos/ชื่อ.jpg) — อย่างอื่นคืนค่าว่าง */
function cleanPhoto_(v) {
  if (typeof v !== 'string') return '';
  v = v.trim();
  if (!v || v.length > 500) return '';
  if (/^https:\/\//i.test(v) || /^[\w-]{20,}$/.test(v) || /^photos\/[\w.-]+\.(?:jpe?g|png|webp)$/i.test(v)) return v;
  return '';
}

/* ============================== จัดการรายชื่อ (หลังบ้าน) ============================== */
// ผู้มีสิทธิ์โหวต (ชีต Voters) และผู้สมัคร (ชีต Candidates) — ทุกครั้งจะบันทึกลงชีต Log

var PEOPLE_OPS = { addVoter: true, updateVoter: true, deleteVoter: true, setVoterHidden: true,
  addCandidate: true, updateCandidate: true, deleteCandidate: true, setCandidateHidden: true };

/** คืนค่า null ถ้าสำเร็จ หรือ object error — ต้องเรียกภายใน lock */
function peopleOp_(sh, req, by) {
  var op = req.op;
  if (op === 'addVoter' || op === 'updateVoter' || op === 'deleteVoter' || op === 'setVoterHidden') return voterOp_(sh, req, by);
  return candidateOp_(sh, req, by);
}

/** แถวในชีต Voters ที่ชื่อตรงกับ key: [{row, active}] */
function voterRows_(sheet, key) {
  var last = sheet.getLastRow();
  if (last < 2 || !key) return [];
  var vals = sheet.getRange(2, 1, last - 1, 3).getValues();
  var out = [];
  for (var i = 0; i < vals.length; i++) {
    if (voterKey_(collapseName_(vals[i][1])) !== key) continue;
    var a = String(vals[i][2]).trim().toUpperCase();
    out.push({ row: i + 2, active: !(a === 'FALSE' || a === 'NO' || a === '0') });
  }
  return out;
}

function voterOp_(sh, req, by) {
  var op = req.op;
  var votes = readVotes_(sh.votes);
  var hasVote = function (k) { for (var i = 0; i < votes.length; i++) if (votes[i].voterKey === k) return votes[i]; return null; };

  if (op === 'deleteVoter') {
    var dkey = String(req.key == null ? '' : req.key);
    var drows = voterRows_(sh.voters, dkey);
    if (!drows.length) return { ok: false, code: 'NOT_FOUND', error: 'ไม่พบรายชื่อนี้ (อาจถูกลบไปแล้ว) กรุณารีเฟรช' };
    var dname = sh.voters.getRange(drows[0].row, 2).getValue();
    for (var d = drows.length - 1; d >= 0; d--) sh.voters.deleteRow(drows[d].row);
    logAction_(sh, by, 'ลบผู้มีสิทธิ์โหวต', dname + (hasVote(dkey) ? ' (โหวตไปแล้ว — คะแนนยังอยู่)' : ''));
    return null;
  }

  if (op === 'setVoterHidden') {
    var hkey = String(req.key == null ? '' : req.key);
    var hrows = voterRows_(sh.voters, hkey);
    if (!hrows.length) return { ok: false, code: 'NOT_FOUND', error: 'ไม่พบรายชื่อนี้ (อาจถูกลบไปแล้ว) กรุณารีเฟรช' };
    var hide = !!req.hidden;
    for (var h = 0; h < hrows.length; h++) sh.voters.getRange(hrows[h].row, 3).setValue(!hide);
    var hname = sh.voters.getRange(hrows[0].row, 2).getValue();
    logAction_(sh, by, hide ? 'ซ่อนผู้มีสิทธิ์โหวต' : 'แสดงผู้มีสิทธิ์โหวต', hname + (hide && hasVote(hkey) ? ' (โหวตไปแล้ว — คะแนนยังอยู่)' : ''));
    return null;
  }

  var name = collapseName_(req.name);
  var group = collapseName_(req.group).slice(0, 120) || 'อื่นๆ';
  if (name.length < 4 || name.length > 120) return { ok: false, code: 'INVALID_NAME', error: 'กรุณาระบุชื่อพร้อมยศ อย่างน้อย 4 ตัวอักษร' };
  var key = voterKey_(name);
  var same = voterRows_(sh.voters, key);

  if (op === 'addVoter') {
    if (same.length) return { ok: false, code: 'DUPLICATE', error: same.some(function (r) { return r.active; }) ? 'มีชื่อนี้ในรายชื่อแล้ว' : 'มีชื่อนี้อยู่แล้วแต่ถูกซ่อนไว้ — กดรูปตาที่ชื่อนั้นเพื่อแสดง' };
    sh.voters.appendRow([safeCell_(group), safeCell_(name), true, '']);
    logAction_(sh, by, 'เพิ่มผู้มีสิทธิ์โหวต', name + ' · ' + group);
    return null;
  }

  // updateVoter
  var oldKey = String(req.key == null ? '' : req.key);
  var rows = voterRows_(sh.voters, oldKey);
  if (!rows.length) return { ok: false, code: 'NOT_FOUND', error: 'ไม่พบรายชื่อนี้ (อาจถูกลบไปแล้ว) กรุณารีเฟรช' };
  if (key !== oldKey && same.length) return { ok: false, code: 'DUPLICATE', error: 'มีชื่อนี้ในรายชื่อแล้ว' + (same.some(function (r) { return r.active; }) ? '' : ' (ถูกซ่อนอยู่)') };
  if (key !== oldKey && hasVote(oldKey) && hasVote(key)) return { ok: false, code: 'DUPLICATE', error: 'ทั้งชื่อเดิมและชื่อใหม่มีคะแนนอยู่แล้ว — ลบคะแนนใดคะแนนหนึ่งก่อน' };
  var before = sh.voters.getRange(rows[0].row, 1, 1, 2).getValues()[0];
  sh.voters.getRange(rows[0].row, 1, 1, 2).setValues([[safeCell_(group), safeCell_(name)]]);   // คงสถานะซ่อน/แสดงเดิมไว้
  // คะแนนที่ลงไว้ด้วยชื่อเดิม → ย้ายตามชื่อใหม่ เพื่อไม่ให้โหวตซ้ำได้
  var vrow = findVoteRow_(sh.votes, oldKey);
  if (vrow && (key !== oldKey || collapseName_(before[1]) !== name)) sh.votes.getRange(vrow, 2, 1, 2).setValues([[safeCell_(name), safeCell_(key)]]);
  logAction_(sh, by, 'แก้ไขผู้มีสิทธิ์โหวต', before[1] + ' · ' + before[0] + ' → ' + name + ' · ' + group);
  return null;
}

function candidateRow_(sheet, id) {
  var last = sheet.getLastRow();
  if (last < 2 || !id) return 0;
  var ids = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]).trim() === id) return i + 2;
  return 0;
}

function candidateOp_(sh, req, by) {
  var op = req.op;
  var list = cands_(sh);
  var votes = readVotes_(sh.votes);
  var countFor = function (id) { var n = 0; for (var i = 0; i < votes.length; i++) if (votes[i].candidateId === id) n++; return n; };

  if (op === 'deleteCandidate') {
    var did = String(req.id || '');
    var drow = candidateRow_(sh.cands, did);
    if (!drow) return { ok: false, code: 'NOT_FOUND', error: 'ไม่พบผู้สมัครนี้ (อาจถูกลบไปแล้ว) กรุณารีเฟรช' };
    var n = countFor(did);
    if (n) return { ok: false, code: 'HAS_VOTES', error: 'ผู้สมัครนี้มีคะแนน ' + n + ' คะแนน — ย้ายหรือลบคะแนนเหล่านั้นก่อน (แท็บใครโหวตใคร)' };
    var dc = findCandidate_(sh, did);
    sh.cands.deleteRow(drow);
    sh.candList = null;
    logAction_(sh, by, 'ลบผู้สมัคร', dc ? dc.no + '. ' + dc.name : did);
    return null;
  }

  if (op === 'setCandidateHidden') {
    var hid = String(req.id || '');
    var hrow = candidateRow_(sh.cands, hid);
    var hc = findCandidate_(sh, hid);
    if (!hrow || !hc) return { ok: false, code: 'NOT_FOUND', error: 'ไม่พบผู้สมัครนี้ (อาจถูกลบไปแล้ว) กรุณารีเฟรช' };
    sh.cands.getRange(hrow, CAND_HEADERS.length).setValue(!!req.hidden);
    sh.candList = null;
    var hn = countFor(hid);
    logAction_(sh, by, req.hidden ? 'ซ่อนผู้สมัคร' : 'แสดงผู้สมัคร', hc.no + '. ' + hc.name + (req.hidden && hn ? ' (มีคะแนน ' + hn + ' — ไม่แสดงในผลประกาศขณะซ่อน)' : ''));
    return null;
  }

  var rank = collapseName_(req.rank).slice(0, 30);
  var first = collapseName_(req.first).slice(0, 60);
  var lastName = collapseName_(req.last).slice(0, 60);
  if (!first || !lastName) return { ok: false, code: 'INVALID_NAME', error: 'กรุณาระบุชื่อและนามสกุลผู้สมัคร' };
  var no = parseInt(req.no, 10);
  if (!(no >= 1 && no <= 999)) return { ok: false, code: 'INVALID_NO', error: 'หมายเลขผู้สมัครต้องเป็นตัวเลข 1–999' };
  var photo = cleanPhoto_(req.photo);
  if (req.photo && String(req.photo).trim() && !photo) return { ok: false, code: 'INVALID_PHOTO', error: 'รูปแบบลิงก์รูปไม่ถูกต้อง: ใช้ลิงก์ Google Drive, Drive ID หรือ URL https' };
  var fullName = collapseName_(rank + ' ' + first + ' ' + lastName);
  var key = voterKey_(fullName);

  if (op === 'addCandidate') {
    for (var i = 0; i < list.length; i++) {
      if (list[i].no === no) return { ok: false, code: 'DUP_NO', error: 'หมายเลข ' + no + ' มีผู้สมัครแล้ว' };
      if (voterKey_(list[i].name) === key) return { ok: false, code: 'DUPLICATE', error: 'มีผู้สมัครชื่อนี้แล้ว' };
    }
    var max = 0;
    list.forEach(function (c) { var m = /^c(\d+)$/.exec(c.id); if (m) max = Math.max(max, Number(m[1])); });
    var id = 'c' + ('0' + (max + 1)).slice(-2);
    while (candidateRow_(sh.cands, id)) id = 'c' + (Number(id.slice(1)) + 1);
    sh.cands.appendRow([id, no, safeCell_(rank), safeCell_(first), safeCell_(lastName), safeCell_(photo), false]);
    sh.candList = null;
    logAction_(sh, by, 'เพิ่มผู้สมัคร', no + '. ' + fullName);
    return null;
  }

  // updateCandidate
  var cid = String(req.id || '');
  var row = candidateRow_(sh.cands, cid);
  var cur = findCandidate_(sh, cid);
  if (!row || !cur) return { ok: false, code: 'NOT_FOUND', error: 'ไม่พบผู้สมัครนี้ (อาจถูกลบไปแล้ว) กรุณารีเฟรช' };
  for (var j = 0; j < list.length; j++) {
    if (list[j].id === cid) continue;
    if (list[j].no === no) return { ok: false, code: 'DUP_NO', error: 'หมายเลข ' + no + ' มีผู้สมัครแล้ว' };
    if (voterKey_(list[j].name) === key) return { ok: false, code: 'DUPLICATE', error: 'มีผู้สมัครชื่อนี้แล้ว' };
  }
  sh.cands.getRange(row, 2, 1, 5).setValues([[no, safeCell_(rank), safeCell_(first), safeCell_(lastName), safeCell_(photo)]]);
  sh.candList = null;
  // รูปที่เคยตั้งแยกไว้ใน Config.candidatePhotos → ใช้รูปจากชีต Candidates แทน
  var photos = getConfig_(sh).photos;
  if (photos[cid] != null) { delete photos[cid]; setConfigValue_(sh, 'candidatePhotos', JSON.stringify(photos)); }
  // ชื่อในชีต Votes ให้ตรงกับชื่อใหม่
  if (cur.name !== fullName) {
    var last = sh.votes.getLastRow();
    if (last >= 2) {
      var ids = sh.votes.getRange(2, 5, last - 1, 2).getValues();
      for (var k = 0; k < ids.length; k++) if (String(ids[k][0]) === cid) sh.votes.getRange(k + 2, 6).setValue(safeCell_(fullName));
    }
  }
  logAction_(sh, by, 'แก้ไขผู้สมัคร', cur.no + '. ' + cur.name + ' → ' + no + '. ' + fullName + (photo !== cur.photo ? ' (เปลี่ยนรูป)' : ''));
  return null;
}

function adminData_(sh) {
  var cfg = getConfig_(sh);
  var votes = readVotes_(sh.votes);
  var counts = countVotes_(votes);
  var vl = readVoterLists_(sh.voters);
  return {
    ok: true,
    config: { votingClosed: cfg.votingClosed, allowSelfVote: cfg.allowSelfVote, showScores: cfg.showScores, oneVotePerDevice: cfg.oneVotePerDevice, photos: cfg.photos },
    candidates: publicCands_(sh),       // เฉพาะที่แสดงอยู่ (ใช้แทนรายการในหน้าเว็บ)
    hiddenCandidates: cands_(sh).filter(function (c) { return c.hidden; })
      .map(function (c) { var o = candOut_(c); o.count = counts[c.id] || 0; return o; }),
    voters: vl.visible,
    hiddenVoters: vl.hidden,
    votes: votes,
    alerts: readAlerts_(sh),
    results: tally_(sh, votes),
    votedKeys: votes.map(function (v) { return v.voterKey; }),
    totalVotes: votes.length,
    serverTime: new Date().toISOString()
  };
}
