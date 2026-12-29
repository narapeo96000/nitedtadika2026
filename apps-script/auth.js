// ============================================================
// auth.js — ยืนยันตัวตนและสิทธิ์ของ API
// ใช้ไฟล์เดียวกันทุกตัวอักษรใน nitedopec2026 / nitedpondok2026 / nitedtadika2026
// เพราะทั้งสามระบบใช้ชีต USERS ร่วมกัน: แก้ที่ใดต้องคัดลอกไปอีกสองที่
//
// รหัสผ่าน: รองรับทั้งข้อความเดิมและ hash (s2$รอบ$salt$hash)
//   จะเริ่มเขียน hash ก็ต่อเมื่อชีต USERS มี hash อยู่แล้วอย่างน้อย 1 บัญชี
//   ซึ่งเกิดจากการรัน migratePasswordHashes() ใน Apps Script Editor
//   ต้อง deploy ครบทั้งสามระบบก่อนรัน มิฉะนั้นระบบที่ยังเป็นโค้ดเก่าจะ login ไม่ได้
// รีเซ็ตรหัสผ่าน: ผู้ดูแลพิมพ์รหัสใหม่ทับในคอลัมน์ Password ได้เลย
//   ระบบจะแปลงเป็น hash เองเมื่อผู้ใช้ login ครั้งถัดไป และ session เดิมจะใช้ไม่ได้ทันที
// ============================================================
const USERS_HEADERS = ['Username','Password','ชื่อ-นามสกุล','เบอร์โทร','สถานะ','บทบาท'];
const ROLE_ADMIN = 'ผู้ดูแลระบบ';
const ROLE_USER = 'ผู้ใช้';
const STATUS_ACTIVE = 'ใช้งาน';
const STATUS_PENDING = 'รออนุมัติ';
const STATUS_SUSPENDED = 'ระงับ';
const SESSION_PREFIX = 'reportSession:';
const SESSION_SECONDS = 21600; // 6 ชั่วโมงนับจากการใช้งานล่าสุด (เพดานของ CacheService)
const LOGIN_MAX_FAILS = 10;
const LOGIN_LOCK_SECONDS = 300;
const PASSWORD_ITERATIONS = 1000;
const PASSWORD_MIN_LENGTH = 8;
const PASSWORD_HASH_RE = /^s2\$(\d{1,6})\$([A-Za-z0-9-]+)\$([A-Za-z0-9+\/=]+)$/;

// ---------- จุดตรวจสิทธิ์กลาง ----------
// routes: { ชื่อ action: { access: 'public' | 'user' | 'admin', run: (payload, user) => ผลลัพธ์ } }
// action ที่ไม่ระบุ access จะต้อง login เสมอ
function dispatchSecure_(routes, action, payload, token) {
  action = String(action || '').trim();
  if (!Object.prototype.hasOwnProperty.call(routes, action)) {
    return { success: false, code: 'UNKNOWN_ACTION', message: 'ไม่รองรับ action: ' + action.slice(0, 60) };
  }
  const route = routes[action];
  if (route.access === 'public') return route.run(payload, null);

  const user = getSessionUser_(token);
  if (!user) return { success: false, code: 'AUTH_REQUIRED', message: 'หมดเวลาเข้าสู่ระบบ กรุณาเข้าสู่ระบบใหม่ (หากยังพบข้อความนี้ให้รีเฟรชหน้าเว็บ)' };
  if (route.access === 'admin' && user.role !== ROLE_ADMIN) {
    return { success: false, code: 'FORBIDDEN', message: 'ไม่มีสิทธิ์ใช้งาน (เฉพาะผู้ดูแลระบบ)' };
  }
  return route.run(payload, user);
}

// ---------- ชีต USERS ----------
// ไม่สร้างบัญชี admin ให้อัตโนมัติอีก เพราะรหัสเริ่มต้นเคยเผยแพร่ในโค้ดสาธารณะ
function ensureUsersSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName('USERS');
  if (!sheet) sheet = ss.insertSheet('USERS');
  const head = sheet.getRange(1, 1, 1, USERS_HEADERS.length).getValues()[0];
  if (String(head[0]).trim() !== 'Username' || String(head[4] || '').trim() !== 'สถานะ') {
    sheet.getRange(1, 1, 1, USERS_HEADERS.length).setValues([USERS_HEADERS]);
  }
  return sheet;
}

function readUserRow_(row, rowNumber) {
  const username = String(row[0]).trim();
  return {
    rowNumber: rowNumber,
    username: username,
    stored: String(row[1]).trim(),
    fname: String(row[2] || ''),
    tel: String(row[3] || ''),
    status: String(row[4] || '').trim() || STATUS_ACTIVE,
    role: String(row[5] || '').trim() || (username.toLowerCase() === 'admin' ? ROLE_ADMIN : ROLE_USER)
  };
}

function readUsers_(sheet) {
  return sheet.getDataRange().getValues()
    .map((row, i) => readUserRow_(row, i + 1))
    .filter(u => u.rowNumber > 1 && u.username !== '');
}

// ---------- รหัสผ่าน ----------
function sha256Base64_(text) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, text, Utilities.Charset.UTF_8));
}

function derivePassword_(password, salt, iterations) {
  const secret = Utilities.newBlob(password).getBytes();
  let digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + ':' + password, Utilities.Charset.UTF_8);
  for (let i = 1; i < iterations; i++) {
    digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, digest.concat(secret));
  }
  return Utilities.base64Encode(digest);
}

function hashPassword_(password) {
  const salt = Utilities.getUuid();
  return 's2$' + PASSWORD_ITERATIONS + '$' + salt + '$' + derivePassword_(password, salt, PASSWORD_ITERATIONS);
}

function verifyPassword_(password, stored) {
  if (!password || !stored) return false;
  const parts = stored.match(PASSWORD_HASH_RE);
  if (parts) return derivePassword_(password, parts[2], Number(parts[1])) === parts[3];
  return password === stored;
}

function isHashModeOn_(users) { return users.some(u => PASSWORD_HASH_RE.test(u.stored)); }

// บังคับให้ Sheets เก็บเป็นข้อความ: กันสูตรจากผู้สมัคร และรักษาเลข 0 นำหน้า
function asText_(value) { return "'" + String(value); }

// ---------- Session ----------
function createSession_(user) {
  const token = Utilities.getUuid() + Utilities.getUuid();
  CacheService.getScriptCache().put(SESSION_PREFIX + token,
    JSON.stringify({ username: user.username, role: user.role, mark: sha256Base64_(user.stored) }), SESSION_SECONDS);
  return token;
}

// อ่านสถานะ/บทบาทจากชีตทุกครั้ง การระงับบัญชีหรือเปลี่ยนรหัสผ่านจึงมีผลทันที
function getSessionUser_(token) {
  token = String(token || '').trim();
  if (!/^[a-f0-9-]{72}$/i.test(token)) return null;
  const cache = CacheService.getScriptCache();
  const raw = cache.get(SESSION_PREFIX + token);
  if (!raw) return null;
  let session;
  try { session = JSON.parse(raw); } catch (e) { return null; }
  const user = readUsers_(ensureUsersSheet()).find(u => u.username === session.username);
  if (!user || user.status !== STATUS_ACTIVE || sha256Base64_(user.stored) !== session.mark) {
    cache.remove(SESSION_PREFIX + token);
    return null;
  }
  cache.put(SESSION_PREFIX + token, raw, SESSION_SECONDS);
  return { username: user.username, fname: user.fname, role: user.role };
}

function logoutUser_(token) {
  token = String(token || '').trim();
  if (/^[a-f0-9-]{72}$/i.test(token)) CacheService.getScriptCache().remove(SESSION_PREFIX + token);
  return { success: true };
}

// ---------- Login / สมัครสมาชิก ----------
function loginUser(data) {
  data = data || {};
  const username = String(data.username || '').trim();
  const password = String(data.password || '').trim();
  const failed = { success: false, message: 'Username หรือ Password ไม่ถูกต้อง' };
  if (!username || !password || password.length > 200) return failed;

  const cache = CacheService.getScriptCache();
  const failKey = 'loginFail:' + sha256Base64_(username.toLowerCase());
  const fails = Number(cache.get(failKey)) || 0;
  if (fails >= LOGIN_MAX_FAILS) {
    return { success: false, code: 'LOGIN_LOCKED', message: 'ใส่รหัสผ่านผิดหลายครั้ง กรุณารอ 5 นาทีแล้วลองใหม่' };
  }

  const sheet = ensureUsersSheet();
  const users = readUsers_(sheet);
  const user = users.find(u => u.username === username);
  if (!user || !verifyPassword_(password, user.stored)) {
    cache.put(failKey, String(fails + 1), LOGIN_LOCK_SECONDS);
    return failed;
  }
  cache.remove(failKey);

  if (user.status === STATUS_PENDING) return { success: false, message: 'บัญชีของคุณยังรอการอนุมัติจากผู้ดูแลระบบ กรุณารอการอนุมัติก่อนเข้าใช้งาน' };
  if (user.status !== STATUS_ACTIVE) return { success: false, message: 'บัญชีของคุณถูกระงับการใช้งาน กรุณาติดต่อผู้ดูแลระบบ' };

  if (!PASSWORD_HASH_RE.test(user.stored) && isHashModeOn_(users)) {
    user.stored = hashPassword_(password);
    sheet.getRange(user.rowNumber, 2).setValue(user.stored);
  }
  const token = createSession_(user);
  return {
    success: true,
    userData: {
      username: user.username, fname: user.fname, tel: user.tel, role: user.role, status: user.status,
      sessionToken: token,
      addPondokToken: token // ชื่อเดิมที่หน้าเว็บปอเนาะใช้
    }
  };
}

function registerUser(data) {
  data = data || {};
  const username = String(data.username || '').trim();
  const password = String(data.password || '').trim();
  const fname = String(data.fname || '').trim();
  const tel = String(data.tel || '').trim();
  if (!username || !password || !fname) return { success: false, message: 'กรอกข้อมูลไม่ครบถ้วน (ต้องมี Username, Password และชื่อ-นามสกุล)' };
  if (username.length > 50 || fname.length > 150 || tel.length > 40 || password.length > 200) return { success: false, message: 'ข้อมูลยาวเกินกำหนด' };
  if (password.length < PASSWORD_MIN_LENGTH) return { success: false, message: 'รหัสผ่านต้องมีอย่างน้อย ' + PASSWORD_MIN_LENGTH + ' ตัวอักษร' };
  if (/^s2\$/.test(password)) return { success: false, message: 'รูปแบบรหัสผ่านนี้ใช้ไม่ได้ กรุณาตั้งใหม่' };

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return { success: false, message: 'มีผู้สมัครพร้อมกันหลายคน กรุณาลองใหม่' };
  try {
    const sheet = ensureUsersSheet();
    const users = readUsers_(sheet);
    if (users.some(u => u.username.toLowerCase() === username.toLowerCase())) {
      return { success: false, message: 'Username นี้ถูกใช้งานแล้ว กรุณาใช้ชื่ออื่น' };
    }
    const stored = isHashModeOn_(users) ? hashPassword_(password) : password;
    sheet.appendRow([asText_(username), asText_(stored), asText_(fname), asText_(tel), STATUS_PENDING, ROLE_USER]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return { success: true, message: 'สมัครสมาชิกเรียบร้อย! บัญชีของคุณรอการอนุมัติจากผู้ดูแลระบบ' };
}

// ---------- จัดการผู้ใช้ (dispatchSecure_ ตรวจสิทธิ์ผู้ดูแลก่อนเรียก) ----------
function listUsers_() {
  return {
    success: true,
    data: readUsers_(ensureUsersSheet()).map(u => ({
      row: u.rowNumber, username: u.username, fname: u.fname, tel: u.tel, status: u.status, role: u.role
    }))
  };
}

// backup: (sheet, rowNumber, username) => void ถ้า throw จะยกเลิกการแก้ไข
function changeUserStatus_(data, backup) {
  const target = String(data && data.username || '').trim();
  const status = String(data && data.status || '').trim();
  if (status !== STATUS_ACTIVE && status !== STATUS_SUSPENDED) return { success: false, message: 'สถานะไม่ถูกต้อง' };
  const sheet = ensureUsersSheet();
  const user = readUsers_(sheet).find(u => u.username === target);
  if (!user) return { success: false, message: 'ไม่พบบัญชีผู้ใช้นี้' };
  if (backup) {
    try { backup(sheet, user.rowNumber, target); } catch (e) {
      return { success: false, message: 'สำรองข้อมูลก่อนแก้ไขสถานะไม่สำเร็จ จึงยกเลิกการแก้ไข: ' + e.message };
    }
  }
  sheet.getRange(user.rowNumber, 5).setValue(status);
  return { success: true, message: (status === STATUS_ACTIVE ? '✅ เปิดใช้งาน' : '⛔ ระงับ') + 'บัญชี "' + target + '" เรียบร้อย' };
}

// ---------- ตัวช่วยตรวจแถวก่อนเขียน/ลบ ----------
function supervisorLabel_(user) { return (user.fname || user.username) + ' (' + user.username + ')'; }

// เลขแถวมาจากหน้าเว็บ จึงต้องยืนยันว่าแถวนั้นยังเป็นของรหัสสถานศึกษาที่ระบุ
function rowMatchesId_(sheet, row, column, id, firstRow) {
  row = Number(row);
  id = String(id == null ? '' : id).trim();
  return !!sheet && !!id && Number.isInteger(row) && row >= firstRow && row <= sheet.getLastRow() &&
    String(sheet.getRange(row, column).getValue()).trim() === id;
}

// ---------- เขียนข้อมูลอย่างปลอดภัย (บันทึก/แก้ไข/ลบ/แก้ทะเบียน) ----------
const RECORD_GONE = { success: false, code: 'RECORD_CHANGED', message: 'ไม่พบรายการนี้ในตำแหน่งเดิม อาจถูกลบหรือแก้ไขไปแล้ว กรุณาโหลดประวัติใหม่' };
const NOT_OWNER = { success: false, code: 'NOT_OWNER', message: 'แก้ไขหรือลบได้เฉพาะผู้บันทึกรายการนี้หรือผู้ดูแลระบบ' };
const SAME_CONTENT_SECONDS = 600; // เนื้อหาเดิมทุกตัวอักษรจากคนเดิมภายในเวลานี้ ถือเป็นการกดซ้ำ

function serverError_(error) {
  console.error(error && error.stack || String(error));
  return { success: false, code: 'SERVER_ERROR', message: 'ระบบขัดข้องชั่วคราว กรุณาลองใหม่ หากยังพบปัญหาให้แจ้งผู้ดูแลระบบ' };
}

// ให้เขียนชีตทีละคำขอ เลขแถวที่ตรวจแล้วจึงไม่เลื่อนระหว่างเขียน
function withWriteLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { success: false, code: 'BUSY', message: 'มีผู้ใช้อื่นกำลังบันทึกข้อมูล กรุณาลองอีกครั้ง' };
  try {
    const result = fn();
    SpreadsheetApp.flush();
    return result;
  } finally {
    lock.releaseLock();
  }
}

// แถวทะเบียนของรหัสนี้ (0 = ไม่มี) ใช้เลขแถวจากหน้าเว็บก่อนถ้ายังตรง เพราะทะเบียนอาจมีรหัสซ้ำ
function findIdRow_(sheet, column, firstRow, id, hintRow) {
  id = String(id == null ? '' : id).trim();
  if (!sheet || !id || sheet.getLastRow() < firstRow) return 0;
  if (hintRow && rowMatchesId_(sheet, hintRow, column, id, firstRow)) return Number(hintRow);
  const ids = sheet.getRange(firstRow, column, sheet.getLastRow() - firstRow + 1, 1).getValues();
  const index = ids.findIndex(r => String(r[0]).trim() === id);
  return index < 0 ? 0 : index + firstRow;
}

// แถวผลนิเทศระบุด้วยรหัส + เวลาบันทึก (คอลัมน์ A,B) เลขแถวเป็นเพียงจุดเริ่มค้นหา เพราะเลื่อนได้เมื่อมีการลบ
function findRecordRow_(sheet, id, row, timestamp) {
  id = String(id == null ? '' : id).trim();
  if (!sheet || !id || timestamp === undefined || timestamp === null || sheet.getLastRow() < 2) return 0;
  timestamp = String(timestamp).trim();
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 2).getValues();
  const matches = r => !!r && String(r[1]).trim() === id && formatDate(r[0]) === timestamp;
  if (matches(rows[Number(row) - 2])) return Number(row);
  if (!timestamp) return 0;
  const found = rows.map((r, i) => matches(r) ? i + 2 : 0).filter(Boolean);
  return found.length === 1 ? found[0] : 0;
}

function parseDetails_(json) {
  try { return JSON.parse(json || '{}') || {}; } catch (e) { return {}; }
}

// ผู้บันทึก = _meta.owner ส่วนข้อมูลเดิมที่ไม่มีให้เทียบชื่อผู้นิเทศ
function canEditRecord_(user, supervisor, details) {
  if (!user) return false;
  if (user.role === ROLE_ADMIN) return true;
  const meta = details && details._meta;
  if (meta && meta.owner) return meta.owner === user.username;
  // บันทึกเดิมเก็บเพียงชื่อที่แสดง ซึ่งบัญชีอำเภอเคยเปลี่ยนจาก "อำเภอX" เป็น "ผู้ใช้ อ.X"
  // จึงเทียบกับ username ด้วย (ยุบสระอุซ้ำที่เคยพิมพ์เกิน)
  const clean = v => String(v || '').trim().replace(/\u0E38{2,}/g, '\u0E38');
  const name = clean(supervisor), username = clean(user.username);
  if (!name) return false;
  return [user.fname, username, 'อำเภอ' + username].some(v => clean(v) === name) || name.endsWith(' (' + username + ')');
}

// หาแถวที่คำขอนี้เคยบันทึกสำเร็จแล้ว (หน้าเว็บไม่ได้รับคำตอบจึงส่งซ้ำ)
// คืน null หรือ { row, same } — same = เนื้อหาเหมือนเดิม ไม่ต้องเขียนอีก
function findSavedRow_(sheet, id, user, requestId, details, detailsColumn, formType) {
  if (sheet.getLastRow() < 2) return null;
  const content = JSON.stringify(Object.assign({}, details, { _meta: undefined }));
  const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, detailsColumn).getValues();
  const now = Date.now();
  for (let i = rows.length - 1; i >= 0; i--) {
    const r = rows[i];
    if (String(r[1]).trim() !== id) continue;
    const saved = parseDetails_(r[detailsColumn - 1]);
    const meta = saved._meta || {};
    if (meta.owner !== user.username) continue;
    const same = JSON.stringify(Object.assign({}, saved, { _meta: undefined })) === content &&
      (formType === undefined || String(r[3]) === String(formType));
    if (requestId && meta.requestId === requestId) return { row: i + 2, same: same };
    if (same && !meta.editedAt && now - new Date(r[0]).getTime() < SAME_CONTENT_SECONDS * 1000) return { row: i + 2, same: true };
  }
  return null;
}

function requestIdOf_(payload) {
  const id = String(payload && payload.requestId || '');
  return /^[A-Za-z0-9-]{8,64}$/.test(id) ? id : '';
}

// ข้อความที่จะลงเซลล์: ห้ามกลายเป็นสูตร วันที่ หรือทำเลข 0 นำหน้าหาย
function cellText_(value) {
  const text = String(value == null ? '' : value).trim();
  return text === '' ? '' : asText_(text);
}

// รหัสในแถวผลนิเทศใช้ชนิดเดียวกับทะเบียน (ตัวเลข/ข้อความ) เพื่อให้สูตรในชีตที่อ้างรหัสยังตรงกัน
function registerId_(sheet, row, column) {
  const id = sheet.getRange(row, column).getValue();
  return typeof id === 'number' ? id : cellText_(id);
}

// '' = ไม่ได้กรอก, NaN = ไม่ถูกต้อง
function numberIn_(value, max) {
  const text = String(value == null ? '' : value).replace(/,/g, '').trim();
  if (text === '') return '';
  const n = Number(text);
  return Number.isFinite(n) && n >= 0 && n <= max ? n : NaN;
}

// ตรวจผลประเมินและคิดระดับจากร้อยละที่เซิร์ฟเวอร์ คืน { error } หรือ { scores, total, pct, level }
function checkScores_(e, scoreKeys) {
  if (!String(e.formType || '').trim()) return { error: 'ไม่พบแบบหรือครั้งที่นิเทศ กรุณาเลือกก่อนบันทึก' };
  const scores = scoreKeys.map(key => numberIn_(e[key], 1000));
  const total = numberIn_(e.totalScore, 1000), pct = numberIn_(e.pct, 100);
  if (scores.concat(total, pct).some(n => typeof n === 'number' && isNaN(n))) return { error: 'คะแนนหรือร้อยละไม่ถูกต้อง (ร้อยละต้องอยู่ระหว่าง 0-100)' };
  const unscored = ['ไม่ประเมิน', 'ยังไม่กรอก', 'ไม่นำมาพิจารณา'];
  const level = unscored.indexOf(e.level) >= 0 && !pct ? e.level
    : pct === '' ? '' : pct >= 80 ? 'ดีมาก' : pct >= 60 ? 'ดี' : pct >= 40 ? 'พอใช้' : 'ต้องปรับปรุง';
  return { scores: scores, total: total, pct: pct, level: level };
}

function detailsTooLong_(json) {
  return json.length > 49000 ? 'ข้อความที่กรอกยาวเกินที่ระบบเก็บได้ในหนึ่งรายการ กรุณาย่อข้อความ' : '';
}

// คืนข้อความผิดพลาด หรือ '' เมื่อใช้ได้
function visitDateError_(value) {
  const m = String(value || '').match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return 'กรุณาระบุวันที่นิเทศ';
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3])));
  if (d.getUTCMonth() !== Number(m[2]) - 1 || Number(m[1]) < 2020) return 'วันที่นิเทศไม่ถูกต้อง';
  if (Number(m[1]) > 2500) return 'ปีของวันที่นิเทศต้องเป็น ค.ศ.';
  const today = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd').slice(0, 10);
  return m[0] > today ? 'วันที่นิเทศต้องไม่เป็นวันในอนาคต' : '';
}

// แก้ทะเบียนเฉพาะช่องที่ผู้ใช้เปลี่ยนจริง (เทียบกับค่าที่หน้าเว็บโหลดไว้ใน base) จึงไม่ทับงานของคนอื่น
// ไม่มี base (หน้าเว็บรุ่นเก่า): ไม่ยอมให้ค่าว่างลบข้อมูลเดิม
// columns: { ช่อง: เลขคอลัมน์ }, numeric: ช่องที่เป็นจำนวน, คืน { error } หรือ { cells: [[คอลัมน์, ค่า]] }
function registerChanges_(sheet, row, columns, numeric, next, base) {
  const text = v => String(v == null ? '' : v).trim();
  const width = Math.max.apply(null, Object.keys(columns).map(k => columns[k]));
  const current = sheet.getRange(row, 1, 1, width).getValues()[0];
  const cells = [];
  for (const key of Object.keys(columns)) {
    if (next[key] === undefined) continue;
    const value = text(next[key]);
    if (value === text(current[columns[key] - 1])) continue;
    if (base ? base[key] === undefined || value === text(base[key]) : value === '') continue;
    if (key === 'name' && !value) return { error: 'ชื่อสถานศึกษาต้องไม่ว่าง' };
    if (value.length > 500) return { error: 'ข้อมูลสถานศึกษายาวเกินกำหนด' };
    if (numeric.indexOf(key) >= 0) {
      const n = numberIn_(value, 1000000);
      if (typeof n === 'number' && isNaN(n)) return { error: 'จำนวนคนต้องเป็นตัวเลขตั้งแต่ 0 ขึ้นไป' };
      cells.push([columns[key], n]);
    } else cells.push([columns[key], cellText_(value)]);
  }
  return { cells: cells };
}

function writeCells_(sheet, row, cells) {
  cells.forEach(cell => sheet.getRange(row, cell[0]).setValue(cell[1]));
}

// ---------- รันจาก Apps Script Editor เท่านั้น ----------
// รันครั้งเดียวจากระบบใดก็ได้ หลัง deploy ครบทั้งสามระบบ (รันซ้ำได้ ไม่ hash ซ้อน)
// 1) แปลงรหัสผ่านข้อความทั้งหมดเป็น hash  2) ลบรหัสผ่านที่ค้างใน logfile_opec
function migratePasswordHashes() {
  const started = Date.now();
  const sheet = ensureUsersSheet();
  let hashed = 0, scrubbed = 0;
  readUsers_(sheet).forEach(u => {
    if (!u.stored || PASSWORD_HASH_RE.test(u.stored)) return;
    sheet.getRange(u.rowNumber, 2).setValue(hashPassword_(u.stored));
    hashed++;
  });
  const log = SpreadsheetApp.openById(SHEET_ID).getSheetByName('logfile_opec');
  if (log && log.getLastRow() >= 2) {
    log.getRange(2, 1, log.getLastRow() - 1, 7).getValues().forEach((row, i) => {
      if (String(row[2]).trim() !== 'USERS') return;
      let before;
      try { before = JSON.parse(row[6]); } catch (e) { return; }
      if (!Array.isArray(before) || before[1] === '[REDACTED]') return;
      before[1] = '[REDACTED]';
      log.getRange(i + 2, 7).setValue(JSON.stringify(before));
      scrubbed++;
    });
  }
  const summary = 'hash แล้ว ' + hashed + ' บัญชี, ลบรหัสผ่านใน log ' + scrubbed + ' แถว, ใช้เวลา ' + (Date.now() - started) + ' ms';
  console.log(summary);
  return summary;
}
