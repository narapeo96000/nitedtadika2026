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
