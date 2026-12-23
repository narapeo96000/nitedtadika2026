// Run: node tests/auth_api_test.cjs — ใช้ชีตจำลองในหน่วยความจำ ไม่เรียก Google
// ไฟล์เดียวกันใช้ได้ทั้ง nitedopec2026 / nitedpondok2026 / nitedtadika2026
const assert = require('node:assert/strict');
const crypto = require('node:crypto');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const dir = path.join(__dirname, '../apps-script');
const source = ['auth.js', 'รหัส.js'].map(f => fs.readFileSync(path.join(dir, f), 'utf8')).join('\n');
assert(!/HtmlService\s*\./.test(source), 'HtmlService exposes every global function through google.script.run');
assert(!/admin123/.test(source), 'No default password in source');

const PUBLIC = {
  school: ['getPing', 'getSchoolListPublic', 'getStatsPublic', 'login', 'register'],
  pondok: ['getPondokList', 'getStatsPondok', 'login', 'register'],
  tadika: ['getStats', 'getTadikaList', 'login', 'register']
};
const SYSTEMS = {
  school: { data: 'DATA_SCHOOL', addr: 'ADDR_SCHOOL', first: 2, del: 'deleteSchoolEvaluation', save: 'saveSchoolEvaluation', who: 12,
    entity: 'schoolData', evals: 'getSchoolEvaluations', delAccess: 'admin', delPayload: (id, row) => ({ id, row }) },
  pondok: { data: 'DATA_PONDOK', addr: 'ADDR_PONDOK', first: 3, header: ['รหัส', 'ชื่อปอเนาะ', 'ที่อยู่', 'อำเภอ', 'ตำบล', 'โทรศัพท์', 'จำนวนบุคลากร', 'จำนวนผู้เรียน', 'จำนวนผู้เรียนต่างชาติ', 'พิกัด'], del: 'deletePondokEvaluation', save: 'savePondokEvaluation', who: 12,
    entity: 'pondokData', evals: 'getEvaluations', delAccess: 'user', delPayload: (id, row) => ({ id, row }) },
  tadika: { data: 'DATA_TADEKA', addr: 'ADDR_TADEKA', first: 6, del: 'deleteEvaluation', save: 'saveEvaluation', who: 12,
    entity: 'tadikaData', evals: 'getEvaluations', delAccess: 'user', delPayload: (id, row) => ({ centerId: id, row, type: 'ตาดีกา' }) }
};

class Sheet {
  constructor(name, rows = []) { this.name = name; this.rows = rows; }
  getName() { return this.name; }
  getLastRow() { return this.rows.length; }
  getLastColumn() { return Math.max(1, ...this.rows.map(r => r.length)); }
  getDataRange() { return this.getRange(1, 1, Math.max(1, this.rows.length), this.getLastColumn()); }
  static cell(v) { return typeof v === 'string' && v[0] === "'" ? v.slice(1) : v; }
  getRange(row, col, h = 1, w = 1) {
    const sheet = this;
    return {
      getValues: () => Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => (sheet.rows[row - 1 + i] || [])[col - 1 + j] ?? '')),
      getValue() { return this.getValues()[0][0]; },
      setValues(values) {
        values.forEach((r, i) => r.forEach((v, j) => {
          while (sheet.rows.length < row + i) sheet.rows.push([]);
          sheet.rows[row - 1 + i][col - 1 + j] = Sheet.cell(v);
        }));
        return this;
      },
      setValue(v) { return this.setValues([[v]]); }, setNumberFormat() { return this; },
      setFontWeight() { return this; }, setBackground() { return this; }
    };
  }
  appendRow(r) { this.raw = r; this.rows.push(r.map(Sheet.cell)); }
  deleteRow(n) { this.rows.splice(n - 1, 1); }
  setFrozenRows() {}
}

function setup() {
  const sheets = {}, cache = new Map();
  const signed = b => Array.from(b, x => (x > 127 ? x - 256 : x));
  const bytes = v => (typeof v === 'string' ? Buffer.from(v, 'utf8') : Buffer.from(v.map(x => x & 255)));
  const text = () => ({ setMimeType() { return this; } });
  const ctx = vm.createContext({
    console,
    SpreadsheetApp: { flush() {}, openById: () => ({
      getSheetByName: n => sheets[n] || null, insertSheet: n => (sheets[n] = new Sheet(n)) }) },
    CacheService: { getScriptCache: () => ({
      get: k => cache.get(k) ?? null, put: (k, v) => cache.set(k, v), remove: k => cache.delete(k) }) },
    LockService: { getScriptLock: () => ({ tryLock: () => true, waitLock() {}, releaseLock() {} }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: () => null }) },
    ContentService: { MimeType: { JSON: 'json', TEXT: 'text' }, createTextOutput: t => ({ ...text(), content: t }) },
    Utilities: {
      DigestAlgorithm: { SHA_256: 'sha256' }, Charset: { UTF_8: 'utf8' }, getUuid: () => crypto.randomUUID(),
      computeDigest: (_, v) => signed(crypto.createHash('sha256').update(bytes(v)).digest()),
      base64Encode: b => bytes(b).toString('base64'),
      newBlob: s => ({ getBytes: () => signed(Buffer.from(s, 'utf8')) }),
      formatDate: d => new Date(d).toISOString()
    }
  });
  vm.runInContext(source, ctx);
  const kind = ctx.saveSchoolEvaluation ? 'school' : ctx.savePondokEvaluation ? 'pondok' : 'tadika';
  const sys = SYSTEMS[kind];
  sheets.USERS = new Sheet('USERS', [
    ['Username', 'Password', 'ชื่อ-นามสกุล', 'เบอร์โทร', 'สถานะ', 'บทบาท', 'Full Name'],
    ['boss', 'boss-pass', 'หัวหน้า', '081', 'ใช้งาน', 'ผู้ดูแลระบบ'],
    ['staff', 12345678, 'ผู้นิเทศ', '082', 'ใช้งาน', 'ผู้ใช้'],
    ['newbie', 'new-pass', 'รอ', '083', 'รออนุมัติ', 'ผู้ใช้']
  ]);
  const headers = vm.runInContext('DATA_HEADERS', ctx);
  const record = id => { const r = Array(15).fill(''); r[0] = new Date(0); r[1] = id; r[2] = 'ชื่อ ' + id; r[11] = '{}'; return r; };
  sheets[sys.data] = new Sheet(sys.data, [[...headers], record('A'), record('B')]);
  sheets[sys.addr] = new Sheet(sys.addr, [...Array.from({ length: sys.first - 1 }, () => [...(sys.header || ['หัวตาราง'])]), ['A', 'เดิม A'], ['B', 'เดิม B']]);
  const call = (action, payload, token) =>
    JSON.parse(ctx.doPost({ postData: { contents: JSON.stringify({ action, payload, token }) } }).content);
  const login = (username, password) => call('login', { username, password });
  return { ctx, sheets, cache, kind, sys, call, login };
}

// --- ทุก action ที่ไม่ได้ตั้งใจเปิดสาธารณะต้องปฏิเสธคำขอที่ไม่มี token
{
  const { ctx, sheets, kind, call } = setup();
  const routes = ctx.apiRoutes_('');
  assert.deepEqual(Object.keys(routes).filter(a => routes[a].access === 'public').sort(), PUBLIC[kind]);
  const before = JSON.stringify(sheets);
  for (const action of Object.keys(routes).filter(a => routes[a].access !== 'public')) {
    for (const token of [undefined, '', 'boss', 'a'.repeat(72), { a: 1 }]) {
      assert.equal(call(action, { username: 'boss', admin: 'boss', id: 'A', row: 2 }, token).code, 'AUTH_REQUIRED', action);
    }
  }
  assert.equal(JSON.stringify(sheets), before, 'Rejected requests must not write anything');
  for (const action of ['constructor', '__proto__', 'migratePasswordHashes', 'getSystemSettings', '']) assert.equal(call(action).code, 'UNKNOWN_ACTION');
  for (const action of ['login', 'getUsers', 'getEvaluations']) {
    const out = ctx.doGet({ parameter: { action, payload: '{"username":"boss","password":"boss-pass"}' } }).content;
    assert(!/sessionToken|"success":true/.test(out), 'GET must stay public-read only');
  }
}

// --- บทบาท, ระงับบัญชี, เปลี่ยนรหัสผ่าน, ออกจากระบบ
{
  const { sheets, call, login } = setup();
  assert.equal(login('boss', 'wrong').success, false);
  assert.equal(login('newbie', 'new-pass').success, false, 'Pending account');
  const boss = login('boss', 'boss-pass').userData.sessionToken;
  const staff = login('staff', '12345678').userData.sessionToken;
  assert.equal(call('getUsers', { username: 'boss' }, staff).code, 'FORBIDDEN', 'Claiming another username must not help');
  assert.equal(call('setUserStatus', { admin: 'boss', username: 'newbie', status: 'ใช้งาน' }, staff).code, 'FORBIDDEN');
  const list = call('getUsers', {}, boss);
  assert.equal(list.data.length, 3);
  assert(!/boss-pass|12345678/.test(JSON.stringify(list)), 'User list must not contain passwords');
  assert.equal(call('setUserStatus', { username: 'staff', status: 'ระงับ' }, boss).success, true);
  assert.equal(call('getUsers', {}, staff).code, 'AUTH_REQUIRED', 'Suspension ends the session at once');
  if (sheets.logfile_opec) assert(!/12345678/.test(JSON.stringify(sheets.logfile_opec)), 'Backup log must not contain passwords');
  sheets.USERS.rows[1][1] = 'changed-pass';
  assert.equal(call('getUsers', {}, boss).code, 'AUTH_REQUIRED', 'Password change ends the session');
  const again = login('boss', 'changed-pass').userData.sessionToken;
  assert.equal(call('logout', {}, again).success, true);
  assert.equal(call('getUsers', {}, again).code, 'AUTH_REQUIRED');
}

// --- จำกัดการเดารหัสผ่าน
{
  const { login } = setup();
  for (let i = 0; i < 10; i++) login('boss', 'guess' + i);
  assert.equal(login('boss', 'boss-pass').code, 'LOGIN_LOCKED');
  assert.equal(login('staff', '12345678').success, true, 'Other accounts are unaffected');
}

// --- สมัครสมาชิก + การย้ายไปใช้ hash
{
  const { ctx, sheets, call, login } = setup();
  const reg = (username, password) => call('register', { username, password, fname: '=IMPORTXML("x")', tel: '0812345678', role: 'ผู้ดูแลระบบ' });
  assert.equal(reg('short', '1234').success, false);
  assert.equal(reg('BOSS', 'long-enough').success, false, 'Duplicate username');
  assert.equal(reg('early', 'long-enough').success, true);
  assert(sheets.USERS.raw.slice(0, 4).every(v => v[0] === "'"), 'User input is stored as text, never as a formula');
  assert.deepEqual(Array.from(sheets.USERS.rows.at(-1)).slice(4), ['รออนุมัติ', 'ผู้ใช้']);
  assert.equal(sheets.USERS.rows.at(-1)[1], 'long-enough', 'Hashing stays off until the migration, so systems not yet deployed keep working');

  sheets.logfile_opec = new Sheet('logfile_opec', [['h'], ['', '', 'USERS', 2, 'boss', '', '["boss","old-pass"]'], ['', '', 'DATA_SCHOOL', 2, 'A', '', '["x","A"]']]);
  ctx.console = { log() {} };
  ctx.migratePasswordHashes();
  const stored = sheets.USERS.rows.slice(1).map(r => r[1]);
  assert(stored.every(p => /^s2\$1000\$/.test(p)) && new Set(stored).size === stored.length);
  assert(!/old-pass/.test(JSON.stringify(sheets.logfile_opec)) && /\\"A\\"/.test(JSON.stringify(sheets.logfile_opec)));
  ctx.migratePasswordHashes();
  assert.deepEqual(sheets.USERS.rows.slice(1).map(r => r[1]), stored, 'Migration can be re-run');
  assert.equal(login('boss', 'boss-pass').success, true);
  assert.equal(login('staff', '12345678').success, true);
  assert.equal(login('boss', stored[0]).success, false, 'A leaked hash is not a password');
  assert.equal(reg('late', 'long-enough').success, true);
  assert.match(sheets.USERS.rows.at(-1)[1], /^s2\$/);
  sheets.USERS.rows[1][1] = 'reset-by-admin';
  const token = login('boss', 'reset-by-admin').userData.sessionToken;
  assert.match(sheets.USERS.rows[1][1], /^s2\$/, 'A reset password is hashed at next login');
  assert.equal(call('getUsers', {}, token).success, true);
}

// --- บันทึก/แก้ไข/ลบ: ใช้ชื่อจาก session และห้ามแตะแถวของสถานศึกษาอื่น
{
  const { sheets, sys, call, login } = setup();
  const staff = login('staff', '12345678').userData.sessionToken;
  const boss = login('boss', 'boss-pass').userData.sessionToken;
  const data = sheets[sys.data], addr = sheets[sys.addr];
  const save = (extra, entity) => call(sys.save, { supervisor: 'ปลอมชื่อ', evalData: { formType: 'x', level: 'ดี' }, [sys.entity]: { id: 'A', name: 'ใหม่', ...entity }, ...extra }, staff);
  assert.equal(save({}).success, true);
  assert.match(data.rows.at(-1)[sys.who], /^ผู้นิเทศ/);
  assert(!JSON.stringify(data).includes('ปลอมชื่อ'));
  const snapshot = JSON.stringify([data, addr]);
  assert.equal(save({ editRow: 3 }).success, false, 'Row 3 belongs to B');
  assert.equal(save({ editRow: 1 }).success, false);
  assert.equal(JSON.stringify([data, addr]), snapshot);
  save({ editRow: 2 }, { row: sys.first + 1 }); // แถวทะเบียนเป็นของ B
  assert.equal(addr.rows[sys.first][1], 'เดิม B', 'Address row of another institution is untouched');
  assert.equal(save({ editRow: 2 }, { row: sys.first }).success, true);

  assert.equal(call(sys.evals, 'A', staff).success, true);
  const del = (id, row, token) => call(sys.del, sys.delPayload(id, row), token);
  const count = data.rows.length;
  if (sys.delAccess === 'admin') assert.equal(del('A', 2, staff).code, 'FORBIDDEN');
  assert.equal(del('A', 3, boss).success, false, 'Row and institution must match');
  assert.equal(del('', 2, boss).success, false);
  assert.equal(data.rows.length, count);
  assert.equal(del('A', 2, sys.delAccess === 'admin' ? boss : staff).success, true);
  assert.equal(data.rows.length, count - 1);
}

// --- ไฟล์หลักฐาน (เฉพาะระบบเอกชน)
{
  const { ctx, kind } = setup();
  if (kind === 'school') {
    const files = [];
    const it = list => { let i = 0; return { hasNext: () => i < list.length, next: () => list[i++] }; };
    const file = (id, description) => ({ id, trashed: false, getId: () => id, getDescription: () => description, setTrashed() { this.trashed = true; } });
    files.push(file('f1', 'uploader:staff'), file('f2', 'uploader:other'), file('f3', null));
    ctx.DriveApp = { getFolderById: () => ({ getFoldersByName: id => it(id === 'A' ? [{ getFiles: () => it(files) }] : []) }) };
    const staff = { username: 'staff', role: 'ผู้ใช้' }, boss = { username: 'boss', role: 'ผู้ดูแลระบบ' };
    assert.equal(ctx.deleteUpload({ id: 'f2', schoolId: 'A' }, staff).success, false);
    assert.equal(ctx.deleteUpload({ id: 'f3', schoolId: 'A' }, staff).success, false);
    assert.equal(ctx.deleteUpload({ id: 'f1', schoolId: 'B' }, boss).success, false, 'File must be inside the named school folder');
    assert.equal(ctx.deleteUpload({ id: 'outside', schoolId: 'A' }, boss).success, false, 'Other Drive files are out of reach');
    assert(files.every(f => !f.trashed));
    assert.equal(ctx.deleteUpload({ id: 'f1', schoolId: 'A' }, staff).success, true);
    assert.equal(ctx.deleteUpload({ id: 'f3', schoolId: 'A' }, boss).success, true);
  }
}
console.log('PASS: auth gate, roles, sessions, lockout, password hashing, row ownership, uploads');
