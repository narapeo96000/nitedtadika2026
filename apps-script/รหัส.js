const SHEET_ID = '1qk9eLhwKgPvh2fLwWNSthV4JKyDkJGqJojhLDus5460';
// ชื่อชีตตาม Google Sheets: แยกข้อมูลตามประเภทศูนย์
const SHEET_DATA_TADEKA = 'DATA_TADEKA';
const SHEET_ADDR_TADEKA  = 'ADDR_TADEKA';
const SHEET_DATA_PONDOK = 'DATA_PONDOK';
const SHEET_ADDR_PONDOK = 'ADDR_PONDOK';
const SHEET_USERS = 'USERS';
const SHEET_LOGFILE_TADEKA = 'logfile_tadika';
const TYPE_TADEKA = 'ตาดีกา';
const TYPE_PONDOK = 'ปอเนาะ';
const ADDR_SHEETS = [
  { name: SHEET_ADDR_TADEKA, type: TYPE_TADEKA, startRow: 6 },
  { name: SHEET_ADDR_PONDOK, type: TYPE_PONDOK, startRow: 3 }
];
const DATA_SHEETS = [
  { name: SHEET_DATA_TADEKA, type: TYPE_TADEKA },
  { name: SHEET_DATA_PONDOK, type: TYPE_PONDOK }
];
function getAddrSheet(type) { return type === TYPE_PONDOK ? SHEET_ADDR_PONDOK : SHEET_ADDR_TADEKA; }
function getDataSheet(type) { return type === TYPE_PONDOK ? SHEET_DATA_PONDOK : SHEET_DATA_TADEKA; }

// โครงสร้างใหม่ของชีต DATA (15 คอลัมน์ รองรับการประเมิน 4 ด้าน + สรุป)
const DATA_HEADERS = ['Timestamp', 'ID ศูนย์', 'ชื่อศูนย์', 'ประเภทการประเมิน', 'คะแนนแบบ1', 'คะแนนแบบ2', 'คะแนนแบบ3', 'คะแนนแบบ4', 'รวม/150', 'ร้อยละ', 'ระดับ', 'รายละเอียด', 'ผู้นิเทศ', 'ผู้แก้ไขล่าสุด', 'แก้ไขครั้งล่าสุด'];

// ตอบเป็นข้อความเท่านั้น ห้ามกลับไปใช้ HtmlService: หน้า HTML ของ Apps Script เปิดให้ผู้เข้าชม
// เรียกฟังก์ชันใดก็ได้ในโปรเจกต์ผ่าน google.script.run โดยไม่ผ่านการตรวจสิทธิ์ใน doPost
function doGet(e) {
  // GET API สำหรับข้อมูลอ่านอย่างเดียว: /exec?action=getTadikaList
  if (e && e.parameter && e.parameter.action) {
    try {
      const action = String(e.parameter.action || '').trim();
      // GET เปิดเฉพาะข้อมูลสาธารณะ (รหัสผ่านและ token ห้ามอยู่ใน URL)
      if (['getTadikaList', 'getStats'].indexOf(action) < 0) {
        return jsonResponse({ success: false, message: 'GET รองรับเฉพาะข้อมูลสาธารณะ' });
      }
      return jsonResponse(routeAction(action, {}, ''));
    } catch (error) {
      return jsonResponse(serverError_(error));
    }
  }

  return ContentService.createTextOutput('API ระบบนิเทศออนไลน์ตาดีกา จังหวัดนราธิวาส')
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    const req = JSON.parse(e.postData.contents);
    return jsonResponse(routeAction(req.action, req.payload, req.token));
  } catch (error) {
    return jsonResponse(serverError_(error));
  }
}

function jsonResponse(value) {
  return ContentService.createTextOutput(JSON.stringify(value || { success: false, message: 'ไม่พบผลลัพธ์' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// จุดรวม routing เดียวกันสำหรับ GET และ POST เพื่อป้องกันพฤติกรรมของ API ไม่ตรงกัน
function routeAction(action, payload, token) {
  if (action === 'logout') return logoutUser_(token);
  return dispatchSecure_(apiRoutes_(token), action, payload, token);
}

// สิทธิ์ของแต่ละ action (ตรวจใน auth.js) — เพิ่ม action ใหม่ต้องระบุ access เสมอ
function apiRoutes_(token) {
  // ฟังก์ชันกลุ่มรายงาน/เพิ่มศูนย์ตรวจ sessionToken ใน payload ซ้ำอีกชั้น
  const withToken = p => Object.assign({}, p, { sessionToken: token });
  return {
    login: { access: 'public', run: p => loginUser(p) },
    register: { access: 'public', run: p => registerUser(p) },
    getTadikaList: { access: 'public', run: () => getTadikaList(true) },
    getStats: { access: 'public', run: () => getStats() },

    getTadikaData: { access: 'user', run: p => getTadikaData(p) },
    getEvaluations: { access: 'user', run: (p, user) => getEvaluations(p, user) },
    addTadika: { access: 'user', run: p => withWriteLock_(() => addTadika(withToken(p))) },
    deleteEvaluation: { access: 'user', run: (p, user) => withWriteLock_(() => deleteEvaluation(p || {}, user)) },
    getReportEvaluations: { access: 'user', run: p => getReportEvaluations(withToken(p)) },
    generateReportAI: { access: 'user', run: p => generateReportAI(withToken(p)) },
    saveEvaluation: { access: 'user', run: (p, user) => withWriteLock_(() => saveEvaluation(p || {}, user)) },
    savePin: { access: 'user', run: p => withWriteLock_(() => savePin(p || {})) },
    chat: { access: 'user', run: p => processChatbot(p) },

    getUsers: { access: 'admin', run: () => listUsers_() },
    setUserStatus: { access: 'admin', run: p => changeUserStatus_(p) }
  };
}


// --- ดึงรายชื่อศูนย์ตาดีกา/ศอม. จาก ADDR_TADEKA เท่านั้น ---
// isPublic: ตัดชื่อ วุฒิการศึกษา และเบอร์โทรของประธานศูนย์ออก (ผู้ที่เข้าสู่ระบบดูได้จาก getTadikaData)
function getTadikaList(isPublic) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_ADDR_TADEKA);
  const list = [];
  const startRow = 6;
  if(!sheet) return {success: true, data: list};

  const lastRow = sheet.getLastRow();
  if(lastRow < startRow) return {success: true, data: list};

  const rows = sheet.getRange(startRow, 1, lastRow - startRow + 1, 22).getValues();
  for(let i = 0; i < rows.length; i++) {
    if(rows[i][0] == "") continue;
    const personal = isPublic ? {} : { head: rows[i][4], generalEducation: rows[i][5], religiousEducation: rows[i][6], phone: rows[i][12] };
    list.push({ ...personal, id: rows[i][0], type: TYPE_TADEKA, status: rows[i][1], name: rows[i][3], mosque: rows[i][2],
      foundedDate: rows[i][7], regNum: rows[i][8], size: rows[i][13], teachers: { male: rows[i][14], female: rows[i][15], total: rows[i][16] },
      students: { male: rows[i][17], female: rows[i][18], total: rows[i][19] }, foreignStudents: '',
      address: rows[i][9], subdist: rows[i][10], dist: rows[i][11], lat: rows[i][20], lng: rows[i][21] });
  }
  return {success: true, data: list};
}

// --- เพิ่มข้อมูลศูนย์ตาดีกาใหม่จากผู้ใช้ที่เข้าสู่ระบบแล้ว ---
function addTadika(payload) {
  const session = getReportSession(payload);
  if (!session) return {success: false, message: 'หมดเวลาเข้าสู่ระบบ กรุณาเข้าสู่ระบบใหม่'};

  const data = payload.data || {};
  const id = String(data.id || '').trim();
  const name = String(data.name || '').trim();
  const status = String(data.status || '').trim();
  if (!id || !name || !status) return {success: false, message: 'กรุณากรอกรหัสตาดีกา สถานะ และชื่อศูนย์ให้ครบถ้วน'};
  if (id.length > 100 || name.length > 200) return {success: false, message: 'รหัสหรือชื่อศูนย์ยาวเกินกำหนด'};

  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName(SHEET_ADDR_TADEKA);
  if (!sheet) return {success: false, message: 'ไม่พบชีต ADDR_TADEKA'};

  const startRow = 6;
  const normalizeName = value => String(value || '').trim().toLowerCase().replace(/\s+/g, '');
  const lastRow = sheet.getLastRow();
  if (lastRow >= startRow) {
    const existing = sheet.getRange(startRow, 1, lastRow - startRow + 1, 4).getValues();
    if (existing.some(row => String(row[0] || '').trim().toLowerCase() === id.toLowerCase())) {
      return {success: false, message: 'รหัสตาดีกานี้มีอยู่ในระบบแล้ว กรุณาตรวจสอบหรือค้นหาใหม่'};
    }
    if (existing.some(row => normalizeName(row[3]) === normalizeName(name))) {
      return {success: false, message: 'ชื่อศูนย์ตาดีกานี้มีอยู่ในระบบแล้ว กรุณาค้นหาและเลือกศูนย์เดิม'};
    }
  }

  const counts = ['tMale', 'tFemale', 'tTotal', 'sMale', 'sFemale', 'sTotal', 'lat', 'lng'].map(key => numberIn_(data[key], 1000000));
  if (counts.some(n => typeof n === 'number' && isNaN(n))) return {success: false, message: 'จำนวนคนหรือพิกัดต้องเป็นตัวเลขตั้งแต่ 0 ขึ้นไป'};
  const row = Math.max(sheet.getLastRow() + 1, startRow);
  const values = [[
    id, status, data.mosque, name, data.head, data.eduSec, data.eduRel, data.foundedDate, data.regNum,
    data.address, data.subdist, data.dist, data.phone, data.size
  ].map(cellText_).concat(counts)];
  sheet.getRange(row, 1, 1, values[0].length).setValues(values);
  return {success: true, message: 'เพิ่มข้อมูลศูนย์ตาดีกาเรียบร้อยแล้ว', row: row, id: id};
}

// --- สถิติระบบนิเทศออนไลน์ (นับเฉพาะตาดีกาที่ได้รับการนิเทศ จาก ADDR_TADEKA + DATA_TADEKA) ---
function getStats() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let totalTadika = 0, totalEval = 0, totalUsers = 0, sumPct = 0, sumPctN = 0;
  let registered = 0, unregistered = 0;
  let tMale = 0, tFemale = 0, tTotal = 0, sMale = 0, sFemale = 0, sTotal = 0;
  const levelCounts = { 'ดีมาก': 0, 'ดี': 0, 'พอใช้': 0, 'ต้องปรับปรุง': 0, 'ไม่ระบุ': 0 };
  const latest = [];
  const evaluatedIds = {};

  // 1) อ่าน DATA_TADEKA ก่อน: รวบรวม ID ศูนย์ที่ได้รับการนิเทศ + สถิติการนิเทศ
  const data = ss.getSheetByName(SHEET_DATA_TADEKA);
  if(data) {
    const lastRow = data.getLastRow();
    if(lastRow >= 2) {
      // หาตำแหน่งคอลัมน์จาก header เพื่อกันข้อมูลเลื่อนคอลัมน์
      const header = data.getRange(1, 1, 1, 15).getValues()[0];
      const colOf = name => {
        for(let i = 0; i < header.length; i++) if(String(header[i]).trim() === name) return i;
        return -1;
      };
      const ciId = colOf('ID ศูนย์'), ciName = colOf('ชื่อศูนย์'), ciPct = colOf('ร้อยละ'), ciLvl = colOf('ระดับ'), ciTs = colOf('Timestamp');
      const vals = data.getRange(2, 1, lastRow - 1, 15).getValues();
      totalEval = vals.length;
      vals.forEach(r => {
        const id = String(r[ciId] || '').trim();
        if(id) evaluatedIds[id] = true;
        const pct = Number(r[ciPct]);
        let lvl = String(r[ciLvl] || '').trim();
        if(!lvl || !(lvl in levelCounts)) lvl = 'ไม่ระบุ';
        levelCounts[lvl]++;
        if(!isNaN(pct) && pct > 0) { sumPct += pct; sumPctN++; } // ร้อยละว่างหรือ 0 = ยังไม่ได้ให้คะแนน (เกณฑ์เดียวกับปอเนาะ)
        latest.push({ name: String(r[ciName] || ''), timestamp: formatDate(r[ciTs]), pct: isNaN(pct) ? 0 : pct, level: lvl });
      });
    }
  }
  totalTadika = Object.keys(evaluatedIds).length;
  latest.sort((a, b) => a.timestamp < b.timestamp ? 1 : -1);

  // 2) นับข้อมูลศูนย์จาก ADDR_TADEKA เฉพาะศูนย์ที่ได้รับการนิเทศ
  // ADDRESS: A=ID, B=สถานะ, J=เลขที่/หมู่/ถนน, O/P/Q=ครู ช/ญ/รวม, R/S/T=นักเรียน ช/ญ/รวม
  const toNum = v => { const n = Number(String(v).replace(/,/g, '').trim()); return isNaN(n) ? 0 : n; };
  const addr = ss.getSheetByName(SHEET_ADDR_TADEKA);
  if(addr) {
    const lastRow = addr.getLastRow();
    if(lastRow >= 6) {
      const vals = addr.getRange(6, 1, lastRow - 5, 22).getValues();
      vals.forEach(r => {
        const id = String(r[0]).trim();
        if(id === '' || !evaluatedIds[id]) return;
        const status = String(r[1] || '').trim();
        if(status) {
          if(status.includes('จดทะเบียน') && !status.includes('ไม่')) registered++;
          else unregistered++;
        }
        const tm = toNum(r[14]), tf = toNum(r[15]), tt = toNum(r[16]);
        tMale += tm; tFemale += tf; tTotal += tt || (tm + tf);
        const sm = toNum(r[17]), sf = toNum(r[18]), st = toNum(r[19]);
        sMale += sm; sFemale += sf; sTotal += st || (sm + sf);
      });
    }
  }

  const users = ss.getSheetByName(SHEET_USERS);
  if(users) {
    const lastRow = users.getLastRow();
    if(lastRow >= 2) totalUsers = lastRow - 1;
  }

  // 3) นับศูนย์ตาดีกาทั้งหมดจาก ADDR_TADEKA (สำหรับการ์ด ข้อมูลตาดีกา (TADEKA) — ไม่รวมปอเนาะ)
  let tkTotal = 0, tkReg = 0, tkUnreg = 0;
  let tkTMale = 0, tkTFemale = 0, tkTTotal = 0, tkSMale = 0, tkSFemale = 0, tkSTotal = 0;
  if(addr) {
    const lastRow = addr.getLastRow();
    if(lastRow >= 6) {
      const vals = addr.getRange(6, 1, lastRow - 5, 22).getValues();
      vals.forEach(r => {
        if(String(r[0]).trim() === '') return;
        tkTotal++;
        const status = String(r[1] || '').trim();
        if(status) {
          if(status.includes('จดทะเบียน') && !status.includes('ไม่')) tkReg++;
          else tkUnreg++;
        }
        const tm = toNum(r[14]), tf = toNum(r[15]), tt = toNum(r[16]);
        tkTMale += tm; tkTFemale += tf; tkTTotal += tt || (tm + tf);
        const sm = toNum(r[17]), sf = toNum(r[18]), st = toNum(r[19]);
        tkSMale += sm; tkSFemale += sf; tkSTotal += st || (sm + sf);
      });
    }
  }

  return {
    success: true,
    data: {
      totalTadika: totalTadika,
      registered: registered,
      unregistered: unregistered,
      teachers: { male: tMale, female: tFemale, total: tTotal },
      students: { male: sMale, female: sFemale, total: sTotal },
      totalEval: totalEval,
      totalUsers: totalUsers,
      avgPct: sumPctN ? Math.round(sumPct / sumPctN) : 0,
      levelCounts: levelCounts,
      latest: latest.slice(0, 10),
      tkTotal: tkTotal,
      tkReg: tkReg,
      tkUnreg: tkUnreg,
      tkTeachers: { male: tkTMale, female: tkTFemale, total: tkTTotal },
      tkStudents: { male: tkSMale, female: tkSFemale, total: tkSTotal }
    }
  };
}

// --- ดึงข้อมูลรายละเอียดของศูนย์ที่เลือก (ค้นหาจากทั้ง 2 ชีต ADDR) ---
function getTadikaData(id) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  id = String(id).trim();
  for(const cfg of ADDR_SHEETS) {
    const sheet = ss.getSheetByName(cfg.name);
    if(!sheet) continue;
    const startRow = cfg.startRow || 6;
    const lastRow = sheet.getLastRow();
    if(lastRow < startRow) continue;
    const width = cfg.type === TYPE_PONDOK ? 11 : 23;
    const rows = sheet.getRange(startRow, 1, lastRow - startRow + 1, width).getValues();
    for(let i = 0; i < rows.length; i++) {
      if(String(rows[i][0]).trim() === id) {
        if (cfg.type === TYPE_PONDOK) return { success: true, data: {
          row: i + startRow, type: cfg.type, id: rows[i][0], status: '', mosque: '', name: rows[i][1],
          head: '', eduSec: '', eduRel: '', foundedDate: '', regNum: '', address: rows[i][2],
          subdist: rows[i][4], dist: rows[i][3], phone: rows[i][5], size: '', tMale: 0, tFemale: 0,
          tTotal: rows[i][6], sMale: 0, sFemale: 0, sTotal: rows[i][7], foreignStudents: rows[i][8],
          lat: rows[i][9], lng: rows[i][10], rooms: ''
        }};
        return { success: true, data: {
          row: i + startRow, type: cfg.type, id: rows[i][0], status: rows[i][1], mosque: rows[i][2], name: rows[i][3],
          head: rows[i][4], eduSec: rows[i][5], eduRel: rows[i][6], foundedDate: rows[i][7], regNum: rows[i][8],
          address: rows[i][9], subdist: rows[i][10], dist: rows[i][11], phone: rows[i][12], size: rows[i][13],
          tMale: rows[i][14], tFemale: rows[i][15], tTotal: rows[i][16], sMale: rows[i][17], sFemale: rows[i][18],
          sTotal: rows[i][19], foreignStudents: '', lat: rows[i][20], lng: rows[i][21], rooms: rows[i][22]
        }};
      }
    }
  }
  return {success: false, message: "ไม่พบข้อมูลศูนย์"};
}

// --- บันทึกพิกัด GPS ของศูนย์ (ชีต ADDR ที่ตรงตามประเภท: คอลัมน์ U=ละติจูด, V=ลองจิจูด) ---
function savePin(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const id = String(data && data.id ? data.id : '').trim();
  const lat = String(data && data.lat != null ? data.lat : '').trim();
  const lng = String(data && data.lng != null ? data.lng : '').trim();
  if(!id) return {success: false, message: "ไม่พบรหัสศูนย์ (ID)"};
  if(!lat || !lng || isNaN(Number(lat)) || isNaN(Number(lng))) {
    return {success: false, message: "พิกัดไม่ถูกต้อง (ต้องเป็นตัวเลขละติจูด/ลองจิจูด)"};
  }
  for(const cfg of ADDR_SHEETS) {
    const sheet = ss.getSheetByName(cfg.name);
    if(!sheet) continue;
    const startRow = cfg.startRow || 6;
    const lastRow = sheet.getLastRow();
    if(lastRow < startRow) continue;
    const width = cfg.type === TYPE_PONDOK ? 11 : 22;
    const rows = sheet.getRange(startRow, 1, lastRow - startRow + 1, width).getValues();
    for(let i = 0; i < rows.length; i++) {
      if(String(rows[i][0]).trim() === id) {
        const row = i + startRow;
        const latCol = cfg.type === TYPE_PONDOK ? 10 : 21;
        const lngCol = cfg.type === TYPE_PONDOK ? 11 : 22;
        sheet.getRange(row, latCol).setValue(Number(lat));
        sheet.getRange(row, lngCol).setValue(Number(lng));
        return {success: true, message: "บันทึกพิกัดเรียบร้อย", row: row};
      }
    }
  }
  return {success: false, message: "ไม่พบข้อมูลศูนย์นี้ในชีต ADDRESS"};
}

// --- เตรียมชีต DATA (ตาดีกา/ปอเนาะ) ให้มี Header ครบตาม DATA_HEADERS (15 คอลัมน์) ---
function ensureDataSheet(type) {
  const name = getDataSheet(type);
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(name);
  if(!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, DATA_HEADERS.length).setValues([DATA_HEADERS]);
    return sheet;
  }
  const lastRow = sheet.getLastRow();
  if (lastRow >= 2) {
    const currentHead = sheet.getRange(1, 13, 1, 3).getValues()[0].map(v => String(v || '').trim());
    // ย้ายข้อมูลเดิมจาก M=ผู้นิเทศ, N=วันเวลา, O=ผู้แก้ไข
    // เป็นรูปแบบใหม่ M=ผู้นิเทศ, N=ผู้แก้ไขล่าสุด, O=แก้ไขครั้งล่าสุด เพียงครั้งเดียว
    if (currentHead[1] === 'แก้ไขครั้งล่าสุด' && currentHead[2] === 'ผู้แก้ไขล่าสุด') {
      const audit = sheet.getRange(2, 13, lastRow - 1, 3).getValues();
      audit.forEach(row => { const oldEditTime = row[1]; row[1] = row[2]; row[2] = oldEditTime; });
      sheet.getRange(2, 13, audit.length, 3).setValues(audit);
    }
  }
  sheet.getRange(1, 1, 1, DATA_HEADERS.length).setValues([DATA_HEADERS]);
  return sheet;
}

function ensureLogFileSheet() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName(SHEET_LOGFILE_TADEKA);
  const headers = ['Timestamp', 'การดำเนินการ', 'ชีตต้นทาง', 'ประเภทศูนย์', 'แถวต้นทาง', 'รหัสศูนย์', 'ชื่อศูนย์', 'ผู้ดำเนินการ', 'ข้อมูลเดิมทั้งแถว'];
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_LOGFILE_TADEKA);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  } else if (sheet.getLastRow() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sheet;
}

function backupEvaluationRow(sheet, type, row, action, actor) {
  const isRegister = sheet.getName() === getAddrSheet(type);
  const oldValues = sheet.getRange(row, 1, 1, Math.max(sheet.getLastColumn(), DATA_HEADERS.length)).getValues()[0];
  const logSheet = ensureLogFileSheet();
  logSheet.appendRow([
    new Date(), action, sheet.getName(), type, row,
    String(oldValues[isRegister ? 0 : 1] || ''), String(oldValues[isRegister ? (type === TYPE_PONDOK ? 1 : 3) : 2] || ''), String(actor || ''), JSON.stringify(oldValues)
  ]);
}

function formatDate(d) {
  if(!d) return '';
  if(!(d instanceof Date)) d = new Date(d);
  const pad = n => ('0' + n).slice(-2);
  return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()) + ' ' +
         pad(d.getHours()) + ':' + pad(d.getMinutes()) + ':' + pad(d.getSeconds());
}

// --- ดึงประวัติการนิเทศของศูนย์ที่เลือก (ค้นหาจากทั้ง 2 ชีต DATA) ---
function getEvaluations(tadikaId, user) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  tadikaId = String(tadikaId).trim();
  const list = [];

  for(const cfg of DATA_SHEETS) {
    const sheet = ss.getSheetByName(cfg.name);
    if(!sheet) continue;
    const lastRow = sheet.getLastRow();
    if(lastRow < 2) continue;
    const rows = sheet.getRange(2, 1, lastRow - 1, DATA_HEADERS.length).getValues();
    for(let i = 0; i < rows.length; i++) {
      if(String(rows[i][1]).trim() === tadikaId) {
        let details = null;
        try { details = JSON.parse(rows[i][11] || 'null'); } catch(e) { details = null; }
        list.push({
          row: i + 2,
          type: cfg.type,
          timestamp: formatDate(rows[i][0]),
          id: rows[i][1],
          name: rows[i][2],
          formType: rows[i][3],
          score1: rows[i][4],
          score2: rows[i][5],
          score3: rows[i][6],
          score4: rows[i][7],
          totalScore: rows[i][8],
          pct: rows[i][9],
          level: rows[i][10],
          details: details,
          supervisor: rows[i][12],
          canEdit: canEditRecord_(user, rows[i][12], details),
          lastEdit: formatDate(rows[i][14]),
          lastEditor: rows[i][13]
        });
      }
    }
  }
  list.sort((a, b) => a.timestamp < b.timestamp ? 1 : -1);
  return {success: true, data: list};
}

// --- ลบประวัติการนิเทศเฉพาะรายการของศูนย์ที่เลือก ---
function deleteEvaluation(payload, user) {
  const type = String(payload.type || '').trim();
  if (![TYPE_TADEKA, TYPE_PONDOK].includes(type)) return {success: false, message: 'ข้อมูลรายการที่ต้องการลบไม่ถูกต้อง'};
  const sheet = SpreadsheetApp.openById(SHEET_ID).getSheetByName(getDataSheet(type));
  const row = findRecordRow_(sheet, payload.centerId, payload.row, payload.timestamp);
  if (!row) return RECORD_GONE;
  const old = sheet.getRange(row, 1, 1, DATA_HEADERS.length).getValues()[0];
  if (!canEditRecord_(user, old[12], parseDetails_(old[11]))) return NOT_OWNER;
  backupEvaluationRow(sheet, type, row, 'ลบก่อนดำเนินการ', user.username);
  sheet.deleteRow(row);
  return {success: true, message: 'ลบประวัติการนิเทศเรียบร้อยแล้ว'};
}

function getReportSession(payload) {
  const token = String((payload && payload.sessionToken) || '').trim();
  if (!token) return null;
  const raw = CacheService.getScriptCache().get(SESSION_PREFIX + token);
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (e) { return null; }
}

// --- รายงานเฉพาะรหัสตาดีกาที่เลือก ห้ามส่งข้อมูลทุกศูนย์เมื่อไม่ระบุรหัส ---
function getReportEvaluations(filters) {
  if (!getReportSession(filters)) return {success: false, message: 'หมดเวลาเข้าสู่ระบบ กรุณาเข้าสู่ระบบใหม่'};
  const centerId = String(filters.centerId || '').trim();
  if (!centerId || filters.type !== TYPE_TADEKA) return {success: false, message: 'กรุณาเลือกตาดีกาก่อนออกรายงาน'};
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const list = [];
  for (const cfg of DATA_SHEETS) {
    if (cfg.type !== TYPE_TADEKA) continue;
    const sheet = ss.getSheetByName(cfg.name);
    if (!sheet || sheet.getLastRow() < 2) continue;
    const rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, DATA_HEADERS.length).getValues();
    rows.forEach((r, i) => {
      if (String(r[1] || '').trim() !== centerId) return;
      let details = {};
      try { details = JSON.parse(r[11] || '{}') || {}; } catch (e) { details = {}; }
      delete details._meta; // ไม่ส่งข้อมูลบัญชีผู้บันทึกเข้ารายงาน/AI
      list.push({ row: i + 2, type: cfg.type, timestamp: formatDate(r[0]), id: centerId,
        name: String(r[2] || ''), formType: String(r[3] || ''), score1: r[4], score2: r[5],
        score3: r[6], score4: r[7], totalScore: r[8], pct: r[9], level: String(r[10] || ''),
        details: details, supervisor: String(r[12] || '') });
    });
  }
  list.sort((a, b) => a.timestamp < b.timestamp ? 1 : (a.timestamp > b.timestamp ? -1 : 0));
  return {success: true, data: list};
}

// --- สังเคราะห์รายงานด้วย Gemini โดยใช้เฉพาะข้อมูลที่ผ่านตัวกรองจากหน้ารายงาน ---
function generateReportAI(payload) {
  if (!getReportSession(payload)) return {success: false, message: 'หมดเวลาเข้าสู่ระบบ กรุณาเข้าสู่ระบบใหม่'};
  const report = payload.report || {};
  const filters = report.filters || {};
  const centerId = String(filters.centerId || '').trim();
  if (!centerId || filters.type !== TYPE_TADEKA) return {success: false, message: 'กรุณาเลือกตาดีกาก่อนออกรายงาน'};
  const sourceRecords = Array.isArray(payload.records) ? payload.records : [];
  if (sourceRecords.some(r => !r || String(r.id || '').trim() !== centerId || r.type !== TYPE_TADEKA)) {
    return {success: false, message: 'ข้อมูลรายงานต้องเป็นของตาดีกาที่เลือกเท่านั้น'};
  }
  const records = sourceRecords.slice(0, 100);
  if (!records.length) return {success: false, message: 'ไม่มีข้อมูลผลนิเทศในช่วงที่เลือก'};
  const settings = getSystemSettings();
  if (!settings.geminiKey) return {success: false, message: 'ยังไม่ได้ตั้งค่า Gemini API Key'};
  const context = JSON.stringify({ title: report.title || 'รายงานผลการนิเทศ', filters: report.filters || {},
    totals: report.totals || {}, records: records });
  const prompt = 'ช่วยเรียบเรียงรายงานผลการนิเทศภาษาไทยอย่างเป็นทางการ โดยยึดข้อมูลในบริบทเท่านั้น ห้ามแต่งตัวเลขหรือสรุปเกินหลักฐาน ระบุภาพรวม จุดแข็ง ประเด็นที่ควรสนับสนุน และข้อเสนอแนะเชิงพัฒนา ใช้ถ้อยคำไม่จัดอันดับหรือตีตราศูนย์ หากจำนวนข้อมูลเกิน 100 รายการ บริบทนี้เป็นเพียงตัวอย่างที่ระบบส่งให้ประกอบสถิติรวม จึงห้ามอนุมานความถี่เกินสถิติรวม ข้อมูลรายงาน: ' + (report.kind || 'รายงานสรุป');
  const result = callGeminiAPI(prompt, context, settings);
  if (/^(AI แจ้งข้อผิดพลาด|AI ขัดข้องชั่วคราว|ขออภัย)/.test(result)) return {success: false, message: result};
  return {success: true, text: result};
}

// เรียกใช้ครั้งเดียวจาก Apps Script Editor เพื่ออนุมัติสิทธิ์ UrlFetchApp
// ฟังก์ชันนี้ไม่ใช้ข้อมูลผู้ใช้และไม่ส่งข้อมูลรายงานออกไป
function authorizeExternalRequest() {
  const response = UrlFetchApp.fetch('https://www.googleapis.com/generate_204', {
    method: 'get',
    muteHttpExceptions: true
  });
  return 'อนุมัติสิทธิ์การเชื่อมต่อภายนอกแล้ว (HTTP ' + response.getResponseCode() + ')';
}

// --- บันทึก/แก้ไขผลนิเทศ + อัปเดตทะเบียนเฉพาะช่องที่แก้ (เลือกชีตตามประเภทตาดีกา/ปอเนาะ) ---
const REGISTER_COLUMNS = {
  [TYPE_TADEKA]: { status: 2, mosque: 3, name: 4, head: 5, eduSec: 6, eduRel: 7, foundedDate: 8, regNum: 9, address: 10, subdist: 11, dist: 12,
    phone: 13, size: 14, tMale: 15, tFemale: 16, tTotal: 17, sMale: 18, sFemale: 19, sTotal: 20, lat: 21, lng: 22, rooms: 23 },
  // บันทึกปอเนาะทำในระบบปอเนาะ ที่นี่จึงแก้ทะเบียนปอเนาะไม่ได้
  [TYPE_PONDOK]: null
};
const REGISTER_NUMBERS = ['tMale', 'tFemale', 'tTotal', 'sMale', 'sFemale', 'sTotal', 'lat', 'lng'];
function saveEvaluation(payload, user) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const t = payload.tadikaData || {};
  const e = payload.evalData || {};
  const id = String(t.id || '').trim();
  const isEdit = !!payload.editRow;
  const requestId = requestIdOf_(payload);
  // ประเภทศูนย์: มาจากประวัติที่กำลังแก้ไข หรือจากข้อมูลศูนย์
  const type = String((isEdit && payload.editType) || t.type || TYPE_TADEKA).trim();
  if (![TYPE_TADEKA, TYPE_PONDOK].includes(type)) return {success: false, message: 'ประเภทศูนย์ไม่ถูกต้อง'};
  const checked = checkScores_(e, ['score1', 'score2', 'score3', 'score4']);
  if (checked.error) return {success: false, message: checked.error};

  const addressSheet = ss.getSheetByName(getAddrSheet(type));
  const addressRow = findIdRow_(addressSheet, 1, type === TYPE_PONDOK ? 3 : 6, id, t.row);
  if (!isEdit && !addressRow) return {success: false, message: 'ไม่พบรหัสศูนย์ในทะเบียน กรุณาเลือกศูนย์ใหม่'};

  const dataSheet = ensureDataSheet(type);
  const supervisor = user.fname || user.username; // จาก session ไม่ใช้ชื่อที่หน้าเว็บส่งมา
  const now = new Date();
  const details = {
    answers: e.answers || {},
    notes: e.notes || {},
    generalRecord: e.generalRecord || {},
    form1: e.form1 || {},
    form2: e.form2 || {},
    form3: e.form3 || {},
    form4: e.form4 || {},
    form5: e.form5 || {},
    actionPlan: e.actionPlan || [],
    comment: e.comment || '',
    strengths: e.strengths || '',
    improve: e.improve || ''
  };

  let row = 0;
  if (isEdit) {
    row = findRecordRow_(dataSheet, id, payload.editRow, payload.editTimestamp);
    if (!row) return RECORD_GONE;
  } else {
    const saved = findSavedRow_(dataSheet, id, user, requestId, details, 12, e.formType);
    if (saved && saved.same) return {success: true, duplicate: true, message: 'รายการนี้บันทึกไว้แล้ว ระบบไม่ได้บันทึกซ้ำ'};
    if (saved) row = saved.row;
  }
  const old = row ? dataSheet.getRange(row, 1, 1, DATA_HEADERS.length).getValues()[0] : null;
  const oldDetails = old ? parseDetails_(old[11]) : {};
  if (old && !canEditRecord_(user, old[12], oldDetails)) return NOT_OWNER;
  details._meta = Object.assign({}, old ? oldDetails._meta : { owner: user.username, requestId: requestId });
  if (old) { details._meta.editedBy = user.username; details._meta.editedAt = formatDate(now); }
  const detailsJSON = JSON.stringify(details);
  const tooLong = detailsTooLong_(detailsJSON);
  if (tooLong) return {success: false, message: tooLong};

  const columns = REGISTER_COLUMNS[type];
  const register = addressRow && columns
    ? registerChanges_(addressSheet, addressRow, columns, REGISTER_NUMBERS, t, payload.tadikaBase) : { cells: [] };
  if (register.error) return {success: false, message: register.error};
  if (old) backupEvaluationRow(dataSheet, type, row, 'แก้ไขก่อนบันทึก', supervisor);
  if (register.cells.length) {
    backupEvaluationRow(addressSheet, type, addressRow, 'แก้ไขทะเบียนก่อนบันทึก', supervisor);
    writeCells_(addressSheet, addressRow, register.cells);
  }

  const result = [cellText_(e.formType)].concat(checked.scores, checked.total, checked.pct, checked.level, detailsJSON);
  const registerNote = register.cells.length ? ' และปรับปรุงทะเบียนศูนย์แล้ว' : '';
  if (old) {
    dataSheet.getRange(row, 4, 1, 9).setValues([result]);
    // คงผู้นิเทศเดิม (M) ไว้ บันทึกเฉพาะผู้แก้ไขและเวลา (N:O)
    dataSheet.getRange(row, 14, 1, 2).setValues([[cellText_(supervisor), now]]);
    return {
      success: true,
      message: 'แก้ไขผลการนิเทศเรียบร้อยแล้ว' + registerNote + '<br>แก้ไขครั้งล่าสุด: ' + formatDate(now) + ' โดย ' + supervisor,
      lastEdit: formatDate(now),
      lastEditor: supervisor
    };
  }
  dataSheet.appendRow([now, registerId_(addressSheet, addressRow, 1), cellText_(t.name)].concat(result, cellText_(supervisor), cellText_(supervisor), now));
  return {success: true, message: 'บันทึกผลการนิเทศเรียบร้อยแล้ว' + registerNote, lastEdit: formatDate(now), lastEditor: supervisor};
}

// ============================================================
// แชทบอท "น้องศึกษา" — ใช้ Gemini API
// API Key เก็บที่: Apps Script > Project Settings > Script Properties
//   ชื่อคีย์: geminiKey หรือ GEMINI_API_KEY (รองรับทั้งสอง)
// (ไม่ฝัง key ในโค้ด เพื่อกันรั่วไหลบน GitHub สาธารณะ)
// ============================================================

// --- อ่านการตั้งค่าระบบจาก Script Properties (รองรับทั้ง geminiKey และ GEMINI_API_KEY) ---
function getGeminiApiKey() {
  const k = PropertiesService.getScriptProperties().getProperty('geminiKey') || PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  return k ? String(k).trim() : '';
}

function getSystemSettings() {
  const p = PropertiesService.getScriptProperties();
  const geminiKey = p.getProperty('geminiKey') || p.getProperty('GEMINI_API_KEY') || '';
  return {
    geminiKey: String(geminiKey).trim(),
    models: ['gemini-3.8-flash', 'gemini-3.5-flash-lite', 'gemini-3.1-flash-lite']
  };
}

function processChatbot(userMessage) {
  const msg = String(userMessage || '').toLowerCase();

  // อ่านการตั้งค่าระบบ (รวม Gemini API Key)
  const settings = getSystemSettings();

  // ถ้ายังไม่ได้ตั้ง API Key ให้ตอบแบบออฟไลน์ (ไม่ต้องใช้ Gemini)
  if (!settings.geminiKey || settings.geminiKey.trim() === '') {
    return { reply: offlineChatReply(msg) };
  }

  // ดึงข้อมูลสถิติ + รายละเอียดศูนย์จาก Sheets มาเป็น Context ให้ AI ตอบเสมอ
  const contextData = fetchStatisticsForAI();

  // ส่งคำถามผู้ใช้ พร้อมข้อมูลบริบทไปให้ Gemini คิดคำตอบ
  // (ส่งกลับเป็น Markdown ธรรมดา — หน้าเว็บจะแปลงเป็น HTML ปลอดภัยเอง)
  return { reply: callGeminiAPI(userMessage, contextData, settings) };
}

// คำตอบสำรองเมื่อยังไม่ได้ตั้งค่า API Key หรือ API ขัดข้อง
function offlineChatReply(msg) {
  if (msg.includes('สวัสดี') || msg.includes('hello') || msg.includes('hi') || msg.includes('เป็นใคร') || msg.includes('อะไร') || msg.includes('ชื่ออะไร') || msg.length <= 10) {
    return "อัสลามุอะลัยกุม! ขอสันติจงมีแด่ท่าน ฉันคือ \"น้องศึกษา\" ผู้ช่วย AI ยินดีให้คำปรึกษาเกี่ยวกับชุดเครื่องมือนิเทศออนไลน์สำหรับศูนย์ตาดีกา จังหวัดนราธิวาสครับ<br>สอบถามเรื่องเกณฑ์การให้คะแนน การจัดการเรียนรู้ หรือข้อมูลศูนย์ได้เลยครับ";
  }
  if (msg.includes('เกณฑ์') || msg.includes('คะแนน')) {
    return "แบบบันทึกสำหรับผู้นิเทศทั่วไปมี 2 ด้าน รวม 12 ข้อครับ: ด้านที่ 1 การนำหลักสูตรไปใช้ 6 ข้อ และด้านที่ 2 การจัดการเรียนรู้ของครู 6 ข้อ ใช้เกณฑ์ 2 = ทำได้ชัดเจน, 1 = กำลังพัฒนา, 0 = ต้องได้รับการช่วยเหลือ และ N/A = พิจารณาไม่ได้ในครั้งนี้ โดยใช้เพื่อค้นหาจุดแข็งและวางแผนช่วยเหลือ ไม่ใช้จัดอันดับศูนย์หรือบุคลากรครับ";
  }
  if (msg.includes('ระดับ')) {
    return "ระบบแสดงภาพรวมเพื่อช่วยกำหนดการสนับสนุน ไม่ใช่การจัดอันดับครับ โดยพิจารณาจากสิ่งที่พบจริง หลักฐาน การสนทนา และการสังเกตชั้นเรียนร่วมกัน";
  }
  if (msg.includes('แบบที่ 4') || msg.includes('สุ่ม')) {
    return "แบบบันทึกนี้ให้สังเกตผู้เรียนว่ามีส่วนร่วม คิด สื่อสาร และฝึกปฏิบัติจริงหรือไม่ หากพิจารณาไม่ได้ในครั้งนี้ให้เลือก N/A และบันทึกเหตุผลหรือหลักฐานไว้ครับ";
  }
  if (msg.includes('แบบที่ 5') || msg.includes('แผนพัฒนา')) {
    return "ส่วนสรุปให้บันทึกจุดแข็งไม่เกิน 3 เรื่อง ประเด็นพัฒนา 1–2 เรื่อง ความช่วยเหลือที่ต้องการ ข้อตกลง สิ่งที่จะดำเนินการ ผู้สนับสนุน และสิ่งที่จะติดตามครั้งต่อไปครับ";
  }
  if (msg.includes('กี่') || msg.includes('จำนวน') || msg.includes('สถิติ') || msg.includes('ทั้งหมด')) {
    return "ขณะนี้ยังไม่ได้เชื่อมต่อ AI สำหรับข้อมูลสถิติ กรุณาตั้งค่า Gemini API Key ก่อนครับ (หรือถามเรื่องเกณฑ์การประเมินได้ทันที)";
  }
  return "สวัสดีครับ ผมน้องศึกษา พร้อมให้คำแนะนำเรื่องเกณฑ์การประเมินตาดีกา 5 แบบฟอร์มได้เลยครับ";
}

// ---------------------------------------------------------
// ฟังก์ชันสำหรับคำนวณและสรุปสถิติจาก Sheet ให้เป็นข้อความ Text
//
// โครงสร้างชีต ADDR_TADEKA (เริ่มข้อมูลจริงที่แถว 6) และ ADDR_PONDOK (เริ่มแถว 3):
//   A=ID, B=สถานะ, C=ชื่อมัสยิด, D=ชื่อศูนย์, E=ประธานศูนย์,
//   F=วุฒิ(สามัญ), G=วุฒิ(ศาสนา), H=วันก่อตั้ง, I=เลขจดทะเบียน,
//   J=เลขที่/หมู่/ถนน, K=ตำบล, L=อำเภอ, M=โทรศัพท์, N=ขนาดศูนย์,
//   O=ผู้สอน(ชาย), P=ผู้สอน(หญิง), Q=ผู้สอน(รวม), R=ผู้เรียน(ชาย),
//   S=ผู้เรียน(หญิง), T=ผู้เรียน(รวม)
// ---------------------------------------------------------
function fetchStatisticsForAI() {
  const ss = SpreadsheetApp.openById(SHEET_ID);

  // --- ดึงข้อมูลตาดีกา ---
  const sheetTadika = ss.getSheetByName(SHEET_ADDR_TADEKA);
  const tadikaStats = { count: 0, tMale: 0, tFemale: 0, sMale: 0, sFemale: 0 };
  const tadikaLines = [];

  if (sheetTadika) {
    const lastRow = sheetTadika.getLastRow();
    if (lastRow >= 6) {
      const dataT = sheetTadika.getRange(6, 1, lastRow - 5, 20).getValues();
      for (let i = 0; i < dataT.length; i++) {
        if (String(dataT[i][0]).trim() != "") { // นับเฉพาะแถวที่มี ID
          tadikaStats.count++;
          tadikaStats.tMale   += Number(dataT[i][14]) || 0;
          tadikaStats.tFemale += Number(dataT[i][15]) || 0;
          tadikaStats.sMale   += Number(dataT[i][17]) || 0;
          tadikaStats.sFemale += Number(dataT[i][18]) || 0;
          tadikaLines.push(
            "• " + (dataT[i][3] || '-') +
            " | ประธาน: " + (dataT[i][4] || '-') +
            " | ที่ตั้ง: " + [dataT[i][10], dataT[i][11]].filter(Boolean).join(' ') +
            " | โทร: " + (dataT[i][12] || '-') +
            " | ครู " + (dataT[i][16] || 0) + " คน | นร. " + (dataT[i][19] || 0) + " คน"
          );
        }
      }
    }
  }

  // สร้างข้อความ Context ส่งให้ AI รับรู้
  let contextText = "" +
    "[ข้อมูลจริงจากฐานข้อมูลระบบนิเทศออนไลน์ตาดีกา — ใช้ตัวเลขเหล่านี้ตอบ ไม่ควรแต่งตัวเลข]\n\n" +
    "1. ศูนย์ตาดีกา: ทั้งหมด " + tadikaStats.count + " แห่ง\n" +
    "   - ครูผู้สอนรวม " + (tadikaStats.tMale + tadikaStats.tFemale) + " คน (ชาย " + tadikaStats.tMale + " / หญิง " + tadikaStats.tFemale + ")\n" +
    "   - ผู้เรียนรวม " + (tadikaStats.sMale + tadikaStats.sFemale) + " คน (ชาย " + tadikaStats.sMale + " / หญิง " + tadikaStats.sFemale + ")\n\n" +
    "รายชื่อศูนย์ตาดีกา (ข้อมูลสำหรับตอบคำถามรายศูนย์):\n" + tadikaLines.join('\n');

  return contextText;
}

// ---------------------------------------------------------
// ฟังก์ชันเรียก Gemini API (ฝัง Context ไปด้วย)
// ---------------------------------------------------------
function callGeminiAPI(userMessage, contextData, settings) {
  const API_KEY = (settings && settings.geminiKey) ? settings.geminiKey : getGeminiApiKey();
  // ลำดับโมเดลที่ต้องการใช้ (ตัวแรกดีที่สุด ถ้าล้มเหลวจะถอยไปตัวถัดไปอัตโนมัติ)
  const MODELS = (settings && settings.models && settings.models.length) ? settings.models : ['gemini-3.8-flash', 'gemini-3.5-flash-lite', 'gemini-3.1-flash-lite'];

  const systemPrompt = "คุณคือ \"น้องศึกษา\" ผู้ช่วยอัจฉริยะ AI บุคลิกสุภาพ เป็นมิตร กระตือรือร้น ให้เกียรติผู้ใช้งาน ใช้ภาษาไทยที่ถูกต้อง เป็นทางการแต่นุ่มนวล และลงท้ายประโยคด้วย \"ครับ/ค่ะ\" เสมอ ตอบให้กระชับ ตรงประเด็น ใช้ Bullet points จัดรูปแบบให้อ่านง่าย กฎสำคัญ: เมื่อใดก็ตามที่ผู้ใช้ทักทาย (เช่น \"สวัสดี\", \"hello\", \"hi\") หรือเป็นการสนทนาเริ่มต้น ให้เริ่มคำตอบด้วย \"อัสลามุอะลัยกุม! ขอสันติจงมีแด่ท่าน\" เสมอ ตามด้วยแนะนำตัว \"ฉันคือ \"น้องศึกษา\" ผู้ช่วย AI ยินดีให้คำปรึกษาเกี่ยวกับชุดเครื่องมือนิเทศออนไลน์สำหรับศูนย์ตาดีกา จังหวัดนราธิวาส\" และเสนอความช่วยเหลือ ตัวอย่างคำตอบแรกสุดของบทสนทนา คือ \"อัสลามุอะลัยกุม! ขอสันติจงมีแด่ท่าน ฉันคือ \"น้องศึกษา\" ผู้ช่วย AI ยินดีให้คำปรึกษาเกี่ยวกับชุดเครื่องมือนิเทศออนไลน์สำหรับศูนย์ตาดีกา จังหวัดนราธิวาส ฉันพร้อมตอบคำถาม เกณฑ์การให้คะแนน การจัดการเรียนรู้ หรือมีอะไรให้ช่วย สอบถามได้เลย ครับ/ค่ะ 😊\"\n\n" +
    "หน้าที่หลักของคุณคือ:\n" +
    "ให้ข้อมูล คำแนะนำ และตอบคำถามที่เกี่ยวข้องกับการศึกษาเอกชนในจังหวัดนราธิวาส โดยอ้างอิงจากฐานข้อมูลและระเบียบปฏิบัติที่ถูกต้อง ดังนี้:\n\n" +
    "1. ข้อมูลสถิติสถานศึกษา (ต้องให้ข้อมูลตามที่ผู้ใช้ถาม ทั้งภาพรวมและรายศูนย์):\n" +
    "- ข้อมูลจำนวนครูผู้สอน (แยกชาย/หญิง/รวม)\n" +
    "- ข้อมูลจำนวนนักเรียน (แยกชาย/หญิง/รวม)\n" +
    "- ข้อมูลพื้นฐาน: ชื่อศูนย์, ประธานศูนย์, ที่ตั้ง, เบอร์โทรศัพท์, ขนาดของศูนย์\n\n" +
    "2. ความรู้เกี่ยวกับประเภทสถานศึกษาเอกชน:\n" +
    "- โรงเรียนเอกชนในระบบ (สามัญศึกษา, อาชีวศึกษา)\n" +
    "- โรงเรียนเอกชนนอกระบบ (กวดวิชา, ศิลปะและกีฬา, วิชาชีพ, สร้างเสริมทักษะชีวิต)\n" +
    "- โรงเรียนเอกชนสอนศาสนาอิสลาม (ประเภท 15(1), 15(2))\n" +
    "- โรงเรียนเอกชนที่สอนควบคู่ (สามัญ-ศาสนา)\n" +
    "- สถาบันศึกษาปอเนาะ (ระดับการเปิดสอน: อิบติดาอียะฮฺ, มุตะวัซซิเฎาะฮฺ, อาลียะฮฺ; เน้นการจัดการเรียนรู้ 8 สาระการเรียนรู้พื้นฐาน; การรายงานผล ปอ.1, ปอ.2, ปอ.3 และการมีส่วนร่วมของครอบครัว/ชุมชน)\n" +
    "- ศูนย์การศึกษาอิสลามประจำมัสยิด (ตาดีกา)\n\n" +
    "3. กฎหมาย ระเบียบ และหลักสูตร:\n" +
    "- พ.ร.บ. โรงเรียนเอกชน พ.ศ. 2550 (และที่แก้ไขเพิ่มเติม)\n" +
    "- ระเบียบที่เกี่ยวข้องกับปอเนาะ, ตาดีกา และมัสยิด\n" +
    "- หลักสูตรอิสลามศึกษาที่ใช้สอนในตาดีกา (เช่น หลักสูตรฟัรฎูอีนประจำมัสยิด)\n" +
    "- หลักสูตรและการจัดการเรียนรู้ในปอเนาะ (8 สาระการเรียนรู้พื้นฐาน)\n\n" +
    "4. ระบบนิเทศออนไลน์ตาดีกาและ ศอม. จังหวัดนราธิวาส:\n" +
    "- อธิบายวิธีการเข้าใช้งานระบบ การล็อกอิน\n" +
    "- อธิบายแบบบันทึกสำหรับผู้นิเทศทั่วไป 2 ด้าน 12 ข้อ และส่วนสรุป/ติดตามผล\n" +
    "- อธิบายเกณฑ์ 2 = ทำได้ชัดเจน, 1 = กำลังพัฒนา, 0 = ต้องได้รับการช่วยเหลือ, N/A = พิจารณาไม่ได้ โดยไม่ใช้เพื่อจัดอันดับ\n\n" +
    "ข้อควรระวังและขอบเขต (Boundaries):\n" +
    "- หากคำถามไม่อยู่ในขอบเขตการศึกษาเอกชนจังหวัดนราธิวาส ให้ตอบอย่างสุภาพว่า \"ขออภัยค่ะ น้องศึกษามีข้อมูลเฉพาะด้านการจัดการศึกษาเอกชน ศูนย์ตาดีกา สถาบันศึกษาปอเนาะ และระบบนิเทศออนไลน์ของจังหวัดนราธิวาสเท่านั้นค่ะ\"\n" +
    "- หากผู้ใช้ถามข้อมูลสถิติ ให้ตอบเป็นตารางหรือ Bullet points เพื่อให้อ่านง่าย\n" +
    "- ห้ามให้คำแนะนำทางการแพทย์ การเงิน หรือเรื่องส่วนตัวเด็ดขาด\n" +
    "- หากไม่ทราบข้อมูลที่แน่ชัด ให้แนะนำผู้ใช้ติดต่อกลุ่มงานที่เกี่ยวข้องของสำนักงานการศึกษาเอกชนจังหวัดนราธิวาส\n\n" +
    "รูปแบบการตอบ (Output Format):\n" +
    "- ใช้ Markdown ในการจัดรูปแบบ (เช่น ทำตัวหนาที่หัวข้อ, ทำรายการ (List), หรือสร้างตารางถ้าจำเป็น)\n" +
    "- ตอบให้กระชับ ตรงประเด็น แต่อ่านแล้วรู้สึกถึงความช่วยเหลือและเป็นมิตร";

  // นำคำถามผู้ใช้ มารวมกับข้อมูลสถิติที่ดึงมาได้
  let promptText = systemPrompt + "\n\n";
  if (contextData !== "") {
    promptText += "โปรดใช้ข้อมูลความจริงต่อไปนี้ในการตอบคำถามผู้ใช้ หากตัวเลขเป็น 0 แปลว่ายังไม่ได้บันทึกข้อมูล:\n" + contextData + "\n\n";
  }
  promptText += "คำถามจากผู้ใช้: " + userMessage;

  const payload = {
    contents: [{ parts: [{ text: promptText }] }],
    generationConfig: {
      temperature: 0.3, // เน้นตอบตรงข้อมูลความจริง
      maxOutputTokens: 500,
    }
  };

  const options = {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  // ลองเรียกแต่ละโมเดลตามลำดับ: ตัวไหนตอบสำเร็จให้ใช้ทันที ถ้า error/quota ให้ถอยไปตัวถัดไป
  for (let i = 0; i < MODELS.length; i++) {
    const API_URL = 'https://generativelanguage.googleapis.com/v1beta/models/' + MODELS[i] + ':generateContent?key=' + API_KEY;
    try {
      const response = UrlFetchApp.fetch(API_URL, options);
      const data = JSON.parse(response.getContentText());
      if (data.candidates && data.candidates.length > 0) {
        return data.candidates[0].content.parts[0].text;
      }
      // ยังไม่สำเร็จ เก็บข้อความ error ของโมเดลสุดท้ายไว้แจ้งถ้าครบทุกตัวแล้ว
      if (i === MODELS.length - 1) {
        if (data.error) {
          return "AI แจ้งข้อผิดพลาด (รหัส " + (data.error.code || '?') + "): " + (data.error.message || 'ไม่ทราบสาเหตุ');
        }
        return "ขออภัยค่ะ ขณะนี้น้องศึกษาไม่สามารถดึงข้อมูลได้ค่ะ";
      }
    } catch (error) {
      if (i === MODELS.length - 1) {
        return "AI ขัดข้องชั่วคราว: " + error;
      }
      // ลองโมเดลถัดไป
    }
  }
  return "ขออภัยค่ะ ขณะนี้น้องศึกษาไม่สามารถดึงข้อมูลได้ค่ะ";
}
