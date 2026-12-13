// Diabetes Challenge - Google Apps Script (รับ/ส่งข้อมูลกับแอป)
const ADMIN_CODE = '287900';          // ต้องตรงกับ ADMIN_CODE ใน index.html
const SHEET_ID = '12bYlotXj17DFVDzc449yupZz9jdMHyTH5FiOMbxbr90'; // Google Sheet ของโครงการ
const DTX_FOLDER = 'DiabetesSmart_DTX';

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function text(s) { return ContentService.createTextOutput(s); }

// ---------- อ่านข้อมูล (GET) ----------
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'patients') {                       // ทะเบียนผู้รับบริการ (เจ้าหน้าที่)
    if (p.key !== ADMIN_CODE) return json({ ok: false });
    return json({ ok: true, patients: listPatients() });
  }
  if (p.action === 'eval' && p.code) return json({ ok: true, evals: listEvals(p.code) });
  if (p.action === 'salt') {                           // เปลี่ยนเครื่อง: ขอ salt ของรหัสผู้รับบริการ
    const u = findUser(p.code);
    if (!u) return json({ ok: false });
    return json({ ok: true, salt: u.salt, name: u.name, reset: u.hash === '' });
  }
  if (p.action === 'restore') return json(restore(p.code, p.hash || ''));
  if (p.action === 'resetpin') {                       // เจ้าหน้าที่รีเซ็ต PIN
    if (p.key !== ADMIN_CODE) return json({ ok: false });
    return json({ ok: resetPin(p.code) });
  }
  return text('Diabetes Smart API OK');
}

// ---------- บันทึกข้อมูล (POST) ----------
function doPost(e) {
  try {
    saveData(e.postData.contents);
    return text('ok');
  } catch (err) {
    return text('err:' + err);
  }
}

const SHEETS = {
  register: ['เวลา', 'รหัสผู้รับบริการ', 'ชื่อ', 'salt', 'PIN hash'],
  log:      ['เวลา', 'รหัสผู้รับบริการ', 'ชื่อ', 'วันที่', 'ข้อที่ทำ', 'คะแนน', 'รายละเอียด'],
  dtx:      ['เวลา', 'รหัสผู้รับบริการ', 'ชื่อ', 'วันที่', 'DTX (mg/dL)', 'ผล', 'คะแนน', 'ลิงก์รูป'],
  eval:     ['เวลา', 'รหัสผู้รับบริการ', 'ชื่อ', 'วันที่ประเมิน', 'HbA1c', 'HbA1c ครั้งก่อน', 'มาตามนัด', 'หยุดยา']
};
const TITLES = { register: 'ผู้ใช้', log: 'บันทึกรายวัน', dtx: 'DTX', eval: 'ผลประเมิน' };

function getSheet(type) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sh = ss.getSheetByName(TITLES[type]) || ss.insertSheet(TITLES[type]);
  if (sh.getLastRow() === 0) sh.appendRow(SHEETS[type]);
  else sh.getRange(1, 1, 1, SHEETS[type].length).setValues([SHEETS[type]]);
  if (type === 'register') sh.getRange('D:E').setNumberFormat('@');   // เก็บ salt/hash เป็นข้อความ
  return sh;
}

function dstr(v) {
  return v instanceof Date ? Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd') : String(v);
}

// ---------- ผู้ใช้ ----------
function findUser(code) {
  if (!code) return null;
  const sh = getSheet('register');
  const vals = sh.getDataRange().getValues();
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][1]) === code) {
      return { row: r + 1, sh: sh, name: String(vals[r][2]), salt: String(vals[r][3] || ''), hash: String(vals[r][4] || '') };
    }
  }
  return null;
}

function listPatients() {
  const reg = getSheet('register').getDataRange().getValues();
  const logs = getSheet('log').getDataRange().getValues();
  const last = {};
  for (let r = 1; r < logs.length; r++) {
    const c = String(logs[r][1]), d = dstr(logs[r][3]);
    if (!last[c] || d > last[c]) last[c] = d;
  }
  const seen = {}, out = [];
  for (let r = 1; r < reg.length; r++) {
    const code = String(reg[r][1]);
    if (!code || seen[code]) continue;
    seen[code] = 1;
    out.push({ code: code, name: String(reg[r][2]), created: dstr(reg[r][0]).slice(0, 10),
               last: last[code] || '', noPin: String(reg[r][4] || '') === '' });
  }
  return out;
}

function resetPin(code) {
  const u = findUser(code);
  if (!u) return false;
  u.sh.getRange(u.row, 4, 1, 2).setValues([['', '']]);
  PropertiesService.getScriptProperties().deleteProperty('f_' + code);
  return true;
}

// เปลี่ยนเครื่อง: ตรวจ PIN (เทียบ hash) แล้วส่งข้อมูลเดิมกลับ  (ผิด 8 ครั้ง ล็อก 15 นาที)
function restore(code, hash) {
  const u = findUser(code);
  if (!u) return { ok: false };
  const props = PropertiesService.getScriptProperties(), key = 'f_' + code, win = 15 * 60 * 1000;
  const f = JSON.parse(props.getProperty(key) || '{"n":0,"t":0}');
  if (f.n >= 8 && Date.now() - f.t < win) return { ok: false, locked: true };
  const good = (u.hash === '' && hash === '') || (u.hash !== '' && u.hash === hash);
  if (!good) {
    f.n = (Date.now() - f.t < win ? f.n : 0) + 1;
    f.t = Date.now();
    props.setProperty(key, JSON.stringify(f));
    return { ok: false };
  }
  props.deleteProperty(key);
  return { ok: true, name: u.name, logs: listLogs(code), dtx: listDtx(code), evals: listEvals(code) };
}

function listLogs(code) {
  const vals = getSheet('log').getDataRange().getValues();
  const out = [];
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][1]) !== code) continue;
    const items = String(vals[r][4]).split(',').filter(function (x) { return x !== ''; })
      .map(function (x) { return Number(x) - 1; }).filter(function (x) { return x >= 0; });
    out.push({ date: dstr(vals[r][3]), items: items });
  }
  return out;
}

function listDtx(code) {
  const vals = getSheet('dtx').getDataRange().getValues();
  const out = [];
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][1]) !== code) continue;
    out.push({ date: dstr(vals[r][3]), v: Number(vals[r][4]), pts: Number(vals[r][6]) || 0 });
  }
  return out;
}

function listEvals(code) {
  const vals = getSheet('eval').getDataRange().getValues();
  const out = [];
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][1]) !== code) continue;
    out.push({
      date: dstr(vals[r][3]),
      cur: vals[r][4] === '' ? null : Number(vals[r][4]),
      prev: vals[r][5] === '' ? null : Number(vals[r][5]),
      att: vals[r][6] === 'ใช่',
      stop: vals[r][7] === 'ใช่'
    });
  }
  return out;
}

// ---------- บันทึก ----------
function saveData(jsonStr) {
  const d = JSON.parse(jsonStr);
  if (!SHEETS[d.type]) return;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = getSheet(d.type);
    const now = new Date();

    if (d.type === 'register') {
      const u = findUser(d.code);
      if (!u) {
        sh.appendRow([now, d.code, d.name, d.salt || '', d.hash || '']);
      } else {
        if (d.name) sh.getRange(u.row, 3).setValue(d.name);
        if (u.hash === '' && d.hash) sh.getRange(u.row, 4, 1, 2).setValues([[d.salt || '', d.hash]]);  // ตั้ง PIN ได้เมื่อยังว่าง/ถูกรีเซ็ตเท่านั้น
      }

    } else if (d.type === 'log') {
      const items = d.items || [];
      upsert(sh, [now, d.code, d.name, "'" + d.date, items.map(function (i) { return i + 1; }).join(','), items.length, d.summary || ''], d.code, d.date);

    } else if (d.type === 'dtx') {
      let link = '';
      if (d.photo) link = savePhoto(d.photo, d.code + '_' + d.date + '.jpg');
      upsert(sh, [now, d.code, d.name, "'" + d.date, d.value,
                  d.points > 0 ? 'ปกติ' : 'นอกเกณฑ์', d.points, link], d.code, d.date);

    } else {
      upsert(sh, [now, d.code, d.name, "'" + d.date, d.cur,
                  d.prev === null ? '' : d.prev,
                  d.att ? 'ใช่' : 'ไม่', d.stop ? 'ใช่' : 'ไม่'], d.code, d.date);
    }
  } finally {
    lock.releaseLock();
  }
}

// อัปเดตแถวเดิมของ รหัสผู้รับบริการ + วันที่ เดียวกัน ถ้าไม่มีให้เพิ่มแถวใหม่
function upsert(sh, row, code, date) {
  const vals = sh.getDataRange().getValues();
  for (let r = 1; r < vals.length; r++) {
    if (String(vals[r][1]) === code && dstr(vals[r][3]) === date) {
      // ถ้าเป็น DTX และไม่ได้ส่งรูปมาใหม่ ให้คงลิงก์รูปเดิมไว้
      if (row.length === 8 && row[7] === '' && vals[r][7]) row[7] = vals[r][7];
      sh.getRange(r + 1, 1, 1, row.length).setValues([row]);
      return;
    }
  }
  sh.appendRow(row);
}

function savePhoto(dataUrl, name) {
  const m = dataUrl.match(/^data:(.+?);base64,(.*)$/);
  if (!m) return '';
  const it = DriveApp.getFoldersByName(DTX_FOLDER);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(DTX_FOLDER);
  return folder.createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name)).getUrl();
}

// ทดสอบการเขียนชีท: เลือกฟังก์ชัน testWrite แล้วกด ▶ เรียกใช้ (ลบแถวทดสอบ DM00000 ทิ้งภายหลัง)
function testWrite() {
  saveData(JSON.stringify({ type: 'register', code: 'DM00000', name: 'ทดสอบระบบ', salt: 'abc', hash: 'x' }));
  saveData(JSON.stringify({ type: 'log', code: 'DM00000', name: 'ทดสอบระบบ', date: '2026-01-01', items: [0, 1], summary: 'ทดสอบ' }));
  saveData(JSON.stringify({ type: 'eval', code: 'DM00000', name: 'ทดสอบระบบ', date: '2026-01-01', cur: 6.4, prev: 7.1, att: true, stop: false }));
}
