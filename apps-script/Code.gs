// 婚禮賓客登記 APP — 後台 API（部署成網頁應用程式，前端在 GitHub Pages）
// 試算表：婚禮賓客名單（Jiajun & Peiching）
const SSID = '1aui84f-iaSvbbWc-sPR69HlRWLhvScvm-96YUxvMG_4';
const SHEET = '賓客名單';
const STAT = '統計';
const HEAD = ['ID', '登記時間', '姓名', '關係', '出席', '人數', '小孩', '素食', '禮金', '中式喜餅', '西式喜餅', '備註'];
const DEFAULT_CATS = ['男方親戚', '女方親戚', '爸爸的朋友', '媽媽的朋友', '新郎朋友', '新娘朋友', '新郎同事', '新娘同事', '爸媽同事', '同學', '鄰居', '長輩', '其他'];
const STATUS = ['會來', '不確定', '不來'];

// 密碼：媽媽第一次打開 APP 時要輸入這組密碼（請自行修改）
const PIN = 'CHANGE_ME';

function doGet(e) {
  return handle_((e && e.parameter) || {});
}

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) {}
  return handle_(p);
}

function handle_(p) {
  let out;
  try {
    if (!PIN || PIN === 'CHANGE_ME' || String(p.pin) !== PIN) throw new Error('密碼錯誤');
    let data;
    if (p.action === 'save') data = saveGuest(p.guest || {});
    else if (p.action === 'delete') data = deleteGuest(p.id);
    else data = getData();
    out = { ok: true, data: data };
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function ss_() {
  return SSID ? SpreadsheetApp.openById(SSID) : SpreadsheetApp.getActive();
}

function sheet_() {
  const ss = ss_();
  let s = ss.getSheetByName(SHEET);
  if (!s) s = ss.insertSheet(SHEET);
  if (s.getLastRow() === 0) s.appendRow(HEAD);
  return s;
}

function n_(v) {
  const x = parseInt(v, 10);
  return isNaN(x) || x < 0 ? 0 : x;
}

// 避免輸入以 = + - @ 開頭的文字被試算表當成公式
function t_(v) {
  const s = String(v == null ? '' : v).trim().slice(0, 200);
  return /^[=+\-@]/.test(s) ? "'" + s : s;
}

function getData() {
  const s = sheet_();
  const last = s.getLastRow();
  const rows = last > 1 ? s.getRange(2, 1, last - 1, HEAD.length).getValues() : [];
  let perTable = 10, cats = DEFAULT_CATS;
  const st = ss_().getSheetByName(STAT);
  if (st) {
    perTable = n_(st.getRange('B3').getValue()) || 10;
    const c = st.getRange('A18:A60').getValues().map(r => String(r[0]).trim()).filter(String);
    if (c.length) cats = c;
  }
  const guests = rows.filter(r => r[0] !== '' && r[2] !== '').map(r => ({
    id: String(r[0]), name: String(r[2]), cat: String(r[3]), status: String(r[4]),
    num: n_(r[5]), kid: n_(r[6]), veg: n_(r[7]), gift: n_(r[8]), cn: n_(r[9]), wn: n_(r[10]), memo: String(r[11])
  }));
  return { perTable: perTable, cats: cats, guests: guests };
}

function rowOf_(s, id) {
  if (!id) return 0;
  const f = s.getRange('A:A').createTextFinder(String(id)).matchEntireCell(true).findNext();
  return f ? f.getRow() : 0;
}

function saveGuest(g) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sheet_();
    const num = n_(g.num);
    const values = [
      t_(g.name), t_(g.cat), STATUS.indexOf(g.status) >= 0 ? g.status : '會來',
      num, Math.min(n_(g.kid), num), Math.min(n_(g.veg), num), n_(g.gift), n_(g.cn), n_(g.wn), t_(g.memo)
    ];
    if (!values[0]) throw new Error('請填寫姓名');
    const row = rowOf_(s, g.id);
    if (row > 1) {
      s.getRange(row, 3, 1, values.length).setValues([values]);
    } else {
      s.appendRow([Utilities.getUuid().slice(0, 8), new Date()].concat(values));
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getData();
}

function deleteGuest(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sheet_();
    const row = rowOf_(s, id);
    if (row > 1) s.deleteRow(row);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getData();
}
