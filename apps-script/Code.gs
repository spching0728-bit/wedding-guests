// 婚禮賓客登記 APP — 後台 API（部署成網頁應用程式，前端在 GitHub Pages）
// 試算表：婚禮賓客名單（Jiajun & Peiching）
const SSID = '1aui84f-iaSvbbWc-sPR69HlRWLhvScvm-96YUxvMG_4';
const SHEET = '賓客名單';
const STAT = '統計';
const HEAD = ['ID', '登記時間', '姓名', '關係', '出席', '人數', '小孩', '素食', '禮金', '中式喜餅', '西式喜餅', '備註'];
const DEFAULT_CATS = ['男方親戚', '女方親戚', '爸爸的朋友', '媽媽的朋友', '新郎朋友', '新娘朋友', '新郎同事', '新娘同事', '爸媽同事', '同學', '鄰居', '長輩', '其他'];
const STATUS = ['會來', '不確定', '不來'];
const LOG = '刪除與修改紀錄';      // 刪除或修改前的資料都會先存到這個分頁
const BACKUP_FOLDER = '婚禮名單備份'; // 每日備份放在試算表同一個資料夾下的這個子資料夾
const KEEP_BACKUPS = 30;           // 保留最近 30 份備份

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
    else if (p.action === 'restore') data = restoreGuest(p.id);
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
      log_('修改前', s.getRange(row, 1, 1, HEAD.length).getValues()[0]);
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
    if (row > 1) {
      log_('刪除', s.getRange(row, 1, 1, HEAD.length).getValues()[0]);
      s.deleteRow(row);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getData();
}

// ===== 防誤刪：刪除／修改紀錄 + 復原 =====

function logSheet_() {
  const ss = ss_();
  let s = ss.getSheetByName(LOG);
  if (!s) {
    s = ss.insertSheet(LOG);
    s.appendRow(['紀錄時間', '動作'].concat(HEAD));
    s.getRange(1, 1, 1, HEAD.length + 2).setFontWeight('bold');
    s.setFrozenRows(1);
  }
  return s;
}

function log_(action, rowValues) {
  const v = rowValues.map((x, i) => (i === 2 || i === 3 || i === 11) ? t_(x) : x);
  logSheet_().appendRow([new Date(), action].concat(v));
}

// 把最近一次被刪除的這位賓客放回名單
function restoreGuest(id) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const s = sheet_();
    if (rowOf_(s, id) > 1) return getData();
    const L = logSheet_();
    const last = L.getLastRow();
    if (last > 1) {
      const rows = L.getRange(2, 1, last - 1, HEAD.length + 2).getValues();
      for (let i = rows.length - 1; i >= 0; i--) {
        if (rows[i][1] === '刪除' && String(rows[i][2]) === String(id)) {
          const v = rows[i].slice(2).map((x, k) => (k === 2 || k === 3 || k === 11) ? t_(x) : x);
          s.appendRow(v);
          L.getRange(i + 2, 2).setValue('刪除（已復原）');
          break;
        }
      }
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getData();
}

// ===== 每日自動備份 =====

// 在 Apps Script 編輯器選這個函式按「執行」一次：會立刻備份一份，並設定每天凌晨 3 點自動備份
function setupBackup() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'backupNow')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('backupNow').timeBased().everyDays(1).atHour(3).inTimezone('Asia/Taipei').create();
  backupNow();
}

function backupNow() {
  const file = DriveApp.getFileById(SSID);
  const parents = file.getParents();
  const parent = parents.hasNext() ? parents.next() : DriveApp.getRootFolder();
  const it = parent.getFoldersByName(BACKUP_FOLDER);
  const folder = it.hasNext() ? it.next() : parent.createFolder(BACKUP_FOLDER);
  const stamp = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd HHmm');
  file.makeCopy(file.getName() + ' 備份 ' + stamp, folder);
  const files = [];
  const fi = folder.getFiles();
  while (fi.hasNext()) files.push(fi.next());
  files.sort((a, b) => b.getDateCreated() - a.getDateCreated());
  files.slice(KEEP_BACKUPS).forEach(f => f.setTrashed(true));
}
