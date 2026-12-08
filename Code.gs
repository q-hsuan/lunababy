// ================== 只需要改這兩行 ==================
// 家人打開 app 時要輸入的密碼（請改成你們自己的）
const FAMILY_PASSWORD = '請改成家庭密碼';
// 有狀況時要寄提醒的 Email，多個用逗號分開；留空就不寄
const NOTIFY_EMAILS = '';
// ====================================================

const TZ = 'Asia/Taipei';
const LOG_SHEET = '紀錄', STOCK_SHEET = '庫存', SET_SHEET = '設定';
const LOG_H = ['id', 'ts', '時間', '項目', '誰記錄', '內容', '備註'];
const STOCK_H = ['id', '名稱', '資料'];
const KIND_NAME = {food:'吃飯', water:'喝水', pee:'尿尿', poop:'便便', vomit:'嘔吐', mood:'精神', weight:'體重', teeth:'牙齒', lab:'就醫檢驗', med:'吃藥看醫生'};

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Luna 照護日記')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// 第一次安裝時，在編輯器選這個函式按「執行」
function setup() {
  sheet_(LOG_SHEET, LOG_H);
  const st = sheet_(STOCK_SHEET, STOCK_H);
  if (st.getLastRow() < 2) {
    [['乾飼料', '包', 7], ['主食罐', '罐', 5], ['貓砂', '包', 7]].forEach(function (r, i) {
      const item = {name: r[0], unit: r[1], qty: '', perDay: '', low: r[2], buyUrl: '', countedAt: Date.now(), order: null, sort: i + 1};
      st.appendRow([Utilities.getUuid(), r[0], JSON.stringify(item)]);
    });
  }
  sheet_(SET_SHEET, ['項目', '內容']);
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'dailyCheck') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyCheck').timeBased().everyDays(1).atHour(20).inTimezone(TZ).create();
  MailApp.getRemainingDailyQuota(); // 讓 Google 一併詢問寄信權限
  folder_(); // 建立放照片的資料夾，並詢問雲端硬碟權限
}

function sheet_(name, header) {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName(name);
  if (!s) { s = ss.insertSheet(name); s.appendRow(header); s.setFrozenRows(1); }
  return s;
}
function check_(pw) {
  if (String(pw || '') !== FAMILY_PASSWORD) throw new Error('密碼錯誤');
}
function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
function rowsOf_(s) {
  const n = s.getLastRow();
  return n < 2 ? [] : s.getRange(2, 1, n - 1, s.getLastColumn()).getValues();
}

// ---------- 讀取 ----------
function getAll(pw) {
  check_(pw);
  const since = 0; // 讀取全部紀錄
  const logs = rowsOf_(sheet_(LOG_SHEET, LOG_H)).filter(function (r) { return Number(r[1]) >= since; }).map(function (r) {
    let v = {}; try { v = JSON.parse(r[5] || '{}'); } catch (e) {}
    const kn = String(r[3]), key = Object.keys(KIND_NAME).filter(function (k) { return KIND_NAME[k] === kn; })[0] || kn;
    return {id: String(r[0]), ts: Number(r[1]), kind: key, by: String(r[4]), v: v, note: String(r[6] || '')};
  }).sort(function (a, b) { return b.ts - a.ts; });
  const stock = rowsOf_(sheet_(STOCK_SHEET, STOCK_H)).map(function (r) {
    let d = {}; try { d = JSON.parse(r[2] || '{}'); } catch (e) {}
    d.id = String(r[0]); return d;
  }).sort(function (a, b) { return (a.sort || 0) - (b.sort || 0); });
  return {logs: logs, stock: stock, board: getSetting_('board')};
}
function getSetting_(key) {
  const rows = rowsOf_(sheet_(SET_SHEET, ['項目', '內容']));
  for (let i = 0; i < rows.length; i++) if (rows[i][0] === key) { try { return JSON.parse(rows[i][1]); } catch (e) { return null; } }
  return null;
}

// ---------- 紀錄 ----------
function addLog(pw, e) {
  check_(pw);
  if (!KIND_NAME[e.kind]) throw new Error('未知的項目');
  const id = Utilities.getUuid(), ts = Number(e.ts) || Date.now();
  withLock_(function () {
    sheet_(LOG_SHEET, LOG_H).appendRow([id, ts, Utilities.formatDate(new Date(ts), TZ, 'yyyy/MM/dd HH:mm'),
      KIND_NAME[e.kind], String(e.by || '家人').slice(0, 20), JSON.stringify(e.v || {}), String(e.note || '').slice(0, 300)]);
  });
  try { alertFor_(e); } catch (err) { console.log(err); }
  return {id: id, data: getAll(pw)};
}
function deleteLog(pw, id) {
  check_(pw);
  withLock_(function () { deleteById_(sheet_(LOG_SHEET, LOG_H), id); });
  return getAll(pw);
}
function deleteById_(s, id) {
  const rows = rowsOf_(s);
  for (let i = rows.length - 1; i >= 0; i--) if (String(rows[i][0]) === String(id)) { s.deleteRow(i + 2); return; }
}

// ---------- 照片（存在你雲端硬碟的「Luna 照護照片」資料夾） ----------
function folder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('photoFolder');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const f = DriveApp.createFolder('Luna 照護照片');
  props.setProperty('photoFolder', f.getId());
  return f;
}
function uploadPhoto(pw, dataUrl) {
  check_(pw);
  const m = String(dataUrl).match(/^data:(image\/(jpeg|png|webp));base64,(.+)$/);
  if (!m) throw new Error('照片格式不對');
  const bytes = Utilities.base64Decode(m[3]);
  if (bytes.length > 5e6) throw new Error('照片太大');
  const name = 'Luna_' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd_HHmmss') + '.' + (m[2] === 'jpeg' ? 'jpg' : m[2]);
  return folder_().createFile(Utilities.newBlob(bytes, m[1], name)).getId();
}
function getPhoto(pw, id) {
  check_(pw);
  const f = DriveApp.getFileById(String(id)), fid = folder_().getId();
  let ok = false;
  const ps = f.getParents();
  while (ps.hasNext()) if (ps.next().getId() === fid) ok = true;
  if (!ok) throw new Error('找不到照片');
  const b = f.getBlob();
  return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
}

// ---------- 庫存 ----------
function saveStock(pw, item) {
  check_(pw);
  const s = sheet_(STOCK_SHEET, STOCK_H);
  withLock_(function () {
    const id = item.id || Utilities.getUuid();
    const d = Object.assign({}, item); delete d.id;
    const rows = rowsOf_(s);
    for (let i = 0; i < rows.length; i++) if (String(rows[i][0]) === id) {
      s.getRange(i + 2, 1, 1, 3).setValues([[id, d.name, JSON.stringify(d)]]); return;
    }
    s.appendRow([id, d.name, JSON.stringify(d)]);
  });
  return getAll(pw);
}
function deleteStock(pw, id) {
  check_(pw);
  withLock_(function () { deleteById_(sheet_(STOCK_SHEET, STOCK_H), id); });
  return getAll(pw);
}

// ---------- 交代事項 ----------
function saveBoard(pw, b) {
  check_(pw);
  const s = sheet_(SET_SHEET, ['項目', '內容']);
  const val = JSON.stringify({text: String(b.text || '').slice(0, 1000), by: String(b.by || ''), ts: Date.now()});
  withLock_(function () {
    const rows = rowsOf_(s);
    for (let i = 0; i < rows.length; i++) if (rows[i][0] === 'board') { s.getRange(i + 2, 2).setValue(val); return; }
    s.appendRow(['board', val]);
  });
  return getAll(pw);
}

// ---------- Email 提醒 ----------
function mail_(subject, body) {
  const to = NOTIFY_EMAILS.split(',').map(function (x) { return x.trim(); }).filter(String).join(',');
  if (!to) return;
  const url = ScriptApp.getService().getUrl();
  MailApp.sendEmail(to, '【Luna】' + subject, body + (url ? '\n\n打開 app：' + url : ''));
}
function alertFor_(e) {
  const v = e.v || {}, who = e.by || '家人', bad = [];
  if (e.kind === 'vomit') bad.push('吐了' + (v.what ? '（' + v.what + '）' : ''));
  if (e.kind === 'poop' && v.shape === '拉肚子') bad.push('拉肚子');
  if (e.kind === 'mood' && v.lv === '不舒服') bad.push('看起來不舒服');
  if (e.kind === 'food' && v.amt === '沒吃') bad.push('有一餐沒吃');
  if (v.odd && v.odd.length) bad.push(KIND_NAME[e.kind] + '異常：' + v.odd.join('、'));
  if (!bad.length) return;
  mail_(bad.join('，'), who + ' 剛剛記錄：Luna ' + bad.join('，') + (e.note ? '\n備註：' + e.note : ''));
}
// 每天晚上 8 點自動檢查（setup 會幫你設定）
function dailyCheck() {
  const d = getAll(FAMILY_PASSWORD), msgs = [];
  const lastPoop = d.logs.filter(function (e) { return e.kind === 'poop'; })[0];
  if (lastPoop && Date.now() - lastPoop.ts > 48 * 36e5) msgs.push('已經超過 2 天沒有便便紀錄');
  d.stock.forEach(function (s) {
    const q = Number(s.qty), p = Number(s.perDay);
    if (s.qty === '' || !(p > 0) || s.order) return;
    const left = q / p - (Date.now() - (s.countedAt || Date.now())) / 864e5;
    if (left <= (Number(s.low) || 5)) msgs.push(s.name + ' 快用完了（大約剩 ' + Math.max(0, Math.floor(left)) + ' 天），還沒有人下單');
  });
  if (msgs.length) mail_('今天的提醒', msgs.join('\n'));
}

// ---------- 給 GitHub Pages 版本呼叫的入口 ----------
function doPost(e) {
  const API = {getAll: getAll, addLog: addLog, deleteLog: deleteLog, saveStock: saveStock, deleteStock: deleteStock, saveBoard: saveBoard, uploadPhoto: uploadPhoto, getPhoto: getPhoto};
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const f = API[req.fn];
    if (!f) throw new Error('未知的動作');
    out = {ok: true, data: f.apply(null, req.args || [])};
  } catch (err) {
    out = {ok: false, error: String(err && err.message || err)};
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}
