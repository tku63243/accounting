/**
 * 記帳 App － Google Sheets 後端
 * 用法：在 Google 試算表「擴充功能 → Apps Script」貼上本檔，執行一次 setup()，再部署為網頁應用程式。
 */

// 選填：設定一組金鑰，app 的「設定 → 同步」也要填一樣的值。留空 = 不檢查。
const API_KEY = '';

const SHEET_RECORDS = '記帳記錄';
const SHEET_RECURRING = '固定扣款';
const SHEET_CONFIG = '_設定';
const HEADERS = ['ID', '日期', '金額', '大類', '子類', '付款方式', '付款細項', '備註', '來源', '固定扣款ID', '標籤ID', '付款ID', '更新時間'];

/* ---------- 一次性設定 ---------- */
function setup() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone('Asia/Taipei');
  let sh = ss.getSheetByName(SHEET_RECORDS) || ss.insertSheet(SHEET_RECORDS);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange('B:B').setNumberFormat('yyyy-mm-dd');
  sh.getRange('C:C').setNumberFormat('#,##0');
  sh.hideColumns(10, 4); // 固定扣款ID、標籤ID、付款ID、更新時間 為系統欄位
  if (!ss.getSheetByName(SHEET_RECURRING)) ss.insertSheet(SHEET_RECURRING);
  let cf = ss.getSheetByName(SHEET_CONFIG) || ss.insertSheet(SHEET_CONFIG);
  cf.hideSheet();
  const def = ss.getSheetByName('工作表1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);

  // 每天凌晨 1 點自動入帳固定扣款
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'dailyRecurring') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyRecurring').timeBased().everyDays(1).atHour(1).inTimezone('Asia/Taipei').create();
}

function dailyRecurring() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { runRecurring_(); } finally { lock.releaseLock(); }
}

/* ---------- Web API ---------- */
function doGet(e) {
  if (API_KEY && (e.parameter.key || '') !== API_KEY) return json_({ ok: false, error: '金鑰錯誤' });
  return json_({ ok: true, records: readRecords_(), config: getKV_('config') });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: '格式錯誤' }); }
  if (API_KEY && body.key !== API_KEY) return json_({ ok: false, error: '金鑰錯誤' });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (body.action === 'sync') {
      if (body.config) saveConfig_(body.config);
      applyOps_(body.ops || []);
      runRecurring_();
      return json_({ ok: true, records: readRecords_(), config: getKV_('config') });
    }
    return json_({ ok: false, error: '未知動作' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- 記錄 ---------- */
function recSheet_() { return SpreadsheetApp.getActive().getSheetByName(SHEET_RECORDS); }

function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone(); }

function fmtDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'yyyy-MM-dd');
  return String(v);
}

function readRecords_() {
  const sh = recSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, HEADERS.length).getValues()
    .filter(r => r[0])
    .map(r => ({
      id: String(r[0]), date: fmtDate_(r[1]), amount: Number(r[2]) || 0,
      note: String(r[7] || ''), source: r[8] === '固定扣款' ? 'recurring' : 'manual',
      rid: String(r[9] || ''), tagId: String(r[10] || ''), payId: String(r[11] || ''),
      updatedAt: Number(r[12]) || 0
    }));
}

function rowFor_(rec, cfg) {
  const t = findNode_(cfg ? cfg.tags : [], rec.tagId);
  const p = findNode_(cfg ? cfg.payments : [], rec.payId);
  return [rec.id, rec.date, Number(rec.amount) || 0,
    t.main, t.sub, p.main, p.sub, rec.note || '',
    rec.source === 'recurring' ? '固定扣款' : '手動', rec.rid || '',
    rec.tagId || '', rec.payId || '', rec.updatedAt || Date.now()];
}

function findNode_(tree, id) {
  for (const m of (tree || [])) {
    if (m.id === id) return { main: m.name, sub: '' };
    for (const c of (m.children || [])) if (c.id === id) return { main: m.name, sub: c.name };
  }
  return { main: '', sub: '' };
}

function idRowMap_(sh) {
  const map = {};
  const n = sh.getLastRow() - 1;
  if (n < 1) return map;
  sh.getRange(2, 1, n, 1).getValues().forEach((r, i) => { if (r[0]) map[String(r[0])] = i + 2; });
  return map;
}

function applyOps_(ops) {
  if (!ops.length) return;
  const sh = recSheet_();
  const cfg = getKV_('config');
  const skipped = getKV_('skipped') || [];
  let map = idRowMap_(sh);
  const appends = [];
  const delIds = new Set();
  ops.forEach(op => {
    if (op.type === 'upsert' && op.record) {
      delIds.delete(op.record.id);
      const row = rowFor_(op.record, cfg);
      if (map[op.record.id]) sh.getRange(map[op.record.id], 1, 1, HEADERS.length).setValues([row]);
      else {
        const i = appends.findIndex(a => a[0] === op.record.id);
        if (i >= 0) appends[i] = row; else appends.push(row);
      }
    } else if (op.type === 'delete' && op.id) {
      delIds.add(op.id);
      const i = appends.findIndex(a => a[0] === op.id);
      if (i >= 0) appends.splice(i, 1);
      // 刪除固定扣款產生的記錄時，記住它，避免下次又被自動補回
      if (op.id.indexOf('r_') === 0 && skipped.indexOf(op.id) < 0) skipped.push(op.id);
    }
  });
  if (appends.length) sh.getRange(sh.getLastRow() + 1, 1, appends.length, HEADERS.length).setValues(appends);
  if (delIds.size) {
    map = idRowMap_(sh);
    Object.keys(map).filter(id => delIds.has(id)).map(id => map[id])
      .sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
  }
  setKV_('skipped', skipped);
  sortRecords_();
}

function sortRecords_() {
  const sh = recSheet_();
  const n = sh.getLastRow() - 1;
  if (n > 1) sh.getRange(2, 1, n, HEADERS.length).sort([{ column: 2, ascending: true }, { column: 13, ascending: true }]);
}

/* ---------- 設定 ---------- */
function getKV_(key) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_CONFIG);
  const n = sh.getLastRow();
  if (n < 1) return null;
  const rows = sh.getRange(1, 1, n, 2).getValues();
  for (const r of rows) if (r[0] === key) { try { return JSON.parse(r[1]); } catch (e) { return null; } }
  return null;
}

function setKV_(key, val) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_CONFIG);
  const n = sh.getLastRow();
  const s = JSON.stringify(val);
  if (n > 0) {
    const keys = sh.getRange(1, 1, n, 1).getValues();
    for (let i = 0; i < keys.length; i++) if (keys[i][0] === key) { sh.getRange(i + 1, 2).setValue(s); return; }
  }
  sh.appendRow([key, s]);
}

function saveConfig_(cfg) {
  const old = getKV_('config');
  if (old && (old.updatedAt || 0) > (cfg.updatedAt || 0)) return; // 伺服器上的較新，保留
  setKV_('config', cfg);
  refreshNames_(cfg);
  mirrorRecurring_(cfg);
}

// 標籤或付款方式改名後，同步更新試算表上的名稱欄
function refreshNames_(cfg) {
  const sh = recSheet_();
  const n = sh.getLastRow() - 1;
  if (n < 1) return;
  const data = sh.getRange(2, 4, n, 9).getValues(); // D..L
  let changed = false;
  data.forEach(r => {
    const t = findNode_(cfg.tags, String(r[7]));
    const p = findNode_(cfg.payments, String(r[8]));
    if (t.main && (r[0] !== t.main || r[1] !== t.sub)) { r[0] = t.main; r[1] = t.sub; changed = true; }
    if (p.main && (r[2] !== p.main || r[3] !== p.sub)) { r[2] = p.main; r[3] = p.sub; changed = true; }
  });
  if (changed) sh.getRange(2, 4, n, 9).setValues(data);
}

function mirrorRecurring_(cfg) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET_RECURRING);
  sh.clear();
  const head = ['名稱', '金額', '頻率', '扣款日', '大類', '子類', '付款方式', '付款細項', '開始日', '結束日', '啟用'];
  const rows = (cfg.recurring || []).map(r => {
    const t = findNode_(cfg.tags, r.tagId), p = findNode_(cfg.payments, r.payId);
    return [r.name, r.amount, r.freq === 'yearly' ? '每年' : '每月',
      r.freq === 'yearly' ? r.month + '/' + r.day : '每月 ' + r.day + ' 日',
      t.main, t.sub, p.main, p.sub, r.start || '', r.end || '', r.active ? '是' : '否'];
  });
  sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
  if (rows.length) sh.getRange(2, 1, rows.length, head.length).setValues(rows);
}

/* ---------- 固定扣款自動入帳 ---------- */
function pad_(n) { return (n < 10 ? '0' : '') + n; }
function dim_(y, m) { return new Date(y, m, 0).getDate(); } // m: 1-12

// 回傳某筆固定扣款從開始日到 today（含）所有扣款日
function occurrences_(r, today) {
  const out = [];
  if (!r.start) return out;
  const [sy, sm] = r.start.split('-').map(Number);
  const [ty, tm] = today.split('-').map(Number);
  const day = Number(r.day) || 1;
  const push = (y, m) => {
    const d = y + '-' + pad_(m) + '-' + pad_(Math.min(day, dim_(y, m)));
    if (d >= r.start && d <= today && (!r.end || d <= r.end)) out.push(d);
  };
  if (r.freq === 'yearly') {
    for (let y = sy; y <= ty; y++) push(y, Number(r.month) || 1);
  } else {
    for (let y = sy, m = sm; y < ty || (y === ty && m <= tm); m === 12 ? (y++, m = 1) : m++) push(y, m);
  }
  return out;
}

function runRecurring_() {
  const cfg = getKV_('config');
  if (!cfg || !cfg.recurring || !cfg.recurring.length) return;
  const today = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');
  const sh = recSheet_();
  const exists = idRowMap_(sh);
  const skipped = new Set(getKV_('skipped') || []);
  const rows = [];
  cfg.recurring.filter(r => r.active).forEach(r => {
    occurrences_(r, today).forEach(d => {
      const id = 'r_' + r.id + '_' + d;
      if (exists[id] || skipped.has(id)) return;
      rows.push(rowFor_({ id, date: d, amount: r.amount, tagId: r.tagId, payId: r.payId,
        note: r.name, source: 'recurring', rid: r.id, updatedAt: Date.now() }, cfg));
    });
  });
  if (rows.length) {
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);
    sortRecords_();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
