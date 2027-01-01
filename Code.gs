/**
 * 家教手帳同步後端：從 Google 試算表的「擴充功能 > Apps Script」貼上。
 * 金鑰請設在「專案設定 > 指令碼屬性」，名稱 KEY。不要寫在這個檔案裡。
 * 部署：網頁應用程式，執行身分「我」，存取權「任何人」。
 */
const FIELDS = {
  students: ['id', 'name', 'rate', 'hours', 'color', 'note', 'archived', 'updated', 'deleted'],
  lessons: ['id', 'studentId', 'date', 'time', 'hours', 'rate', 'status', 'progress', 'paymentId', 'updated', 'deleted'],
  payments: ['id', 'studentId', 'date', 'count', 'amount', 'note', 'updated', 'deleted']
};

function doGet() { return reply_({ ok: true }); }

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse(e.postData.contents);
    const key = PropertiesService.getScriptProperties().getProperty('KEY');
    if (!key) throw new Error('後端尚未設定 KEY');
    if (body.key !== key) throw new Error('金鑰錯誤');
    lock.waitLock(20000);
    const data = {};
    Object.keys(FIELDS).forEach(t => { data[t] = syncTable_(t, (body.changes && body.changes[t]) || []); });
    SpreadsheetApp.flush();
    return reply_({ ok: true, data: data });
  } catch (err) {
    return reply_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function syncTable_(name, changes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(name) || ss.insertSheet(name);
  const tz = ss.getSpreadsheetTimeZone();
  const cols = sh.getLastColumn(), rows = sh.getLastRow();
  const values = cols && rows ? sh.getRange(1, 1, rows, cols).getValues() : [[]];
  const head = values[0].map(String);

  // 缺少的欄位加在最右邊，不動原有欄位
  const wanted = FIELDS[name].concat(...changes.map(r => Object.keys(r)));
  const extra = [...new Set(wanted)].filter(k => /^[A-Za-z]\w*$/.test(k) && !head.includes(k));
  if (extra.length) {
    const need = head.length + extra.length - sh.getMaxColumns();
    if (need > 0) sh.insertColumnsAfter(sh.getMaxColumns(), need);
    sh.getRange(1, head.length + 1, 1, extra.length).setValues([extra]);
    head.push(...extra);
  }

  const list = values.slice(1).map((v, i) => {
    const r = {};
    head.forEach((k, c) => { if (k) r[k] = read_(v[c], k, tz); });
    return { row: i + 2, r: r, raw: v };
  }).filter(x => x.r.id);
  const byId = {};
  list.forEach(x => { byId[x.r.id] = x; });

  let next = Math.max(rows, 1) + 1;
  changes.forEach(c => {
    if (!c.id) return;
    let x = byId[c.id];
    if (x && Number(x.r.updated) > Number(c.updated)) return; // 較新的版本優先
    if (!x) { x = byId[c.id] = { row: next++, r: {} }; list.push(x); }
    Object.assign(x.r, c);
    if (x.row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), x.row - sh.getMaxRows());
    // 只寫有名稱的欄位；純文字格式可避免日期、時間被自動轉換
    head.forEach((k, i) => { if (k && !(k in x.r)) x.r[k] = ''; });
    const range = sh.getRange(x.row, 1, 1, head.length);
    range.setNumberFormat('@').setValues([head.map((k, i) => k ? write_(x.r[k]) : x.raw ? x.raw[i] : '')]);
  });
  return list.map(x => x.r);
}

function read_(v, key, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, key === 'time' ? 'HH:mm' : 'yyyy-MM-dd');
  return typeof v === 'string' ? v.replace(/^'(?=[=+])/, '') : v;
}
function write_(v) {
  const s = v === null || v === undefined ? '' : String(v);
  return /^[=+]/.test(s) ? "'" + s : s;
}
function reply_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
