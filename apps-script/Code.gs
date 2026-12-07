/**
 * 115年度小狀元讀經會考 報到後端（Google Apps Script）
 * 綁定在「115報到系統」試算表：擴充功能 → Apps Script，貼上本檔。
 * 1. 專案設定 → 指令碼屬性 → 新增 KEY = 你自訂的存取密碼
 * 2. 部署 → 新增部署作業 → 網頁應用程式：執行身分「我」、存取權「所有人」
 * 2b.（選用）再新增 VIEW_KEY = 唯讀密碼，給管理頁 /115/admin/ 使用，只能讀取統計
 * 3. 複製網頁應用程式網址，到網頁「設定」貼上，並輸入同一組 KEY
 */
var SCAN = '掃碼記錄', ROSTER = '名冊', MAXROW = 600;

function doGet(e) { return handle_((e && e.parameter) || {}); }
function doPost(e) {
  var p = {};
  try { p = JSON.parse(e.postData.contents); } catch (_) {}
  return handle_(p);
}

function handle_(p) {
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('KEY'), vkey = props.getProperty('VIEW_KEY');
  var full = key && p.key === key;
  var viewOnly = vkey && p.key === vkey && p.action === 'roster';
  if (!full && !viewOnly) return out_({ ok: false, error: 'unauthorized' });
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    switch (p.action) {
      case 'roster': return out_(state_());
      case 'checkin': return out_(checkin_(p));
      case 'undo': return out_(undo_(p));
      case 'companions': return out_(companions_(p));
      default: return out_({ ok: false, error: 'bad action' });
    }
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function roster_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(ROSTER);
  var n = sh.getLastRow() - 1;
  var v = sh.getRange(2, 1, n, 9).getValues();
  return v.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { no: Number(r[0]), name: r[1], area: r[2], ident: r[3], group: String(r[4]),
             room: r[5], comp: Number(r[6]) || 0, compIn: Number(r[8]) || 0 };
  });
}

function scans_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(SCAN);
  var v = sh.getRange(2, 1, MAXROW - 1, 1).getValues();
  var out = [];
  v.forEach(function (r) { if (r[0] !== '') out.push(Number(r[0])); });
  return out;
}

function state_() { return { ok: true, roster: roster_(), scans: scans_(), ts: new Date().getTime() }; }

function find_(no) {
  var r = roster_();
  for (var i = 0; i < r.length; i++) if (r[i].no === no) return r[i];
  return null;
}

function checkin_(p) {
  var no = parseInt(p.no, 10);
  var person = find_(no);
  if (!person) return { ok: true, status: 'unknown', no: no };
  var sh = SpreadsheetApp.getActive().getSheetByName(SCAN);
  var col = sh.getRange(2, 1, MAXROW - 1, 1).getValues();
  var dup = false, empty = -1;
  for (var i = 0; i < col.length; i++) {
    if (col[i][0] === '') { if (empty < 0) empty = i; }
    else if (Number(col[i][0]) === no) dup = true;
  }
  if (dup) return { ok: true, status: 'dup', person: person };
  if (empty < 0) return { ok: false, error: '掃碼記錄已滿' };
  var row = empty + 2;
  var c = sh.getRange(row, 1);
  c.setNumberFormat('@').setValue(('000' + no).slice(-3));
  sh.getRange(row, 11).setValue(new Date());
  return { ok: true, status: 'ok', person: person };
}

function undo_(p) {
  var no = parseInt(p.no, 10);
  var sh = SpreadsheetApp.getActive().getSheetByName(SCAN);
  var col = sh.getRange(2, 1, MAXROW - 1, 1).getValues();
  var last = -1;
  for (var i = 0; i < col.length; i++) if (col[i][0] !== '' && Number(col[i][0]) === no) last = i;
  if (last < 0) return { ok: true, status: 'none' };
  sh.getRange(last + 2, 1).clearContent();
  sh.getRange(last + 2, 11).clearContent();
  return { ok: true, status: 'undone' };
}

function companions_(p) {
  var no = parseInt(p.no, 10), n = Math.max(0, Math.min(20, parseInt(p.n, 10) || 0));
  var sh = SpreadsheetApp.getActive().getSheetByName(ROSTER);
  var ids = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) {
    if (Number(ids[i][0]) === no) { sh.getRange(i + 2, 9).setValue(n); return { ok: true, n: n }; }
  }
  return { ok: false, error: 'not found' };
}
