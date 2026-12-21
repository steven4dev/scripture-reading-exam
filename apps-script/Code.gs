/**
 * 115年度小狀元讀經會考 報到後端（Google Apps Script）
 * 綁定在「115報到系統」試算表：擴充功能 → Apps Script，貼上本檔。
 * 1. 專案設定 → 指令碼屬性 → 新增 VIEW_KEY = 管理頁密碼（只用來解鎖管理頁）
 * 2. 部署 → 新增部署作業 → 網頁應用程式：執行身分「我」、存取權「所有人」
 * 3. 複製網頁應用程式網址，用 ?u=網址 的連結開啟報到頁與管理頁一次即可記住
 * 報到頁不需密碼；請勿公開網頁應用程式網址。
 */
var SCAN = '掃碼記錄', ROSTER = '名冊', MAXROW = 600;

function doGet(e) { return handle_((e && e.parameter) || {}); }
function doPost(e) {
  var p = {};
  try { p = JSON.parse(e.postData.contents); } catch (_) {}
  return handle_(p);
}

function handle_(p) {
  if (p.action === 'verify') {
    var vkey = PropertiesService.getScriptProperties().getProperty('VIEW_KEY');
    return out_({ ok: !!(vkey && p.key === vkey), error: 'wrong password' });
  }
  /* 只讀取的動作不排隊：多台手機同時輪詢時不必互相等鎖（以前全部排同一把鎖，人一多就逾時、出現連線不穩） */
  if (READS_[p.action]) {
    try {
      switch (p.action) {
        case 'roster': return out_(state_());
        case 'teacherRoster': return out_(teacherRoster_(p));
        case 'reports': return out_(reports_(p));
        case 'staffRoster': return out_(staffState_());
        case 'staffIns': return out_(staffInsState_());
      }
    } catch (err) {
      return out_({ ok: false, error: String(err), retry: true });
    }
  }
  /* 寫入才排隊；等不到鎖時回傳 busy（JSON），前端會自動重試，不會變成網頁錯誤 */
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return out_({ ok: false, error: 'busy', retry: true });
  try {
    switch (p.action) {
      case 'roster': return out_(state_());
      case 'checkin': return out_(checkin_(p));
      case 'undo': return out_(undo_(p));
      case 'companions': return out_(companions_(p));
      case 'teacherRoster': return out_(teacherRoster_(p));
      case 'teacherSubmit': return out_(teacherSubmit_(p));
      case 'reports': return out_(reports_(p));
      case 'staffRoster': return out_(staffState_());
      case 'staffCheckin': return out_(staffCheckin_(p));
      case 'staffCheckinBatch': return out_(staffCheckinBatch_(p));
      case 'staffUndo': return out_(staffUndo_(p));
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
  /* 考官對照表：名冊 N 欄（組別）、O 欄（考官），第 2～51 列 */
  var jd = {};
  sh.getRange(2, 14, 50, 2).getValues().forEach(function (j) { if (j[0] !== '') jd[String(j[0])] = String(j[1] || ''); });
  return v.filter(function (r) { return r[0] !== ''; }).map(function (r) {
    return { no: Number(r[0]), name: r[1], area: r[2], ident: r[3], group: String(r[4]),
             room: r[5], comp: Number(r[6]) || 0, compIn: Number(r[8]) || 0, judge: jd[String(r[4])] || '' };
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


/* ================= 各區窗口：名冊確認 =================
 * 一次性設定：在 Apps Script 編輯器選 setupTeacher → 執行（需授權），
 * 會建立「師資連結」「師資回報」兩個分頁，每區產生一組不易猜的代碼與專屬連結。
 * 改過程式後記得：部署 → 管理部署作業 → 編輯 → 新版本。
 * 師資只能看到自己區的考生，回報只寫進「師資回報」，不會直接改動名冊。
 */
var TLINK = '師資連結', TREP = '師資回報';
var TEACHER_PAGE = 'https://steven4dev.github.io/scripture-reading-exam/115/teacher/';

function setupTeacher() {
  var ss = SpreadsheetApp.getActive();
  var areas = [];
  roster_().forEach(function (p) { if (areas.indexOf(p.area) < 0) areas.push(p.area); });
  var sh = ss.getSheetByName(TLINK) || ss.insertSheet(TLINK);
  var old = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) { old[r[0]] = r[1]; });
  sh.clear();
  sh.getRange(1, 1, 1, 5).setValues([['區域', '代碼', '專屬連結（傳給該區窗口）', '應回報人數', '最近回報時間']]).setFontWeight('bold');
  var url = ScriptApp.getService().getUrl();
  var rows = areas.map(function (a) {
    var t = old[a] || Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    var link = TEACHER_PAGE + '?u=' + encodeURIComponent(url) + '&a=' + encodeURIComponent(a) + '&t=' + t;
    return [a, t, link, roster_().filter(function (p) { return p.area === a; }).length, ''];
  });
  sh.getRange(2, 1, rows.length, 5).setValues(rows);
  sh.setColumnWidth(3, 420);
  var rp = ss.getSheetByName(TREP) || ss.insertSheet(TREP);
  if (rp.getLastRow() < 1) rp.getRange(1, 1, 1, 8).setValues([['時間', '區域', '流水號', '姓名', '欄位', '原值', '新值', '備註']]).setFontWeight('bold');
}

function teacherOk_(p) {
  var sh = SpreadsheetApp.getActive().getSheetByName(TLINK);
  if (!sh || !p.area || !p.token) return -1;
  var v = sh.getRange(2, 1, Math.max(1, sh.getLastRow() - 1), 2).getValues();
  for (var i = 0; i < v.length; i++) if (v[i][0] === p.area && v[i][1] === p.token) return i + 2;
  return -1;
}

function teacherRoster_(p) {
  if (teacherOk_(p) < 0) return { ok: false, error: '連結無效，請向主辦單位索取新連結' };
  var rows = roster_().filter(function (r) { return r.area === p.area; })
    .map(function (r) { return { no: r.no, name: r.name, comp: r.comp, ident: r.ident }; });
  return { ok: true, area: p.area, rows: rows };
}

function teacherSubmit_(p) {
  var row = teacherOk_(p);
  if (row < 0) return { ok: false, error: '連結無效' };
  var ss = SpreadsheetApp.getActive(), rp = ss.getSheetByName(TREP), now = new Date();
  var mine = {};
  roster_().forEach(function (r) { if (r.area === p.area) mine[r.no] = r; });
  var out = [];
  // 「組別」＝學齡組（學齡前／國小組…／國中組／高中組），對應名冊的「對象」欄
  (p.changes || []).forEach(function (c) {
    var no = parseInt(c.no, 10), r = mine[no];
    if (!r || ['姓名', '組別', '家屬人數'].indexOf(c.field) < 0) return;
    out.push([now, p.area, ('000' + no).slice(-3), r.name, c.field, String(c.from == null ? '' : c.from).slice(0, 60), String(c.to == null ? '' : c.to).slice(0, 60), '']);
  });
  var note = String(p.note || '').slice(0, 500);
  if (!out.length) out.push([now, p.area, '', '', p.allOk ? '全部正確' : '備註', '', '', note]);
  else if (note) out.push([now, p.area, '', '', '備註', '', '', note]);
  rp.getRange(rp.getLastRow() + 1, 1, out.length, 8).setValues(out);
  ss.getSheetByName(TLINK).getRange(row, 5).setValue(now);
  return { ok: true, saved: out.length };
}

/* 管理頁：各區回報狀態（需管理密碼）。同一區以「最近一次送出」為準。 */
function reports_(p) {
  var vkey = PropertiesService.getScriptProperties().getProperty('VIEW_KEY');
  if (!vkey || p.key !== vkey) return { ok: false, error: 'wrong password' };
  var ss = SpreadsheetApp.getActive(), lk = ss.getSheetByName(TLINK), rp = ss.getSheetByName(TREP);
  if (!lk) return { ok: true, areas: [], note: '尚未執行 setupTeacher' };
  var areas = lk.getRange(2, 1, Math.max(1, lk.getLastRow() - 1), 5).getValues().filter(function (r) { return r[0] !== ''; });
  var reps = rp && rp.getLastRow() > 1 ? rp.getRange(2, 1, rp.getLastRow() - 1, 8).getValues() : [];
  var out = areas.map(function (a) {
    var last = a[4] ? new Date(a[4]).getTime() : 0, items = [], note = '';
    reps.forEach(function (r) {
      if (r[1] !== a[0] || !last || Math.abs(new Date(r[0]).getTime() - last) > 1000) return;
      if (r[4] === '備註') note = r[7];
      else if (r[4] === '全部正確') { /* 無修改 */ }
      else items.push({ no: r[2], name: r[3], field: r[4], from: r[5], to: r[6] });
    });
    return { area: a[0], total: a[3], last: last, status: !last ? 'none' : (items.length ? 'changed' : 'ok'), items: items, note: note };
  });
  return { ok: true, areas: out };
}


/* ================= 工作人員報到（115/staff/） =================
 * 工作人員沒有名牌，報到頁用姓名／區班／組別搜尋後點選報到。
 * 一次性設定：在 Apps Script 編輯器選 setupStaff → 執行，會建立兩個分頁：
 *   「工作人員名冊」A 編號、B 姓名、C 類別（工作人員／考官／師資／闖關／表演）、D 區班、E 組別、F 職務、G 備註
 *   「工作人員報到」A 編號、B 姓名、C 報到時間（由報到頁寫入，撤銷時刪掉該列）
 * 名冊從匯入用 CSV 貼到「工作人員名冊」第 2 列起。同一人出現在兩個組別時兩列用同一個編號，報到一次兩組都算。
 * 名冊可隨時在試算表增刪改，報到頁 8 秒內會讀到。改過程式後記得：部署 → 管理部署作業 → 編輯 → 新版本。
 */
var STAFF = '工作人員名冊', STAFFIN = '工作人員報到';
var BACKEND_V = '20261221-staff-roster-fix'; /* staffRoster 必須讀「工作人員名冊」並回 id/cat/unit/group/role/note/meal；部署後 API 應帶 bv 此值 */
var READS_ = { roster: 1, teacherRoster: 1, reports: 1, staffRoster: 1, staffIns: 1 };

/* 名冊很少變動：快取 60 秒，輪詢只回報到紀錄＋名冊版本碼（rv），名冊有改才重抓整份 */
function staffRosterCached_() {
  var c = CacheService.getScriptCache(), s = c.get('staffRoster'), v = c.get('staffRosterV');
  if (s && v) return { rows: JSON.parse(s), rv: v };
  var rows = staffRoster_(), js = JSON.stringify(rows);
  var rv = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, js, Utilities.Charset.UTF_8)).slice(0, 12);
  try { c.putAll({ staffRoster: js, staffRosterV: rv }, 60); } catch (e) {}
  return { rows: rows, rv: rv };
}
function staffInsState_() { var r = staffRosterCached_(); return { ok: true, bv: BACKEND_V, ins: staffIns_(), rv: r.rv, ts: new Date().getTime() }; }

function setupStaff() {
  var ss = SpreadsheetApp.getActive();
  var a = ss.getSheetByName(STAFF) || ss.insertSheet(STAFF);
  if (a.getLastRow() < 1) a.getRange(1, 1, 1, 7).setValues([['序號', '姓名', '類別', '區班', '組別', '職務', '備註']]).setFontWeight('bold');
  var b = ss.getSheetByName(STAFFIN) || ss.insertSheet(STAFFIN);
  if (b.getLastRow() < 1) b.getRange(1, 1, 1, 3).setValues([['編號', '姓名', '報到時間']]).setFontWeight('bold');
}

function staffRoster_() {
  var sh = SpreadsheetApp.getActive().getSheetByName(STAFF);
  if (!sh) throw new Error('找不到「' + STAFF + '」分頁，請先執行 setupStaff');
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 7).getValues().filter(function (r) { return String(r[0]).trim() !== '' && String(r[1]).trim() !== ''; })
    .map(function (r) {
      return { id: /^S/i.test(String(r[0]).trim()) ? String(r[0]).trim().toUpperCase() : 'S' + ('00' + Number(r[0])).slice(-3), name: String(r[1]).trim(), cat: String(r[2]).trim() || '工作人員',
               unit: String(r[3]).trim(), group: String(r[4]).trim(), role: String(r[5]).trim(), note: String(r[6]).trim(), meal: !(String(r[3]).trim() === '高四' || /不計便當/.test(String(r[6]))) };
    });
}

function staffInSheet_() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(STAFFIN);
  if (!sh) { setupStaff(); sh = ss.getSheetByName(STAFFIN); }
  return sh;
}

function staffIns_() {
  var sh = staffInSheet_(), n = sh.getLastRow() - 1, out = {};
  if (n < 1) return out;
  sh.getRange(2, 1, n, 3).getValues().forEach(function (r) {
    var id = String(r[0]).trim().toUpperCase();
    if (id && !out[id]) out[id] = r[2] instanceof Date ? r[2].getTime() : 1;
  });
  return out;
}

function staffState_() { var r = staffRosterCached_(); return { ok: true, bv: BACKEND_V, staff: r.rows, rv: r.rv, ins: staffIns_(), ts: new Date().getTime() }; }

function staffCheckin_(p) {
  var id = String(p.id || '').trim().toUpperCase();
  var rows = staffRosterCached_().rows.filter(function (r) { return r.id === id; });
  if (!rows.length) rows = staffRoster_().filter(function (r) { return r.id === id; });
  if (!rows.length) return { ok: true, status: 'unknown', id: id };
  var ins = staffIns_();
  if (ins[id]) return { ok: true, status: 'dup', id: id, at: ins[id], rows: rows };
  var now = new Date();
  staffInSheet_().appendRow([id, rows[0].name, now]);
  return { ok: true, status: 'ok', id: id, at: now.getTime(), rows: rows };
}


function staffCheckinBatch_(p) {
  var ids = (p.ids || []).map(function (x) { return String(x).trim().toUpperCase(); }).filter(Boolean);
  var roster = staffRosterCached_().rows, byId = {};
  roster.forEach(function (r) { if (!byId[r.id]) byId[r.id] = r; });
  var ins = staffIns_(), now = new Date(), rows = [], done = [], dup = [], unknown = [];
  ids.forEach(function (id) {
    if (!byId[id]) { unknown.push(id); return; }
    if (ins[id]) { dup.push(id); return; }
    ins[id] = now.getTime(); rows.push([id, byId[id].name, now]); done.push(id);
  });
  if (rows.length) {
    var sh = staffInSheet_();
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, 3).setValues(rows);
  }
  return { ok: true, status: 'ok', done: done, dup: dup, unknown: unknown, at: now.getTime() };
}

function staffUndo_(p) {
  var id = String(p.id || '').trim().toUpperCase();
  var sh = staffInSheet_(), n = sh.getLastRow() - 1, k = 0;
  if (n < 1) return { ok: true, status: 'none' };
  var v = sh.getRange(2, 1, n, 1).getValues();
  for (var i = v.length - 1; i >= 0; i--) if (String(v[i][0]).trim().toUpperCase() === id) { sh.deleteRow(i + 2); k++; }
  return { ok: true, status: k ? 'undone' : 'none' };
}

/* ================= 一次性名冊更正（2026-12-18） =================
 * 用法：在 Apps Script 編輯器選 fixStaffNamesOnce → 執行一次。
 * 直接改「工作人員名冊」原始資料（B 姓名、F 職務），並同步「工作人員報到」B 姓名。
 * 可重複執行：已更正的列不會再改。執行紀錄會列出每一處變更。
 * 更正內容：
 *   1. 德容活動組負責人是劉寶珠
 *   2. 參健 林美智 → 羅美暖
 *   3. 天儲闖關組 林佩某 → 林佩諠
 *   4. 初四迎旗組 吳某益→吳叁益、張展某→張展河、楊順某→楊順翔
 */
function fixStaffNamesOnce() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(STAFF);
  if (!sh) throw new Error('找不到「' + STAFF + '」分頁');
  var n = sh.getLastRow() - 1;
  if (n < 1) { Logger.log('工作人員名冊是空的，沒有可更正的資料'); return; }
  var v = sh.getRange(2, 1, n, 7).getValues();
  var changed = [], renamedById = {};
  var derongLeader = -1, derongBaozhu = -1;

  function setName(i, newName, why) {
    var old = String(v[i][1]).trim();
    if (old === newName) return;
    v[i][1] = newName;
    sh.getRange(i + 2, 2).setValue(newName);
    var id = /^S/i.test(String(v[i][0]).trim()) ? String(v[i][0]).trim().toUpperCase() : 'S' + ('00' + Number(v[i][0])).slice(-3);
    if (id) renamedById[id] = newName;
    changed.push('第' + (i + 2) + '列 ' + why + '：' + old + ' → ' + newName);
  }
  function setRole(i, newRole, why) {
    var old = String(v[i][5]).trim();
    if (old === newRole) return;
    v[i][5] = newRole;
    sh.getRange(i + 2, 6).setValue(newRole);
    changed.push('第' + (i + 2) + '列 ' + why + '：職務「' + old + '」→「' + newRole + '」');
  }

  for (var i = 0; i < v.length; i++) {
    var name = String(v[i][1]).trim(), cat = String(v[i][2]).trim(),
        unit = String(v[i][3]).trim(), group = String(v[i][4]).trim(), role = String(v[i][5]).trim();
    if (unit === '參健' && name === '林美智') setName(i, '羅美暖', '參健');
    if (unit === '天儲' && /^林[佩姵].$/.test(name)) setName(i, '林佩諠', '天儲闖關組');
    if (unit === '初四' && /迎旗/.test(group)) {
      if (/^吳.益$/.test(name)) setName(i, '吳叁益', '初四迎旗組');
      if (/^張展.$/.test(name)) setName(i, '張展河', '初四迎旗組');
      if (/^楊順.$/.test(name)) setName(i, '楊順翔', '初四迎旗組');
    }
    if (unit === '德容' && group === '活動組') {
      if (/負責人|組長/.test(role)) derongLeader = i;
      if (String(v[i][1]).trim() === '劉寶珠') derongBaozhu = i;
    }
  }
  if (derongBaozhu >= 0) {
    setRole(derongBaozhu, '負責人', '德容活動組劉寶珠');
    if (derongLeader >= 0 && derongLeader !== derongBaozhu && String(v[derongLeader][5]).trim() === '負責人') {
      setRole(derongLeader, '', '德容活動組原負責人');
    }
  } else if (derongLeader >= 0) {
    setName(derongLeader, '劉寶珠', '德容活動組負責人');
    setRole(derongLeader, '負責人', '德容活動組負責人');
  } else {
    changed.push('注意：德容活動組找不到劉寶珠，也找不到原負責人，這一項未更正，請人工確認');
  }

  /* 已報到紀錄裡的舊姓名一併同步 */
  var inSh = ss.getSheetByName(STAFFIN);
  if (inSh && inSh.getLastRow() > 1) {
    var iv = inSh.getRange(2, 1, inSh.getLastRow() - 1, 3).getValues();
    for (var j = 0; j < iv.length; j++) {
      var iid = String(iv[j][0]).trim().toUpperCase();
      if (renamedById[iid] && String(iv[j][1]).trim() !== renamedById[iid]) {
        inSh.getRange(j + 2, 2).setValue(renamedById[iid]);
        changed.push('工作人員報到第' + (j + 2) + '列：姓名同步為 ' + renamedById[iid]);
      }
    }
  }

  try { CacheService.getScriptCache().removeAll(['staffRoster', 'staffRosterV']); } catch (e) {}
  Logger.log(changed.length ? ('共更正 ' + changed.length + ' 處：\n' + changed.join('\n')) : '沒有需要更正的資料（可能已更正過）');
}

/* ================= 高四工作人員同步（2026-12-19） =================
 * 執行 syncGaosi22Once 一次：在「工作人員名冊」分頁找 D 欄區班=高四的列，
 * 依提供順序確認 22 位、遺漏新增；S168 正確姓名為吳新暉，不要更名。
 * 注意：高四是區班值，不是分頁名稱，不要找含「高四」的分頁。
 */
function syncGaosi22Once() {
  var names = ['廖俊文','簡裕泰','毛長財','吳新暉','魏定忠','廖硯朋','黃彥瑞','曹石角','吳振安','鐘兆洪','周美月','周春美','劉秀英','黃麗雲','許玉梅','李鳳吟','江宜容','黃鳳珠','陳淑女','張美雲','吳意珠','洪秀美'];
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(STAFF); /* STAFF = 工作人員名冊 */
  if (!sh) throw new Error('找不到「' + STAFF + '」分頁');
  var n = Math.max(0, sh.getLastRow() - 1);
  var v = n ? sh.getRange(2, 1, n, 7).getValues() : [];
  var changed = [], maxId = 0, gaosi = {};
  v.forEach(function (r, i) {
    var id = String(r[0]).trim().toUpperCase(), m = id.match(/^S(\d+)$/);
    var name = String(r[1]).trim(), unit = String(r[3]).trim(); /* D欄=區班 */
    if (m) maxId = Math.max(maxId, Number(m[1]));
    if (unit !== '高四') return;
    gaosi[name] = { row: i + 2, id: id };
  });
  names.forEach(function (name) {
    if (gaosi[name]) return;
    maxId++;
    var id = 'S' + ('00' + maxId).slice(-3);
    sh.appendRow([id, name, '工作人員', '高四', '場地組', '', '']);
    gaosi[name] = { row: sh.getLastRow(), id: id };
    changed.push('新增 ' + id + ' ' + name + ' 高四場地組');
  });
  try { CacheService.getScriptCache().removeAll(['staffRoster', 'staffRosterV']); } catch (e) {}
  var found = names.filter(function (name) { return !!gaosi[name]; }).length;
  Logger.log('高四核對 ' + found + '/22 位' + (changed.length ? '，變更：\n' + changed.join('\n') : '，無需新增或更正'));
}

/* 高四 22 位計總人數、不計便當：來源備註標記（執行一次） */
function markGaosiNoBentoOnce() {
  var sh = SpreadsheetApp.getActive().getSheetByName(STAFF);
  var n = Math.max(0, sh.getLastRow() - 1), v = sh.getRange(2, 1, n, 7).getValues(), changed = 0;
  v.forEach(function (r, i) {
    if (String(r[3]).trim() !== '高四') return;
    var note = String(r[6]).trim();
    if (/不計便當/.test(note)) return;
    sh.getRange(i + 2, 7).setValue(note ? note + '；不計便當' : '不計便當'); changed++;
  });
  try { CacheService.getScriptCache().removeAll(['staffRoster', 'staffRosterV']); } catch (e) {}
  Logger.log('高四不計便當備註標記 ' + changed + ' 筆');
}

/* 至善區吳崧任助理因忠恕法會無法參加會考工作，刪去名單（執行一次，2026-12-21）
 * 只刪「工作人員名冊」中編號 S004、姓名吳崧任、區班至善的那一列，
 * 及「工作人員報到」中 S004 的報到紀錄（如有）。可重複執行，已刪則不動其他列。
 */
function removeWuSongrenOnce() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(STAFF); /* 工作人員名冊 */
  if (!sh) throw new Error('找不到「' + STAFF + '」分頁');
  var changed = [];
  var n = Math.max(0, sh.getLastRow() - 1);
  var v = n ? sh.getRange(2, 1, n, 7).getValues() : [];
  for (var i = v.length - 1; i >= 0; i--) {
    var id = String(v[i][0]).trim().toUpperCase();
    var name = String(v[i][1]).trim();
    var unit = String(v[i][3]).trim(); /* D欄=區班 */
    if (id === 'S004' && name === '吳崧任' && unit === '至善') {
      sh.deleteRow(i + 2);
      changed.push('工作人員名冊第' + (i + 2) + '列：刪除 S004 吳崧任（至善）');
    }
  }
  var inSh = ss.getSheetByName(STAFFIN); /* 工作人員報到 */
  if (inSh && inSh.getLastRow() > 1) {
    var iv = inSh.getRange(2, 1, inSh.getLastRow() - 1, 3).getValues();
    for (var j = iv.length - 1; j >= 0; j--) {
      if (String(iv[j][0]).trim().toUpperCase() === 'S004') {
        inSh.deleteRow(j + 2);
        changed.push('工作人員報到第' + (j + 2) + '列：刪除 S004 報到紀錄');
      }
    }
  }
  try { CacheService.getScriptCache().removeAll(['staffRoster', 'staffRosterV']); } catch (e) {}
  Logger.log(changed.length ? ('共刪除 ' + changed.length + ' 處：\n' + changed.join('\n')) : '找不到 S004 吳崧任（可能已刪除），未動其他資料');
}
