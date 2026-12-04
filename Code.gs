/**
 * 7 Castle Road - SYNC (Apps Script project "Castle Road sync").
 * UPDATING: select ALL of Code.gs, paste this file over it, Save.
 *   Then Deploy > Manage deployments > pencil > Version: New version > Deploy. (Same URL, same key.)
 *   If you added a separate file called Checklist, delete it (it is inside this file now).
 * SHEET TABS:
 *   DB         the truth. Every tick, note and photo record.
 *   Checklist  one row per step: Day, Task, Done, time, Photos (count + one tappable link per photo). Rebuilt from DB.
 *              Done/Total/Last update are in I1:J3.
 *   Log        append-only: every tick and untick, when you tapped, which device, when Drive got it.
 *   File > Version history works on every tab.
 * RULE: the newest tap wins (by the time you tapped, not when it arrived), so an offline phone can never undo a later action.
 * If Checklist looks wrong: run rebuildChecklist from the toolbar.
 */
var TZ = 'Europe/London';
var SHEET_ID = '1rGy2y4Q_qEyylekKU7TmpWukPGF3ZClJCFussJ4lBlM';
var FOLDER_ID = '1Wb4nhu-dsseC2Txi687bkh8BxAI3CD4y';

function makeKey() {
  var k = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8);
  PropertiesService.getScriptProperties().setProperty('SYNC_KEY', k);
  Logger.log('Your sync key (type it in the app settings): ' + k);
  return k;
}
function rebuildChecklist() { var lock = LockService.getScriptLock(); lock.waitLock(30000); try { writePlan_(null); } finally { lock.releaseLock(); } }
function doGet() { return ContentService.createTextOutput('7 Castle Road sync is running.'); }
var API_ = { ping: function () { return { ok: true, folder: root_().getUrl() }; },
  dbList: dbList_, dbSince: dbSince_, dbSet: dbSet_, dbBatch: dbBatch_, dbDel: dbDel_, assetPut: assetPut_, assetDel: assetDel_,
  assetThumbs: assetThumbs_, assetBytes: assetBytes_, savePdf: savePdf_, usage: usage_, plan: plan_ };
function doPost(e) {
  var out;
  try {
    var q = JSON.parse(e.postData.contents), want = PropertiesService.getScriptProperties().getProperty('SYNC_KEY');
    if (!want || typeof q.k !== 'string' || q.k.length !== want.length) throw { code: 'bad_key' };
    var diff = 0; for (var i = 0; i < want.length; i++) diff |= want.charCodeAt(i) ^ q.k.charCodeAt(i);
    if (diff) throw { code: 'bad_key' };
    var f = API_[q.fn]; if (!f) throw { code: 'bad_fn' };
    out = { ok: true, r: f.apply(null, q.a || []) };
  } catch (err) { out = { ok: false, code: err && err.code || 'error', error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function ss_() { return SpreadsheetApp.openById(SHEET_ID); }
function root_() { return DriveApp.getFolderById(FOLDER_ID); }
function sub_(name, parent) {
  parent = parent || root_();
  var it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}
function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }
function fmt_(iso) { try { return Utilities.formatDate(new Date(iso), TZ, 'yyyy-MM-dd HH:mm'); } catch (e) { return ''; } }
function safe_(j) { try { return JSON.parse(j); } catch (e) { return null; } }
function tab_(name, head) {
  var ss = ss_(), sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold'); sh.setFrozenRows(1); sh.getRange('A:C').setNumberFormat('@'); }
  return sh;
}
function dbTab_() { return tab_('DB', ['Key', 'Collection', 'ID', 'JSON', 'Time ms', 'Deleted']); }
function assetTab_() { return tab_('Assets', ['ID', 'Drive file ID', 'Name', 'Type', 'Uploaded', 'Link', 'Removed', 'Step']); }
function find_(sh, col, val) { var f = sh.getRange(col + ':' + col).createTextFinder(val).matchEntireCell(true).findNext(); return f ? f.getRow() : 0; }
function dbList_(c) {
  var v = dbTab_().getDataRange().getValues().slice(1), docs = [];
  v.forEach(function (r) { if (r[1] === c && !r[5] && r[3]) docs.push({ id: String(r[2]), json: r[3] }); });
  return { docs: docs, now: Date.now() };
}
function dbSince_(ms) {
  var now = Date.now(), v = dbTab_().getDataRange().getValues().slice(1), docs = [];
  v.forEach(function (r) { if (Number(r[4]) > Number(ms || 0) - 2000) docs.push({ c: r[1], id: String(r[2]), json: r[5] ? '' : r[3] }); });
  return { docs: docs, now: now };
}
function dbSet_(c, id, json) { dbBatch_([{ op: 'set', c: c, id: id, json: json }]); return true; }
function dbDel_(c, id) { dbBatch_([{ op: 'del', c: c, id: id }]); return true; }

// Many ops in ONE request. Ticks: a stored tick that was tapped LATER than the incoming one wins.
function dbBatch_(ops) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  var files = [], ticks = [];
  try {
    var sh = dbTab_(), last = sh.getLastRow(), now = Date.now();
    var vals = last > 1 ? sh.getRange(2, 1, last - 1, 6).getValues() : [];
    var idx = {}; vals.forEach(function (r, i) { idx[r[0]] = i; });
    var add = [], addIdx = {};
    ops.forEach(function (o) {
      var key = o.c + '|' + o.id;
      if (o.op === 'del') {
        if (key in idx) { vals[idx[key]][4] = now; vals[idx[key]][5] = 'deleted'; }
        if (key in addIdx) { add[addIdx[key]][4] = now; add[addIdx[key]][5] = 'deleted'; }
        return;
      }
      var row = [key, o.c, String(o.id), o.json, now, ''];
      if (o.c === 'ticks') {
        var inc = safe_(o.json), cur = key in addIdx ? add[addIdx[key]] : key in idx ? vals[idx[key]] : null, old = cur && !cur[5] ? safe_(cur[3]) : null;
        if (old && old.at && inc && inc.at && String(old.at) > String(inc.at)) return;
        if (inc && inc.id) ticks.push({ id: String(inc.id), done: !!inc.done, at: inc.at, by: inc.by || '', was: !!(old && old.done) });
      }
      if (key in idx) vals[idx[key]] = row;
      else if (key in addIdx) add[addIdx[key]] = row;
      else { addIdx[key] = add.length; add.push(row); }
      if (o.c === 'evidence') files.push(o.json);
    });
    if (vals.length) sh.getRange(2, 1, vals.length, 6).setValues(vals);
    if (add.length) { sh.getRange(last + 1, 1, add.length, 3).setNumberFormat('@'); sh.getRange(last + 1, 1, add.length, 6).setValues(add); }
  } finally { lock.releaseLock(); }
  files.forEach(function (j) { try { mirror_('evidence', JSON.parse(j)); } catch (e) {} });
  if (files.length) { try { updatePhotos_(); } catch (e) { Logger.log('Photo column failed (DB is fine): ' + e); } }
  if (ticks.length) { try { mirrorTicks_(ticks); } catch (e) { Logger.log('Checklist mirror failed (DB is fine): ' + e); } }
  return ops.length;
}

// ---------- Checklist + Log (readable copies; DB is the truth) ----------
function plan_(rows) { var lock = LockService.getScriptLock(); lock.waitLock(30000); try { writePlan_(rows); } finally { lock.releaseLock(); } return true; }
function chk_() { return tab_('Checklist', ['Step', 'Day', 'Task', 'Done', 'Done at', 'Photos', 'Photo links']); }
// Photos per step: [{n, url}] from the evidence records (DB) + the Assets tab (Drive link).
function photosByStep_() {
  var a = assetTab_(), n = a.getLastRow(), link = {};
  (n > 1 ? a.getRange(2, 1, n - 1, 7).getValues() : []).forEach(function (r) { if (!r[6]) link[String(r[0])] = String(r[5]); });
  var by = {};
  dbList_('evidence').docs.forEach(function (x) {
    var d = safe_(x.json); if (!d || !d.asset || !d.step || !link[d.asset]) return;
    (by[String(d.step)] = by[String(d.step)] || []).push({ at: d.at || '', url: link[d.asset] });
  });
  Object.keys(by).forEach(function (k) { by[k].sort(function (p, q) { return p.at < q.at ? -1 : 1; }); });
  return by;
}
// Fills F (count) and G (links) for every row of Checklist. Call with the script lock held.
function writePhotos_() {
  var sh = chk_(), n = sh.getLastRow(); if (n < 2) return;
  var ids = sh.getRange(2, 1, n - 1, 1).getDisplayValues(), by = photosByStep_(), counts = [], rich = [];
  ids.forEach(function (r) {
    var l = by[r[0]] || [], b = SpreadsheetApp.newRichTextValue(), t = '', pos = [];
    l.forEach(function (p, i) { var s = '\uD83D\uDCF7' + (i + 1); pos.push([t.length + (t ? 1 : 0), s.length, p.url]); t += (t ? ' ' : '') + s; });
    b.setText(t); pos.forEach(function (q) { b.setLinkUrl(q[0], q[0] + q[1], q[2]); });
    counts.push([l.length || '']); rich.push([b.build()]);
  });
  sh.getRange(2, 6, ids.length, 1).setValues(counts); sh.getRange(2, 7, ids.length, 1).setRichTextValues(rich);
}
function updatePhotos_() { var lock = LockService.getScriptLock(); lock.waitLock(30000); try { writePhotos_(); } finally { lock.releaseLock(); } }
function chkRow_(id, day, task, d) { var on = d && d.done; return [String(id), String(day), String(task), on ? '\u2713' : '', on ? fmt_(d.at) : '']; }
function writePlan_(rows) {
  var sh = chk_(), n = sh.getLastRow();
  if (!rows) rows = n > 1 ? sh.getRange(2, 1, n - 1, 3).getDisplayValues() : [];
  var st = {}; dbList_('ticks').docs.forEach(function (x) { var d = safe_(x.json); if (d && d.id) st[d.id] = d; });
  var seen = {}, out = [];
  rows.forEach(function (r) { var id = String(r[0]); if (seen[id]) return; seen[id] = 1; out.push(chkRow_(id, r[1], r[2], st[id])); });
  Object.keys(st).forEach(function (id) { if (!seen[id]) out.push(chkRow_(id, '', '(not in the plan)', st[id])); });
  if (n > 1) sh.getRange(2, 1, n - 1, 5).clearContent();
  sh.getRange(1, 6, Math.max(n, 3), 3).clearContent();   // old summary lived in G1:H3; photos now use F:G
  if (out.length) { sh.getRange(2, 1, out.length, 3).setNumberFormat('@'); sh.getRange(2, 1, out.length, 5).setValues(out); }
  sh.getRange('F1:G1').setValues([['Photos', 'Photo links']]).setFontWeight('bold');
  sh.getRange('I1:J3').setValues([['Done', ''], ['Total', ''], ['Last update', '']]);
  sh.getRange('I1:I3').setFontWeight('bold');
  sh.getRange('J1').setFormula('=COUNTIF(D2:D,"\u2713")'); sh.getRange('J2').setFormula('=COUNTA(A2:A)'); sh.getRange('J3').setValue(now_());
  writePhotos_();
  sh.setColumnWidth(3, 620); sh.setColumnWidth(7, 160); sh.getRange('C2:C').setWrap(true);
  sh.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=$D2="\u2713"').setBackground('#dcfce7').setRanges([sh.getRange('A2:G')]).build()]);
}
function mirrorTicks_(list) {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    var sh = chk_(), n = sh.getLastRow(), info = n > 1 ? sh.getRange(2, 1, n - 1, 3).getDisplayValues() : [], idx = {};
    info.forEach(function (r, i) { idx[r[0]] = i; });
    var unknown = list.some(function (d) { return !(d.id in idx); });
    var logs = list.filter(function (d) { return d.done !== d.was; }).map(function (d) {
      var r = idx[d.id] === undefined ? ['', '', ''] : info[idx[d.id]];
      return [fmt_(d.at), d.id, r[1], r[2], d.done ? 'ticked' : 'unticked', d.by, now_()];
    });
    if (unknown || list.length > 15) writePlan_(null);
    else { list.forEach(function (d) { var on = d.done; sh.getRange(idx[d.id] + 2, 4, 1, 2).setValues([[on ? '\u2713' : '', on ? fmt_(d.at) : '']]); }); sh.getRange('J3').setValue(now_()); }
    if (logs.length) {
      var lg = tab_('Log', ['When (you tapped)', 'Step', 'Day', 'Task', 'Action', 'Device', 'Reached Drive']);
      logs.sort(function (a, b) { return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0; });
      lg.getRange(lg.getLastRow() + 1, 1, logs.length, 7).setValues(logs);
    }
  } finally { lock.releaseLock(); }
}

function mirror_(c, d) { if (c === 'evidence' && d.asset) file_(d); }
function file_(d) {
  var sh = assetTab_(), row = find_(sh, 'A', d.asset); if (!row) return;
  var fileId = sh.getRange(row, 2).getValue(); if (!fileId) return;
  var f = DriveApp.getFileById(fileId), folder;
  if (d.step === 'receipt') folder = sub_('Receipts'); else if (d.step === 'doc') folder = sub_('Certificates');
  else { var day = String(d.step || '0').split('.')[0]; folder = sub_('Day ' + ('0' + day).slice(-2), sub_('Photos')); }
  var label = d.step === 'receipt' ? 'receipt_' + (d.shop || '') : d.step === 'doc' ? 'cert_' + (d.title || '') : String(d.step || '');
  var ext = (f.getName().match(/\.\w+$/) || [''])[0];
  var name = (label + '_' + Utilities.formatDate(new Date(d.at || Date.now()), TZ, 'yyyy-MM-dd_HHmmss') + (d.caption ? '_' + d.caption : '')).replace(/[^\w.\- ]+/g, '').replace(/\s+/g, '-').slice(0, 90) + ext;
  if (f.getName() !== name) f.setName(name);
  f.setDescription('7 Castle Road | step ' + (d.step || '-') + ' | ' + (d.caption || d.title || ''));
  var inFolder = f.getParents(); if (!inFolder.hasNext() || inFolder.next().getId() !== folder.getId()) f.moveTo(folder);
  sh.getRange(row, 3).setValue(name); sh.getRange(row, 8).setValue(String(d.step || ''));
}
function assetPut_(id, name, mime, b64) {
  var sh = assetTab_(); if (find_(sh, 'A', id)) return true;
  var ext = mime === 'application/pdf' ? '.pdf' : mime === 'image/png' ? '.png' : '.jpg';
  var f = sub_('Inbox').createFile(Utilities.newBlob(Utilities.base64Decode(b64), mime, id + ext));
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { sh.appendRow([id, f.getId(), f.getName(), mime, now_(), f.getUrl(), '', '']); } finally { lock.releaseLock(); }
  var ev = dbList_('evidence').docs; for (var i = 0; i < ev.length; i++) { var d = JSON.parse(ev[i].json); if (d.asset === id) { try { file_(d); } catch (e) {} break; } }
  try { updatePhotos_(); } catch (e) {}
  return true;
}
function assetDel_(id) {
  var sh = assetTab_(), row = find_(sh, 'A', id); if (!row) return true;
  sh.getRange(row, 7).setValue('removed ' + now_());
  try { DriveApp.getFileById(sh.getRange(row, 2).getValue()).setTrashed(true); } catch (e) {}
  try { updatePhotos_(); } catch (e) {}
  return true;
}
function assetThumbs_(ids) {
  var sh = assetTab_();
  return ids.slice(0, 40).map(function (id) {
    var row = find_(sh, 'A', id); if (!row) return { id: id, src: '', link: '' };
    var v = sh.getRange(row, 1, 1, 6).getValues()[0];
    try { var f = DriveApp.getFileById(v[1]), t = v[3] === 'application/pdf' ? null : f.getThumbnail();
      return { id: id, src: t ? 'data:image/png;base64,' + Utilities.base64Encode(t.getBytes()) : '', link: f.getUrl() };
    } catch (e) { return { id: id, src: '', link: v[5] }; }
  });
}
function assetBytes_(id) {
  var sh = assetTab_(), row = find_(sh, 'A', id); if (!row) throw new Error('not found');
  return Utilities.base64Encode(DriveApp.getFileById(sh.getRange(row, 2).getValue()).getBlob().getBytes());
}
function savePdf_(name, b64) {
  var f = sub_('PDF exports').createFile(Utilities.newBlob(Utilities.base64Decode(b64), 'application/pdf', name));
  return f.getUrl();
}
function usage_() {
  return { bytes: DriveApp.getStorageUsed(), maxBytes: DriveApp.getStorageLimit(), files: Math.max(0, assetTab_().getLastRow() - 1), maxFiles: 100000 };
}
