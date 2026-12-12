/**
 * Shop Clock online: the shop phone sends its records here over the internet,
 * and you see them on your own phone, even when the shop computer is off.
 *
 * Setup (once): script.google.com > New project, paste this whole file over
 * the code there, Save, then Deploy > New deployment > Web app,
 * Execute as: Me, Who has access: Anyone > Deploy. Open the web app link.
 *
 * Everything is kept in a "Shop Clock" folder in your Google Drive:
 *   Shop Clock live (Google Sheet)  and  Shop Clock live data.json
 */

var FOLDER = 'Shop Clock';
var SHEET = 'Shop Clock live';
var DATA = 'Shop Clock live data.json';

function props() { return PropertiesService.getScriptProperties(); }

function keys() {
  var p = props();
  var k = { phone: p.getProperty('PHONE_KEY'), view: p.getProperty('VIEW_KEY'), isNew: false };
  if (!k.phone || !k.view) {
    k.phone = Utilities.getUuid().replace(/-/g, '');
    k.view = Utilities.getUuid().replace(/-/g, '').slice(0, 16);
    p.setProperty('PHONE_KEY', k.phone);
    p.setProperty('VIEW_KEY', k.view);
    k.isNew = true;
  }
  return k;
}

function folder() {
  var id = props().getProperty('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var it = DriveApp.getRootFolder().getFoldersByName(FOLDER);
  var f = it.hasNext() ? it.next() : DriveApp.getRootFolder().createFolder(FOLDER);
  props().setProperty('FOLDER_ID', f.getId());
  return f;
}

function spreadsheet() {
  var id = props().getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  var ss = SpreadsheetApp.create(SHEET);
  DriveApp.getFileById(ss.getId()).moveTo(folder());
  props().setProperty('SHEET_ID', ss.getId());
  return ss;
}

function links() {
  var k = keys();
  var base = ScriptApp.getService().getUrl();
  return { phone: base + '?key=' + k.phone, view: base + '?view=' + k.view, isNew: k.isNew };
}

/** Run this from the editor if a link got out: makes new links, old ones stop working. */
function newLinks() {
  props().deleteProperty('PHONE_KEY');
  props().deleteProperty('VIEW_KEY');
  var l = links();
  writeLinks(spreadsheet(), l);
  Logger.log('New links are in the Links tab of the "' + SHEET + '" sheet.');
}

function writeLinks(ss, l) {
  var sh = ss.getSheetByName('Links') || ss.insertSheet('Links');
  sh.clearContents();
  sh.getRange(1, 1, 4, 2).setValues([
    ['Your manager page (open on your phone and add to home screen)', l.view],
    ['Link for the shop phone (paste in Shop Clock > Manager > Settings > Your own phone)', l.phone],
    ['Keep these private.', 'To change them, open the script and run newLinks.'],
    ['', '']]);
  sh.setColumnWidth(1, 420);
}

// ------------------------------------------------------------------ pages

function doGet(e) {
  var p = (e && e.parameter) || {};
  var k = keys();
  if (p.poll && p.key) {
    if (p.key !== k.phone) return reply({ ok: false, error: 'not valid' });
    return reply({ ok: true, commands: queueOut() });
  }
  if (p.view) {
    if (p.view !== k.view) return page('Shop Clock', '<p>This link is not valid any more. The new one is in the Links tab of your "' + SHEET + '" sheet.</p>');
    return managerPage();
  }
  // Setup page: links shown on the first visit only; after that they're in the sheet.
  var l = links();
  var ss = spreadsheet();
  writeLinks(ss, l);
  if (!l.isNew && props().getProperty('SHOWN') === 'yes') {
    return page('Shop Clock online is set up',
      '<p>Your two links are in the <b>Links</b> tab of the <a href="' + ss.getUrl() + '">' + SHEET + '</a> sheet in your Google Drive.</p>');
  }
  props().setProperty('SHOWN', 'yes');
  return page('Shop Clock online: your two links',
    '<h3>1. For the shop phone</h3><p>Send this link to the shop phone (WhatsApp or email). On the shop phone, long-press to copy it, ' +
    'then open Shop Clock &gt; Manager &gt; Settings &gt; <b>Your own phone</b>, paste it and tap <b>Save and send now</b>.</p>' +
    '<textarea rows="4" style="width:100%;font-size:15px" onclick="this.select()">' + l.phone + '</textarea>' +
    '<h3>2. For you</h3><p>Open this on your own phone and add it to your home screen. It shows who is in, who was late and the hours.</p>' +
    '<p><a style="font-size:18px" href="' + l.view + '" target="_top">Open my manager page</a></p>' +
    '<textarea rows="3" style="width:100%;font-size:15px" onclick="this.select()">' + l.view + '</textarea>' +
    '<p>Both links are also saved in the <b>Links</b> tab of the <a href="' + ss.getUrl() + '" target="_top">' + SHEET + '</a> sheet. Keep them private.</p>');
}

function page(title, body) {
  return HtmlService.createHtmlOutput(
    '<div style="font-family:Arial,sans-serif;max-width:680px;margin:16px auto;padding:0 12px;color:#1B1B1B">' +
    '<h2 style="color:#0E5A4F">' + esc(title) + '</h2>' + body + '</div>')
    .setTitle(title)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function esc(s) {
  return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function loadData() {
  var id = props().getProperty('DATA_ID');
  if (!id) return null;
  try { return JSON.parse(DriveApp.getFileById(id).getBlob().getDataAsString()); } catch (e) { return null; }
}

function managerPage() {
  var d = loadData();
  if (!d) return page('Shop Clock', '<p>Nothing from the shop phone yet. Once its link is saved under Manager &gt; Settings &gt; Your own phone, clock-ins show here.</p>');
  var tz = d.tz || 'Africa/Johannesburg';
  var now = new Date();
  var today = Utilities.formatDate(now, tz, 'yyyy-MM-dd');
  var month = today.slice(0, 7);
  var shifts = d.shifts || [];
  var css = 'style="width:100%;border-collapse:collapse;font-size:15px"';
  var td = 'style="padding:6px 4px;border-bottom:1px solid #eee"';
  var red = 'color:#B3261E;font-weight:bold';
  var h = '';

  var receivedMs = Number(props().getProperty('RECEIVED_MS') || 0);
  var mins = Math.round((now.getTime() - receivedMs) / 60000);
  h += '<p style="color:#6B6B6B">Last heard from the shop phone: ' + esc(Utilities.formatDate(new Date(receivedMs), tz, 'EEE d MMM HH:mm')) +
    (mins > 120 ? ' <span style="' + red + '">(over 2 hours ago: is the shop phone on and online?)</span>' : '') + '</p>';
  if (d.clockWarning) h += '<p style="' + red + '">' + esc(d.clockWarning) + '</p>';

  var atWork = shifts.filter(function (s) { return s.note === 'At work now'; });
  h += '<h3>At work now (' + atWork.length + ')</h3>';
  h += atWork.length ? '<p>' + atWork.map(function (s) { return '<b>' + esc(s.staff) + '</b> since ' + esc(s['in']) + (s.date !== today ? ' (' + esc(s.date) + ')' : ''); }).join('<br>') + '</p>'
    : '<p style="color:#6B6B6B">Nobody.</p>';

  var tod = shifts.filter(function (s) { return s.date === today; }).sort(function (a, b) { return String(a['in']).localeCompare(String(b['in'])); });
  h += '<h3>Today</h3>';
  if (!tod.length) h += '<p style="color:#6B6B6B">No clock-ins yet today.</p>';
  else {
    h += '<table ' + css + '>';
    tod.forEach(function (s) {
      var late = Number(s.late) > 0 ? '<span style="' + red + '">LATE ' + s.late + ' min</span>' : (s.due ? '<span style="color:#0E5A4F">on time</span>' : '');
      var warn = String(s.flags || '').indexOf('Late warning') >= 0 ? '<br><span style="' + red + '">Late warning</span>' : '';
      h += '<tr><td ' + td + '><b>' + esc(s.staff) + '</b></td><td ' + td + '>' + esc(s['in']) + ' – ' + esc(s.out || (s.note === 'At work now' ? 'at work' : '?')) +
        '</td><td ' + td + '>' + late + warn + '</td></tr>';
    });
    h += '</table>';
  }

  var lates = {};
  shifts.forEach(function (s) { if (String(s.date).slice(0, 7) === month && Number(s.late) > 0) lates[s.staff] = (lates[s.staff] || 0) + 1; });
  var names = Object.keys(lates).sort();
  h += '<h3>Late this month</h3>';
  h += names.length ? '<p>' + names.map(function (n) {
    return esc(n) + ': ' + lates[n] + (lates[n] >= 3 ? ' <span style="' + red + '">warning</span>' : '');
  }).join('<br>') + '</p>' : '<p style="color:#6B6B6B">Nobody late this month.</p>';

  // This week's hours (Mon-Sun) from the phone's own calculation.
  var monday = new Date(now.getTime());
  var dow = Number(Utilities.formatDate(now, tz, 'u')); // 1 = Monday
  monday.setDate(monday.getDate() - (dow - 1));
  var week = Utilities.formatDate(monday, tz, 'yyyy-MM-dd');
  var hrs = {}, checks = [];
  (d.days || []).forEach(function (x) {
    if (x.week !== week) return;
    hrs[x.staff] = hrs[x.staff] || { worked: 0, ot: 0 };
    hrs[x.staff].worked += Number(x.worked) || 0;
    hrs[x.staff].ot += Number(x.overtime) || 0;
    if (x.flags) checks.push(x.staff + ', ' + x.day + ': ' + x.flags);
  });
  (d.weekFlags || []).forEach(function (w) { if (w.week === week && w.flags) checks.push(w.staff + ': ' + w.flags); });
  h += '<h3>Hours this week</h3>';
  var hn = Object.keys(hrs).sort();
  if (!hn.length) h += '<p style="color:#6B6B6B">No finished shifts this week yet.</p>';
  else {
    h += '<table ' + css + '><tr><td ' + td + '></td><td ' + td + '><b>Hours</b></td><td ' + td + '><b>Overtime</b></td></tr>';
    hn.forEach(function (n) {
      h += '<tr><td ' + td + '>' + esc(n) + '</td><td ' + td + '>' + hrs[n].worked.toFixed(2) + '</td><td ' + td + '>' + (hrs[n].ot ? hrs[n].ot.toFixed(2) : '–') + '</td></tr>';
    });
    h += '</table>';
  }
  if (checks.length) h += '<h3>Checks</h3><p style="color:#B3261E">' + checks.map(esc).join('<br>') + '</p>';

  h += editorHtml(d, tz);
  var ss = spreadsheet();
  h += '<p style="margin-top:24px"><a href="' + ss.getUrl() + '" target="_top">Open the full sheet</a> &nbsp;·&nbsp; ' +
    '<a href="' + ScriptApp.getService().getUrl() + '?view=' + keys().view + '" target="_top">Refresh</a></p>';
  return page((d.shop || 'Shop') + ' clock', h);
}

// ------------------------------------------------------------------ from the shop phone

function doPost(e) {
  var p = (e && e.parameter) || {};
  if (p.key !== keys().phone) return reply({ ok: false, error: 'this online link is not valid any more. Get the new one from the Links tab of your sheet.' });
  var data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { return reply({ ok: false, error: 'the online sheet could not read what the phone sent.' }); }
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    takeResults(data.commandResults || []);
    delete data.commandResults;
    saveData(JSON.stringify(data));
    props().setProperty('RECEIVED_MS', String(Date.now()));
    var ss = spreadsheet();
    writeShifts(ss, data.shifts || []);
    writeWeekly(ss, data);
    writeStaff(ss, data.staff || []);
    writeChanges(ss, data.changes || []);
    var first = ss.getSheetByName('Sheet1');
    if (first && ss.getSheets().length > 1) ss.deleteSheet(first);
  } finally {
    lock.releaseLock();
  }
  return reply({ ok: true, shifts: (data.shifts || []).length, serverTime: Date.now(), commands: queueOut() });
}

function saveData(text) {
  var id = props().getProperty('DATA_ID');
  if (id) { try { DriveApp.getFileById(id).setContent(text); return; } catch (e) {} }
  var f = folder().createFile(DATA, text, 'application/json');
  props().setProperty('DATA_ID', f.getId());
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function tab(ss, name, pos) { return ss.getSheetByName(name) || ss.insertSheet(name, pos); }

function fill(sh, header, rows) {
  sh.clearContents();
  sh.getRange('A:Z').setNumberFormat('@');
  var all = [header].concat(rows);
  sh.getRange(1, 1, all.length, header.length).setValues(all);
  sh.getRange(1, 1, 1, header.length).setFontWeight('bold');
  sh.setFrozenRows(1);
}

function writeShifts(ss, shifts) {
  var rows = shifts.slice().sort(function (a, b) { return (b.date + b['in']).localeCompare(a.date + a['in']); })
    .map(function (s) {
      return [s.date, s.day, s.staff, s.type, s.due, s['in'], s.late, s.out, s.hours, s.breakMin, s.worked,
        s.inBy, s.outBy, s.edited, s.note, s.flags].map(function (v) { return v == null ? '' : String(v); });
    });
  fill(tab(ss, 'Shifts', 0), ['Date', 'Day', 'Staff', 'Type', 'Should start', 'Clock in', 'Late (min)', 'Clock out',
    'Hours', 'Break (min)', 'Worked', 'In by', 'Out by', 'Edited', 'Note', 'Checks'], rows);
}

function writeWeekly(ss, data) {
  var weeks = {};
  var idx = { Mon: 0, Tue: 1, Wed: 2, Thu: 3, Fri: 4, Sat: 5, Sun: 6 };
  (data.days || []).forEach(function (d) {
    var k = d.week + '|' + d.staff;
    var r = weeks[k] = weeks[k] || { week: d.week, staff: d.staff, days: [0, 0, 0, 0, 0, 0, 0], ord: 0, ot: 0, sun: 0, ph: 0, late: 0 };
    var i = idx[String(d.day).slice(0, 3)];
    if (i != null) r.days[i] += Number(d.worked) || 0;
    r.ord += Number(d.ordinary) || 0; r.ot += Number(d.overtime) || 0;
    r.sun += Number(d.sunday) || 0; r.ph += Number(d.holiday) || 0;
  });
  var rows = Object.keys(weeks).sort().reverse().map(function (k) {
    var r = weeks[k];
    var total = r.days.reduce(function (a, b) { return a + b; }, 0);
    return [r.week, r.staff].concat(r.days.map(function (x) { return x ? x.toFixed(2) : ''; }))
      .concat([total.toFixed(2), r.ord.toFixed(2), r.ot ? r.ot.toFixed(2) : '', r.sun ? r.sun.toFixed(2) : '', r.ph ? r.ph.toFixed(2) : '']);
  });
  fill(tab(ss, 'Weekly hours', 1), ['Week starting (Mon)', 'Staff', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat', 'Sun',
    'Total', 'Ordinary', 'Overtime', 'Sunday', 'Public holiday'], rows);
}

function writeStaff(ss, staff) {
  fill(tab(ss, 'Staff', 2), ['Name', 'Type', 'Active', 'Job', 'Under 18', 'Privacy notice accepted'],
    staff.map(function (p) { return [p.name, p.type, p.active, p.occupation, p.under18, p.notice].map(function (v) { return v == null ? '' : String(v); }); }));
}

function writeChanges(ss, changes) {
  fill(tab(ss, 'Changes', 3), ['When', 'Staff', 'Change', 'Old in', 'Old out', 'New in', 'New out', 'Reason'],
    changes.map(function (c) { return [c.when, c.staff, c.action, c.oldIn, c.oldOut, c.newIn, c.newOut, c.reason].map(function (v) { return v == null ? '' : String(v); }); }));
}

// ------------------------------------------------------------------ changes from the manager's phone
// Kept until the shop phone reports back (normally within 2 minutes). The shop
// phone checks the manager PIN itself, so a link on its own can't change anything.

function readJson(name, dflt) {
  try { return JSON.parse(props().getProperty(name) || '') || dflt; } catch (e) { return dflt; }
}

function queueOut() { return readJson('QUEUE', []); }

function takeResults(results) {
  if (!results.length) return;
  var q = queueOut(), done = readJson('RESULTS', []);
  results.forEach(function (r) {
    var cmd = null;
    q = q.filter(function (c) { if (c.id === r.id) { cmd = c; return false; } return true; });
    done.unshift({ what: cmd ? cmd.what : 'A change', ok: !!r.ok, message: String(r.message || ''),
      at: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'EEE d MMM HH:mm') });
  });
  props().setProperty('QUEUE', JSON.stringify(q));
  props().setProperty('RESULTS', JSON.stringify(done.slice(0, 10)));
}

/** Called from the manager page. */
function sendChange(viewKey, c) {
  if (viewKey !== keys().view) throw new Error('This page link is not valid any more.');
  var types = { setPin: 1, editShift: 1, addShift: 1, deleteShift: 1 };
  if (!c || !types[c.type]) throw new Error('Unknown change.');
  if (!/^\d{4,8}$/.test(String(c.managerPin || ''))) throw new Error('Type your manager PIN (the one you use on the shop phone).');
  if (c.type === 'setPin' && !/^\d{4,8}$/.test(String(c.pin || ''))) throw new Error('The new PIN must be 4 to 8 digits.');
  if (c.type !== 'setPin' && !String(c.reason || '').trim()) throw new Error('Please give a reason. It is kept with the record.');
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var q = queueOut();
    if (q.length >= 20) throw new Error('20 changes are already waiting for the shop phone. Is it on and online?');
    c.id = Utilities.getUuid();
    q.push(c);
    props().setProperty('QUEUE', JSON.stringify(q));
  } finally { lock.releaseLock(); }
  return 'Sent. The shop phone picks it up within about 2 minutes, if it is on and online.';
}

function pendingHtml() {
  var q = queueOut(), done = readJson('RESULTS', []);
  var h = '';
  if (q.length) h += '<p><b>Waiting for the shop phone:</b><br>' + q.map(function (c) { return esc(c.what); }).join('<br>') + '</p>';
  if (done.length) h += '<p><b>Recent changes:</b><br>' + done.map(function (r) {
    return esc(r.at) + ' · ' + esc(r.what) + ': <span style="color:' + (r.ok ? '#0E5A4F' : '#B3261E') + '">' + esc(r.ok ? 'done' : r.message) + '</span>';
  }).join('<br>') + '</p>';
  return h;
}

/** Forms for editing shifts and PINs, shown under the manager page. */
function editorHtml(d, tz) {
  var staff = (d.staff || []).filter(function (p) { return p.active !== 'no' && p.id != null; });
  var fmt = function (ms) { return ms ? Utilities.formatDate(new Date(Number(ms)), tz, "yyyy-MM-dd'T'HH:mm") : ''; };
  var cutoff = Date.now() - 14 * 86400000;
  var recent = (d.shifts || []).filter(function (s) { return Number(s.startMs) >= cutoff; })
    .sort(function (a, b) { return Number(b.startMs) - Number(a.startMs); });
  var shiftOpts = recent.map(function (s) {
    return '<option value="' + esc(s.id) + '" data-in="' + fmt(s.startMs) + '" data-out="' + fmt(s.endMs) + '">' +
      esc(s.date + ' ' + s.staff + ' ' + s['in'] + '–' + (s.out || '?')) + '</option>';
  }).join('');
  var staffOpts = staff.map(function (p) { return '<option value="' + esc(p.id) + '">' + esc(p.name) + '</option>'; }).join('');
  var inp = 'style="font-size:16px;padding:6px;margin:4px 0;width:100%;box-sizing:border-box"';
  var btn = 'style="font-size:16px;padding:10px 14px;margin:6px 6px 0 0;background:#0E5A4F;color:#fff;border:0;border-radius:8px"';
  var btn2 = 'style="font-size:16px;padding:10px 14px;margin:6px 6px 0 0;background:#fff;color:#B3261E;border:1px solid #B3261E;border-radius:8px"';
  var box = 'style="background:#E3F1EE;padding:12px;border-radius:10px;margin:10px 0"';
  return '<h3>Make changes</h3>' +
    '<div id="pending">' + pendingHtml() + '</div>' +
    '<p>Your manager PIN (the one on the shop phone) is needed for every change. Changes reach the shop phone within about 2 minutes.</p>' +
    '<input id="mpin" type="password" inputmode="numeric" placeholder="Manager PIN" ' + inp + '>' +
    '<div ' + box + '><b>Fix a shift (last 14 days)</b>' +
    '<select id="shift" ' + inp + ' onchange="pick()"><option value="">Choose a shift…</option>' + shiftOpts + '</select>' +
    'Clock in<input id="sin" type="datetime-local" ' + inp + '>Clock out (empty = still at work)<input id="sout" type="datetime-local" ' + inp + '>' +
    '<input id="sreason" placeholder="Reason (kept with the record)" ' + inp + '>' +
    '<button ' + btn + ' onclick="editShift()">Save shift</button><button ' + btn2 + ' onclick="delShift()">Delete shift</button></div>' +
    '<div ' + box + '><b>Add a missed shift</b><select id="astaff" ' + inp + '>' + staffOpts + '</select>' +
    'Clock in<input id="ain" type="datetime-local" ' + inp + '>Clock out<input id="aout" type="datetime-local" ' + inp + '>' +
    '<input id="areason" placeholder="Reason (kept with the record)" ' + inp + '>' +
    '<button ' + btn + ' onclick="addShift()">Add shift</button></div>' +
    '<div ' + box + '><b>Change a staff PIN</b><select id="pstaff" ' + inp + '>' + staffOpts + '</select>' +
    '<input id="pnew" type="password" inputmode="numeric" placeholder="New PIN (4 to 8 digits)" ' + inp + '>' +
    '<button ' + btn + ' onclick="setPin()">Change PIN</button></div>' +
    '<p id="msg" style="font-weight:bold"></p>' +
    '<script>' +
    'var VK=' + JSON.stringify(keys().view) + ';' +
    'function $(i){return document.getElementById(i)}' +
    'function label(sel){return sel.options[sel.selectedIndex]?sel.options[sel.selectedIndex].text:""}' +
    'function pick(){var o=$("shift").options[$("shift").selectedIndex];$("sin").value=o.getAttribute("data-in")||"";$("sout").value=o.getAttribute("data-out")||"";}' +
    'function go(c){c.managerPin=$("mpin").value;$("msg").style.color="#1B1B1B";$("msg").textContent="Sending…";' +
    'google.script.run.withSuccessHandler(function(t){$("msg").style.color="#0E5A4F";$("msg").textContent=t;$("pnew").value="";})' +
    '.withFailureHandler(function(e){$("msg").style.color="#B3261E";$("msg").textContent=e.message;}).sendChange(VK,c);}' +
    'function editShift(){if(!$("shift").value)return alertMsg("Choose a shift first.");go({type:"editShift",shiftId:Number($("shift").value),start:$("sin").value,end:$("sout").value,reason:$("sreason").value,what:"Fix "+label($("shift"))});}' +
    'function delShift(){if(!$("shift").value)return alertMsg("Choose a shift first.");go({type:"deleteShift",shiftId:Number($("shift").value),reason:$("sreason").value,what:"Delete "+label($("shift"))});}' +
    'function addShift(){go({type:"addShift",staffId:Number($("astaff").value),start:$("ain").value,end:$("aout").value,reason:$("areason").value,what:"Add shift for "+label($("astaff"))+" "+$("ain").value.replace("T"," ")});}' +
    'function setPin(){go({type:"setPin",staffId:Number($("pstaff").value),pin:$("pnew").value,what:"New PIN for "+label($("pstaff"))});}' +
    'function alertMsg(t){$("msg").style.color="#B3261E";$("msg").textContent=t;}' +
    '</script>';
}
