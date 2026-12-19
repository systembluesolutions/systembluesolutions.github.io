/**
 * SBS Check-In — backend (Google Apps Script)
 * System Blue Solutions
 *
 * Stores everything in a Google Sheet you own:
 *   Employees · Logs · Leaves
 * and selfies in a private Drive folder ("SBS Check-In Photos").
 *
 * Sign-in: employees enter their email, receive a 6-digit code, and get a
 * 30-day session. Admins (the owner of this script, plus anyone whose Role is
 * "Admin" in the Employees sheet) can edit everything. Employees can only
 * check in/out, take breaks, file leave and see their own attendance.
 *
 * SETUP (once):
 *   1. Run setup() from the editor and allow the permissions.
 *   2. Deploy > New deployment > Web app
 *        Execute as: Me      Who has access: Anyone
 *   3. Copy the Web app URL into API_URL in index.html.
 *
 * Running setup() again is safe: it keeps your data, updates the sheet
 * headers and (re)creates the monthly selfie clean-up.
 */

const TZ_DEFAULT = 'Asia/Manila';
const SESSION_DAYS = 30;
const CONSENT_VERSION = '2026-12-2';   // change this to ask everyone to agree again
const PHOTO_KEEP_DAYS = 30;          // selfies older than this are deleted each month

const SHEETS = {
  Employees: ['id', 'name', 'email', 'department', 'role', 'shiftStart', 'shiftEnd', 'breakMin', 'graceMin',
              'restDays', 'timezone', 'active', 'startDate', 'notes', 'consentAt', 'consentVersion',
              'rate', 'payoutMethod', 'payoutDetails', 'payoutUpdatedAt'],
  Logs:      ['logId', 'empId', 'name', 'type', 'at', 'date', 'time', 'location', 'photoId', 'status', 'note',
              'source', 'updatedBy', 'updatedAt'],
  Leaves:    ['leaveId', 'empId', 'name', 'type', 'from', 'to', 'days', 'reason', 'status', 'filedAt',
              'decidedBy', 'decidedAt', 'adminNote'],
  Corrections: ['corrId', 'empId', 'name', 'date', 'type', 'time', 'logId', 'reason', 'status', 'filedAt',
              'decidedBy', 'decidedAt', 'adminNote'],
  Holidays:  ['date', 'name', 'kind'],
  PayRuns:   ['runId', 'from', 'to', 'payDate', 'status', 'createdAt', 'updatedAt', 'finalizedAt', 'releasedAt', 'totals'],
  Payslips:  ['runId', 'empId', 'name', 'net', 'data', 'sentAt'],
};
const TYPES = ['shift_in', 'break_start', 'break_end', 'shift_out'];
const TYPE_LABEL = { shift_in: 'Shift In', break_start: 'Start Break', break_end: 'End Break', shift_out: 'Shift Out' };
const NEXT = { none: ['shift_in'], shift_in: ['break_start', 'shift_out'], break_start: ['break_end'],
               break_end: ['break_start', 'shift_out'], done: [] };
const LEAVE_TYPES = ['Vacation', 'Sick', 'Emergency', 'Unpaid', 'Other'];
const DOW = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];

/* ============================== Setup ============================== */

function setup() {
  const p = props_();
  let ss;
  if (p.getProperty('SHEET_ID')) {
    ss = SpreadsheetApp.openById(p.getProperty('SHEET_ID'));
  } else {
    ss = SpreadsheetApp.create('SBS Check-In Data');
    p.setProperty('SHEET_ID', ss.getId());
  }
  ss.setSpreadsheetTimeZone(TZ_DEFAULT);
  Object.keys(SHEETS).forEach(name => {
    const cols = SHEETS[name];
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, sh.getMaxRows(), cols.length).setNumberFormat('@');
    sh.getRange(1, 1, 1, cols.length).setValues([cols]).setFontWeight('bold').setBackground('#EAF1FD');
    sh.setFrozenRows(1);
  });
  const def = ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 1) ss.deleteSheet(def);

  if (!p.getProperty('PHOTO_FOLDER_ID')) {
    p.setProperty('PHOTO_FOLDER_ID', DriveApp.createFolder('SBS Check-In Photos').getId());
  }
  const me = String(Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (me && !p.getProperty('ADMINS')) p.setProperty('ADMINS', me);
  MailApp.getRemainingDailyQuota(); // asks for the email permission now

  // Monthly clean-up: on the 1st of each month, delete selfies older than PHOTO_KEEP_DAYS.
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'monthlyCleanup')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('monthlyCleanup').timeBased().onMonthDay(1).atHour(2).inTimezone(TZ_DEFAULT).create();

  Logger.log('Setup done. Data sheet: ' + ss.getUrl());
  Logger.log('Admin: ' + p.getProperty('ADMINS'));
  Logger.log('Monthly selfie clean-up scheduled (1st of each month, 2 AM Manila time).');
  Logger.log('Next: Deploy > New deployment > Web app (Execute as: Me, Who has access: Anyone).');
}

/* ============================== HTTP ============================== */

function doGet() {
  return ContentService.createTextOutput('SBS Check-In API is running.');
}

function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    out = { ok: true, data: route_(req) };
  } catch (err) {
    out = { ok: false, error: String(err && err.message ? err.message : err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function route_(r) {
  const a = r.action;
  if (a === 'requestCode') return requestCode_(r.email);
  if (a === 'verifyCode') return verifyCode_(r.email, r.code);

  const u = session_(r.token);
  switch (a) {
    case 'logout': props_().deleteProperty('s_' + r.token); return true;
    case 'me': return me_(u);
    case 'consent': return locked_(() => consent_(u, r.version));
    case 'log': return locked_(() => log_(u, r));
    case 'myAttendance': return myAttendance_(u, r.from, r.to);
    case 'fileLeave': return locked_(() => fileLeave_(u, r));
    case 'cancelLeave': return locked_(() => cancelLeave_(u, r.leaveId));
    case 'photo': return photo_(u, r.photoId);
    case 'savePayout': return locked_(() => savePayout_(u, r.method, r.details));
    case 'fileCorrection': return locked_(() => fileCorrection_(u, r));
    case 'cancelCorrection': return locked_(() => cancelReq_(u, 'Corrections', 'corrId', r.corrId));
    case 'myPayslips': return myPayslips_(u);
  }
  if (!u.isAdmin) throw new Error('Only admins can do that.');
  switch (a) {
    case 'adminOverview': return adminOverview_();
    case 'adminAttendance': return adminAttendance_(r.from, r.to, r.empId);
    case 'adminLogs': return adminLogs_(r.from, r.to, r.empId, r.status);
    case 'adminSaveLog': return locked_(() => adminSaveLog_(u, r.log));
    case 'adminSetLogStatus': return locked_(() => adminSetLogStatus_(u, r.ids, r.status));
    case 'adminDeleteLog': return locked_(() => adminDeleteLog_(r.logId));
    case 'adminLeaves': return adminLeaves_(r.status);
    case 'adminDecideLeave': return locked_(() => adminDecideLeave_(u, r.leaveId, r.status, r.note));
    case 'adminSaveLeave': return locked_(() => adminSaveLeave_(u, r.leave));
    case 'adminDeleteLeave': return locked_(() => adminDeleteLeave_(r.leaveId));
    case 'adminEmployees': return rows_('Employees').map(pubEmp_);
    case 'adminSaveEmployee': return locked_(() => adminSaveEmployee_(r.employee, r.originalId));
    case 'adminDeleteEmployee': return locked_(() => adminDeleteEmployee_(r.id));
    case 'adminRequests': return adminRequests_(r.status);
    case 'adminDecideCorrection': return locked_(() => adminDecideCorrection_(u, r.corrId, r.status, r.note));
    case 'adminHolidays': return rows_('Holidays').sort((a, b) => a.date < b.date ? -1 : 1).map(h => ({ date: h.date, name: h.name, kind: h.kind }));
    case 'adminSaveHoliday': return locked_(() => adminSaveHoliday_(r.holiday, r.originalDate));
    case 'adminDeleteHoliday': return locked_(() => adminDeleteHoliday_(r.date));
    case 'adminPayRuns': return adminPayRuns_();
    case 'adminCreateRun': return locked_(() => adminCreateRun_(r.end));
    case 'adminPaySettings': return locked_(() => adminPaySettings_(r.anchor));
    case 'adminRun': return adminRun_(r.runId);
    case 'adminCalcRun': return locked_(() => calcRun_(r.runId));
    case 'adminAdjust': return locked_(() => adminAdjust_(r.runId, r.empId, r.adj));
    case 'adminRunStatus': return locked_(() => adminRunStatus_(u, r.runId, r.status));
    case 'adminReleaseRun': return locked_(() => adminReleaseRun_(r.runId, r.link));
    case 'adminDeleteRun': return locked_(() => adminDeleteRun_(r.runId));
  }
  throw new Error('Unknown action: ' + a);
}

/* ============================== Sign-in ============================== */

function cleanEmail_(e) {
  const v = String(e || '').trim().toLowerCase();
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(v)) throw new Error('Enter a valid email address.');
  return v;
}
function admins_() {
  return String(props_().getProperty('ADMINS') || '').toLowerCase().split(',').map(s => s.trim()).filter(String);
}
function findUser_(email) {
  const emp = rows_('Employees').find(x => String(x.email).toLowerCase() === email && !isNo_(x.active));
  const isAdmin = admins_().indexOf(email) >= 0 || (emp && String(emp.role).toLowerCase() === 'admin');
  if (!emp && !isAdmin) return null;
  return { email: email, isAdmin: !!isAdmin, emp: emp || null };
}
function hash_(s) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s));
}

function requestCode_(rawEmail) {
  const email = cleanEmail_(rawEmail);
  const user = findUser_(email);
  if (!user) throw new Error('This email isn’t registered. Ask your admin to add you.');
  const c = CacheService.getScriptCache();
  if (c.get('cool_' + email)) throw new Error('A code was just sent. Wait a minute before asking for another.');
  const code = String(Math.floor(100000 + Math.random() * 900000));
  c.put('otp_' + email, JSON.stringify({ h: hash_(email + code), n: 0 }), 600);
  c.put('cool_' + email, '1', 60);
  const name = user.emp ? user.emp.name.split(' ')[0] : 'there';
  MailApp.sendEmail({
    to: email,
    name: 'SBS Check-In',
    subject: 'Your SBS Check-In code: ' + code,
    htmlBody: '<div style="font-family:Arial,sans-serif;font-size:15px;color:#111">' +
      '<p>Hi ' + esc_(name) + ',</p><p>Your sign-in code for System Blue Solutions Check-In is:</p>' +
      '<p style="font-size:30px;font-weight:bold;letter-spacing:6px;color:#1E63E0">' + code + '</p>' +
      '<p>It expires in 10 minutes. If you didn’t ask for it, you can ignore this email.</p></div>',
  });
  return { sent: true };
}

function verifyCode_(rawEmail, code) {
  const email = cleanEmail_(rawEmail);
  const c = CacheService.getScriptCache();
  const raw = c.get('otp_' + email);
  if (!raw) throw new Error('That code has expired. Ask for a new one.');
  const otp = JSON.parse(raw);
  if (otp.n >= 5) { c.remove('otp_' + email); throw new Error('Too many tries. Ask for a new code.'); }
  if (hash_(email + String(code || '').trim()) !== otp.h) {
    otp.n++; c.put('otp_' + email, JSON.stringify(otp), 600);
    throw new Error('Wrong code. Check the email and try again.');
  }
  c.remove('otp_' + email);
  const user = findUser_(email);
  if (!user) throw new Error('This email isn’t registered.');
  pruneSessions_();
  const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  props_().setProperty('s_' + token, JSON.stringify({ e: email, x: Date.now() + SESSION_DAYS * 864e5 }));
  return { token: token, me: me_(user) };
}

function session_(token) {
  if (!token || !/^[a-f0-9]{64}$/.test(token)) throw new Error('SIGNED_OUT');
  const raw = props_().getProperty('s_' + token);
  if (!raw) throw new Error('SIGNED_OUT');
  const s = JSON.parse(raw);
  if (s.x < Date.now()) { props_().deleteProperty('s_' + token); throw new Error('SIGNED_OUT'); }
  const user = findUser_(s.e);
  if (!user) { props_().deleteProperty('s_' + token); throw new Error('SIGNED_OUT'); }
  return user;
}
function pruneSessions_() {
  const all = props_().getProperties(), now = Date.now();
  Object.keys(all).forEach(k => {
    if (k.indexOf('s_') !== 0) return;
    try { if (JSON.parse(all[k]).x < now) props_().deleteProperty(k); } catch (e) { props_().deleteProperty(k); }
  });
}

/* ============================== Employee actions ============================== */

function me_(u) {
  const out = { email: u.email, isAdmin: u.isAdmin, emp: u.emp ? selfEmp_(u.emp) : null,
    consentVersion: CONSENT_VERSION, photoKeepDays: PHOTO_KEEP_DAYS, contact: admins_()[0] || '',
    consented: !u.emp || u.emp.consentVersion === CONSENT_VERSION };
  if (u.isAdmin) {
    out.counts = {
      pendingLeaves: rows_('Leaves').filter(l => l.status === 'Pending').length,
      pendingLogs: rows_('Logs').filter(l => l.status === 'Pending').length,
      pendingCorrections: rows_('Corrections').filter(l => l.status === 'Pending').length,
    };
  }
  if (!u.emp) return out;
  const byFiled = (a, b) => num_(b.filedAt) - num_(a.filedAt);
  out.corrections = rows_('Corrections').filter(x => x.empId === u.emp.id).sort(byFiled).slice(0, 30).map(pubRow_);
  const emp = u.emp, tz = tz_(emp), today = dateKey_(Date.now(), tz);
  const logs = rows_('Logs').filter(l => l.empId === emp.id);
  const leaves = rows_('Leaves').filter(l => l.empId === emp.id);
  const cur = currentShift_(logs, tz);
  const monday = addDays_(today, -((weekday_(today) + 6) % 7));
  out.today = today;
  out.state = cur.state;
  out.allowed = NEXT[cur.state];
  out.shiftDate = cur.date;
  out.shift = cur.logs.map(pubLog_);
  out.week = daySummaries_(emp, logs, leaves, monday, addDays_(monday, 6));
  out.leaves = leaves.sort((a, b) => num_(b.filedAt) - num_(a.filedAt)).slice(0, 30).map(pubLeave_);
  return out;
}

/** The shift the employee is in now (or today's finished one). */
function currentShift_(logs, tz) {
  const now = Date.now(), today = dateKey_(now, tz);
  const ok = logs.filter(l => l.status !== 'Rejected').sort((a, b) => num_(a.at) - num_(b.at));
  const last = ok[ok.length - 1];
  if (last && last.type !== 'shift_out' && now - num_(last.at) < 20 * 36e5) {
    return { state: last.type, date: last.date, logs: ok.filter(l => l.date === last.date) };
  }
  const todays = ok.filter(l => l.date === today);
  if (todays.some(l => l.type === 'shift_out')) return { state: 'done', date: today, logs: todays };
  return { state: 'none', date: today, logs: todays.filter(l => l.type === 'shift_out') };
}

function log_(u, r) {
  const emp = u.emp;
  if (!emp) throw new Error('Your admin account has no employee record. Add yourself under Employees to check in.');
  if (TYPES.indexOf(r.type) < 0) throw new Error('Unknown action.');
  needConsent_(emp);
  const tz = tz_(emp), now = Date.now();
  const cur = currentShift_(rows_('Logs').filter(l => l.empId === emp.id), tz);
  if (NEXT[cur.state].indexOf(r.type) < 0) {
    throw new Error(cur.state === 'done' ? 'You already shifted out today.' : 'That action isn’t available right now. Refresh the page.');
  }
  const m = /^data:image\/(jpeg|png);base64,(.+)$/.exec(String(r.photo || ''));
  if (!m) throw new Error('A selfie is required.');
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 2e6) throw new Error('The photo is too large.');
  const shiftDate = cur.state === 'none' ? dateKey_(now, tz) : cur.date;
  const file = folder_().createFile(Utilities.newBlob(bytes, 'image/' + m[1],
    shiftDate + '_' + emp.id + '_' + r.type + '.' + (m[1] === 'png' ? 'png' : 'jpg')));
  const row = {
    logId: newId_('L'), empId: emp.id, name: emp.name, type: r.type, at: now, date: shiftDate,
    time: fmtTime_(now, tz), location: text_(r.location, 200), photoId: file.getId(), status: 'Pending',
    note: '', source: 'Employee', updatedBy: '', updatedAt: '',
  };
  append_('Logs', row);
  const out = me_(u);
  out.saved = pubLog_(row);
  return out;
}

function myAttendance_(u, from, to) {
  if (!u.emp) throw new Error('No employee record for this account.');
  const emp = u.emp, tz = tz_(emp), today = dateKey_(Date.now(), tz);
  to = isDate_(to) ? to : today;
  from = isDate_(from) ? from : addDays_(to, -13);
  checkRange_(from, to);
  const logs = rows_('Logs').filter(l => l.empId === emp.id);
  const leaves = rows_('Leaves').filter(l => l.empId === emp.id);
  return {
    from: from, to: to,
    days: daySummaries_(emp, logs, leaves, from, to),
    logs: logs.filter(l => l.date >= from && l.date <= to).sort((a, b) => num_(b.at) - num_(a.at)).map(pubLog_),
  };
}

function fileLeave_(u, r) {
  const emp = u.emp;
  if (!emp) throw new Error('No employee record for this account.');
  needConsent_(emp);
  const lv = cleanLeave_(emp, { type: r.type, from: r.from, to: r.to, reason: r.reason });
  const clash = rows_('Leaves').find(x => x.empId === emp.id && (x.status === 'Pending' || x.status === 'Approved') &&
    x.from <= lv.to && x.to >= lv.from);
  if (clash) throw new Error('You already have a ' + clash.status.toLowerCase() + ' leave on those dates.');
  const row = Object.assign(lv, { leaveId: newId_('V'), empId: emp.id, name: emp.name, status: 'Pending',
    filedAt: Date.now(), decidedBy: '', decidedAt: '', adminNote: '' });
  append_('Leaves', row);
  try {
    MailApp.sendEmail({
      to: admins_().join(','), name: 'SBS Check-In',
      subject: 'Leave request: ' + emp.name + ' (' + row.type + ', ' + row.from + (row.to !== row.from ? ' to ' + row.to : '') + ')',
      htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px">' + esc_(emp.name) + ' filed a ' +
        esc_(row.type) + ' leave for ' + row.days + ' day(s): ' + row.from + ' to ' + row.to + '.<br><br>Reason: ' +
        esc_(row.reason || '—') + '<br><br>Open SBS Check-In → Leave Requests to approve or reject it.</div>',
    });
  } catch (e) { /* email is a courtesy; the request is saved either way */ }
  return me_(u);
}

function cancelLeave_(u, id) {
  const lv = rows_('Leaves').find(x => x.leaveId === id);
  if (!lv || !u.emp || lv.empId !== u.emp.id) throw new Error('Leave not found.');
  if (lv.status !== 'Pending') throw new Error('Only pending requests can be cancelled.');
  lv.status = 'Cancelled';
  update_('Leaves', lv);
  return me_(u);
}

function needConsent_(emp) {
  if (emp.consentVersion !== CONSENT_VERSION) throw new Error('Please read and accept the privacy notice first. Refresh the page to see it.');
}

function consent_(u, version) {
  if (!u.emp) throw new Error('No employee record for this account.');
  if (version !== CONSENT_VERSION) throw new Error('The privacy notice was updated. Refresh the page and read it again.');
  const emp = rows_('Employees').find(e => e.id === u.emp.id);
  emp.consentAt = Date.now();
  emp.consentVersion = CONSENT_VERSION;
  update_('Employees', emp);
  u.emp = emp;
  return me_(u);
}

/** Runs on the 1st of each month (see setup). Deletes selfies older than PHOTO_KEEP_DAYS. */
function monthlyCleanup() {
  const cutoff = Date.now() - PHOTO_KEEP_DAYS * 864e5;
  let n = 0;
  locked_(() => {
    const sh = sh_('Logs'), head = SHEETS.Logs;
    rows_('Logs').forEach(r => {
      if (!r.photoId || r.photoId === 'deleted' || num_(r.at) >= cutoff) return;
      try { DriveApp.getFileById(r.photoId).setTrashed(true); } catch (e) {}
      r.photoId = 'deleted';
      sh.getRange(r._row, 1, 1, head.length).setValues([head.map(h => val_(r[h]))]);
      n++;
    });
  });
  Logger.log('Deleted ' + n + ' selfies older than ' + PHOTO_KEEP_DAYS + ' days.');
  return n;
}

function photo_(u, id) {
  if (!id || id === 'deleted') throw new Error('This photo was deleted.');
  const log = rows_('Logs').find(l => l.photoId === id && id);
  if (!log) throw new Error('Photo not found.');
  if (!u.isAdmin && (!u.emp || log.empId !== u.emp.id)) throw new Error('Not allowed.');
  const blob = DriveApp.getFileById(id).getBlob();
  return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
}

/* ============================== Admin actions ============================== */

function adminOverview_() {
  const emps = rows_('Employees').filter(e => !isNo_(e.active));
  const logs = rows_('Logs'), leaves = rows_('Leaves');
  const team = emps.map(emp => {
    const tz = tz_(emp), today = dateKey_(Date.now(), tz);
    const mine = logs.filter(l => l.empId === emp.id), myLv = leaves.filter(l => l.empId === emp.id);
    const cur = currentShift_(mine, tz);
    const day = daySummaries_(emp, mine, myLv, cur.date < today ? cur.date : today, today);
    const last = cur.logs.slice().sort((a, b) => num_(b.at) - num_(a.at))[0];
    return { emp: pubEmp_(emp), state: cur.state, today: day[day.length - 1], shiftDay: day[0],
             last: last ? pubLog_(last) : null };
  });
  return {
    team: team,
    pendingLeaves: leaves.filter(l => l.status === 'Pending').length,
    pendingLogs: logs.filter(l => l.status === 'Pending').length,
  };
}

function adminAttendance_(from, to, empId) {
  const today = dateKey_(Date.now(), TZ_DEFAULT);
  to = isDate_(to) ? to : today;
  from = isDate_(from) ? from : addDays_(to, -6);
  checkRange_(from, to);
  const logs = rows_('Logs'), leaves = rows_('Leaves');
  const emps = rows_('Employees').filter(e => empId ? e.id === empId : !isNo_(e.active));
  return {
    from: from, to: to,
    rows: emps.map(emp => ({
      emp: pubEmp_(emp),
      days: daySummaries_(emp, logs.filter(l => l.empId === emp.id), leaves.filter(l => l.empId === emp.id), from, to),
    })),
  };
}

function adminLogs_(from, to, empId, status) {
  const today = dateKey_(Date.now(), TZ_DEFAULT);
  to = isDate_(to) ? to : today;
  from = isDate_(from) ? from : addDays_(to, -6);
  return rows_('Logs')
    .filter(l => l.date >= from && l.date <= to && (!empId || l.empId === empId) && (!status || l.status === status))
    .sort((a, b) => num_(b.at) - num_(a.at)).slice(0, 1000).map(pubLog_);
}

function adminSaveLog_(u, L) {
  L = L || {};
  const emp = rows_('Employees').find(e => e.id === L.empId);
  if (!emp) throw new Error('Pick an employee.');
  if (TYPES.indexOf(L.type) < 0) throw new Error('Pick a log type.');
  if (!isDate_(L.date)) throw new Error('Enter a valid date.');
  if (!/^\d{2}:\d{2}$/.test(String(L.time || ''))) throw new Error('Enter a valid time.');
  const status = ['Pending', 'Approved', 'Rejected'].indexOf(L.status) >= 0 ? L.status : 'Approved';
  const tz = tz_(emp);
  let at = Utilities.parseDate(L.date + ' ' + L.time, tz, 'yyyy-MM-dd HH:mm').getTime();
  // A night shift's after-midnight logs belong to the shift's start date.
  if (emp.shiftEnd <= emp.shiftStart && L.type !== 'shift_in' && L.time < emp.shiftStart) at += 864e5;
  const fields = { empId: emp.id, name: emp.name, type: L.type, at: at, date: L.date, time: fmtTime_(at, tz),
    location: text_(L.location, 200), status: status, note: text_(L.note, 500), updatedBy: u.email, updatedAt: Date.now() };
  if (L.logId) {
    const row = rows_('Logs').find(x => x.logId === L.logId);
    if (!row) throw new Error('Log not found.');
    update_('Logs', Object.assign(row, fields));
    return pubLog_(row);
  }
  const row = Object.assign({ logId: newId_('L'), photoId: '', source: 'Admin' }, fields);
  append_('Logs', row);
  return pubLog_(row);
}

function adminSetLogStatus_(u, ids, status) {
  if (['Pending', 'Approved', 'Rejected'].indexOf(status) < 0) throw new Error('Bad status.');
  const set = {};
  (ids || []).forEach(id => set[id] = 1);
  const sh = sh_('Logs'), head = SHEETS.Logs, now = Date.now();
  let n = 0;
  rows_('Logs').forEach(r => {
    if (!set[r.logId]) return;
    r.status = status; r.updatedBy = u.email; r.updatedAt = now;
    sh.getRange(r._row, 1, 1, head.length).setValues([head.map(h => val_(r[h]))]);
    n++;
  });
  return { updated: n };
}

function adminDeleteLog_(id) {
  const row = rows_('Logs').find(x => x.logId === id);
  if (!row) throw new Error('Log not found.');
  if (row.photoId && row.photoId !== 'deleted') { try { DriveApp.getFileById(row.photoId).setTrashed(true); } catch (e) {} }
  sh_('Logs').deleteRow(row._row);
  return true;
}

function adminLeaves_(status) {
  return rows_('Leaves').filter(l => !status || l.status === status)
    .sort((a, b) => num_(b.filedAt) - num_(a.filedAt)).map(pubLeave_);
}

function adminDecideLeave_(u, id, status, note) {
  if (['Approved', 'Rejected', 'Pending'].indexOf(status) < 0) throw new Error('Bad status.');
  const lv = rows_('Leaves').find(x => x.leaveId === id);
  if (!lv) throw new Error('Leave not found.');
  lv.status = status; lv.adminNote = text_(note, 500); lv.decidedBy = u.email; lv.decidedAt = Date.now();
  update_('Leaves', lv);
  const emp = rows_('Employees').find(e => e.id === lv.empId);
  if (emp && emp.email && status !== 'Pending') {
    try {
      MailApp.sendEmail({
        to: emp.email, name: 'SBS Check-In',
        subject: 'Your leave request was ' + status.toLowerCase(),
        htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px">Hi ' + esc_(emp.name.split(' ')[0]) +
          ',<br><br>Your ' + esc_(lv.type) + ' leave for ' + lv.from + (lv.to !== lv.from ? ' to ' + lv.to : '') +
          ' was <b>' + status.toLowerCase() + '</b>.' + (lv.adminNote ? '<br><br>Note: ' + esc_(lv.adminNote) : '') + '</div>',
      });
    } catch (e) {}
  }
  return pubLeave_(lv);
}

function adminSaveLeave_(u, L) {
  L = L || {};
  const emp = rows_('Employees').find(e => e.id === L.empId);
  if (!emp) throw new Error('Pick an employee.');
  const lv = cleanLeave_(emp, L);
  const status = ['Pending', 'Approved', 'Rejected', 'Cancelled'].indexOf(L.status) >= 0 ? L.status : 'Approved';
  const fields = Object.assign(lv, { empId: emp.id, name: emp.name, status: status, adminNote: text_(L.adminNote, 500),
    decidedBy: u.email, decidedAt: Date.now() });
  if (L.leaveId) {
    const row = rows_('Leaves').find(x => x.leaveId === L.leaveId);
    if (!row) throw new Error('Leave not found.');
    update_('Leaves', Object.assign(row, fields));
    return pubLeave_(row);
  }
  const row = Object.assign({ leaveId: newId_('V'), filedAt: Date.now() }, fields);
  append_('Leaves', row);
  return pubLeave_(row);
}

function adminDeleteLeave_(id) {
  const row = rows_('Leaves').find(x => x.leaveId === id);
  if (!row) throw new Error('Leave not found.');
  sh_('Leaves').deleteRow(row._row);
  return true;
}

function adminSaveEmployee_(e, originalId) {
  e = e || {};
  const all = rows_('Employees');
  const name = text_(e.name, 120);
  if (name.length < 2) throw new Error('Enter the employee’s full name.');
  const email = cleanEmail_(e.email);
  let id = text_(e.id, 40).toUpperCase();
  if (!id) {
    const nums = all.map(x => (/^SBS-(\d+)$/.exec(x.id) || [])[1]).filter(Boolean).map(Number);
    id = 'SBS-' + String((nums.length ? Math.max.apply(null, nums) : 0) + 1).padStart(3, '0');
  }
  if (!/^[A-Z0-9-]+$/.test(id)) throw new Error('Employee ID can only have letters, numbers and dashes.');
  const existing = originalId ? all.find(x => x.id === originalId) : null;
  if (originalId && !existing) throw new Error('Employee not found.');
  if (all.some(x => x !== existing && x.id === id)) throw new Error('Employee ID ' + id + ' is already used.');
  if (all.some(x => x !== existing && String(x.email).toLowerCase() === email)) throw new Error('That email is already used by another employee.');
  const hhmm = (v, d) => /^\d{2}:\d{2}$/.test(String(v || '')) ? v : d;
  const rest = String(e.restDays || '').split(',').map(s => s.trim()).filter(s => DOW.indexOf(s) >= 0);
  const row = Object.assign(existing || {}, {
    id: id, name: name, email: email, department: text_(e.department, 80),
    role: String(e.role).toLowerCase() === 'admin' ? 'Admin' : 'Employee',
    shiftStart: hhmm(e.shiftStart, '08:00'), shiftEnd: hhmm(e.shiftEnd, '17:00'),
    breakMin: clampNum_(e.breakMin, 0, 240, 60), graceMin: clampNum_(e.graceMin, 0, 120, 5),
    restDays: rest.join(','), timezone: validTz_(e.timezone) ? e.timezone : TZ_DEFAULT,
    active: isNo_(e.active) ? 'No' : 'Yes', startDate: isDate_(e.startDate) ? e.startDate : '', notes: text_(e.notes, 500),
    rate: Math.max(0, Math.round(num_(e.rate) * 100) / 100),
  });
  if (e.payoutMethod !== undefined || e.payoutDetails !== undefined) {
    const pm = cleanPayout_(e.payoutMethod, e.payoutDetails, true);
    if (pm.method !== (row.payoutMethod || '') || pm.details !== (row.payoutDetails || '')) {
      row.payoutMethod = pm.method; row.payoutDetails = pm.details; row.payoutUpdatedAt = pm.details ? Date.now() : '';
    }
  }
  if (existing) {
    update_('Employees', row);
    if (originalId !== id || existing.name !== name) renameInLogs_(originalId, id, name);
  } else {
    append_('Employees', row);
  }
  return pubEmp_(row);
}

function renameInLogs_(oldId, id, name) {
  ['Logs', 'Leaves'].forEach(s => {
    const sh = sh_(s), head = SHEETS[s];
    rows_(s).forEach(r => {
      if (r.empId !== oldId) return;
      r.empId = id; r.name = name;
      sh.getRange(r._row, 1, 1, head.length).setValues([head.map(h => val_(r[h]))]);
    });
  });
}

function adminDeleteEmployee_(id) {
  const row = rows_('Employees').find(x => x.id === id);
  if (!row) throw new Error('Employee not found.');
  sh_('Employees').deleteRow(row._row);
  return true;
}

/* ============================== Attendance math ============================== */

function daySummaries_(emp, logs, leaves, from, to) {
  const tz = tz_(emp), now = Date.now(), today = dateKey_(now, tz);
  const rest = restDays_(emp.restDays), grace = num_(emp.graceMin), hols = holidays_();
  const by = {};
  logs.forEach(l => { if (l.status !== 'Rejected') (by[l.date] = by[l.date] || []).push(l); });
  const out = [];
  for (let d = from, n = 0; d <= to && n < 400; d = addDays_(d, 1), n++) {
    const ls = (by[d] || []).sort((a, b) => num_(a.at) - num_(b.at));
    const lv = leaves.find(x => x.status === 'Approved' && x.from <= d && x.to >= d);
    const pendLv = leaves.find(x => x.status === 'Pending' && x.from <= d && x.to >= d);
    const isRest = rest.indexOf(weekday_(d)) >= 0, hol = hols[d];
    const s = { date: d, dow: DOW[weekday_(d)], rest: isRest, leave: lv ? lv.type : '', leavePending: !!pendLv,
                holiday: hol ? hol.name : '', holidayKind: hol ? hol.kind : '',
                code: '', in: '', out: '', workedMin: 0, breakMin: 0, lateMin: 0, earlyMin: 0, logs: ls.length };
    if (ls.length) {
      const first = ls.find(l => l.type === 'shift_in');
      const outs = ls.filter(l => l.type === 'shift_out'), last = outs[outs.length - 1];
      const lastLog = ls[ls.length - 1];
      const open = lastLog.type !== 'shift_out' && now - num_(lastLog.at) < 20 * 36e5;
      const t = totals_(ls, open ? now : num_(lastLog.at));
      s.workedMin = Math.round(t.worked / 6e4); s.breakMin = Math.round(t.brk / 6e4);
      s.in = first ? fmtTime_(num_(first.at), tz) : '';
      s.out = last ? fmtTime_(num_(last.at), tz) : '';
      const sched = schedule_(emp, d);
      if (!isRest && !hol) {
        if (first) s.lateMin = Math.max(0, Math.round((num_(first.at) - sched.start) / 6e4));
        if (last) s.earlyMin = Math.max(0, Math.round((sched.end - num_(last.at)) / 6e4));
      }
      const late = s.lateMin > grace, early = s.earlyMin > 0;
      if (!last) s.code = open ? 'ON' : 'INC';
      else s.code = late && early ? 'LE' : late ? 'L' : early ? 'E' : 'P';
      if (!late) s.lateMin = 0;
    } else if (lv) s.code = 'LV';
    else if (isRest) s.code = 'R';
    else if (hol) s.code = 'H';
    else if (emp.startDate && d < emp.startDate) s.code = '-';
    else if (d > today) s.code = 'S';
    else if (d === today) s.code = now < schedule_(emp, d).end ? 'NY' : 'A';
    else s.code = 'A';
    out.push(s);
  }
  return out;
}

function totals_(ls, end) {
  let worked = 0, brk = 0, start = null, bStart = null;
  ls.forEach(l => {
    const at = num_(l.at);
    if (l.type === 'shift_in') start = at;
    if (l.type === 'break_start') { if (start) worked += at - start; start = null; bStart = at; }
    if (l.type === 'break_end') { if (bStart) brk += at - bStart; bStart = null; start = at; }
    if (l.type === 'shift_out') { if (start) worked += at - start; start = null; }
  });
  if (start && end > start) worked += end - start;
  if (bStart && end > bStart) brk += end - bStart;
  return { worked: worked, brk: brk };
}

function schedule_(emp, d) {
  const tz = tz_(emp), s = emp.shiftStart || '08:00', e = emp.shiftEnd || '17:00';
  const start = Utilities.parseDate(d + ' ' + s, tz, 'yyyy-MM-dd HH:mm').getTime();
  let end = Utilities.parseDate(d + ' ' + e, tz, 'yyyy-MM-dd HH:mm').getTime();
  if (end <= start) end += 864e5;
  return { start: start, end: end };
}

/* ============================== Helpers ============================== */

function cleanLeave_(emp, L) {
  if (LEAVE_TYPES.indexOf(L.type) < 0) throw new Error('Pick a leave type.');
  if (!isDate_(L.from) || !isDate_(L.to)) throw new Error('Pick the leave dates.');
  if (L.to < L.from) throw new Error('The end date is before the start date.');
  checkRange_(L.from, L.to, 60);
  const rest = restDays_(emp.restDays);
  let days = 0;
  for (let d = L.from; d <= L.to; d = addDays_(d, 1)) if (rest.indexOf(weekday_(d)) < 0) days++;
  return { type: L.type, from: L.from, to: L.to, days: days, reason: text_(L.reason, 500) };
}

function pubEmp_(e) {
  const out = {};
  SHEETS.Employees.forEach(k => out[k] = e[k]);
  out.breakMin = num_(e.breakMin); out.graceMin = num_(e.graceMin); out.rate = num_(e.rate); out.payoutUpdatedAt = num_(e.payoutUpdatedAt);
  out.timezone = tz_(e);
  return out;
}
/** What an employee sees about themselves: everything except the admin-only notes. */
function selfEmp_(e) { const o = pubEmp_(e); delete o.notes; return o; }
function pubRow_(r) { const o = Object.assign({}, r); delete o._row; return o; }
function pubLog_(l) {
  const out = {};
  SHEETS.Logs.forEach(k => out[k] = l[k]);
  out.at = num_(l.at); out.label = TYPE_LABEL[l.type] || l.type;
  return out;
}
function pubLeave_(l) {
  const out = {};
  SHEETS.Leaves.forEach(k => out[k] = l[k]);
  out.days = num_(l.days); out.filedAt = num_(l.filedAt);
  return out;
}

function props_() { return PropertiesService.getScriptProperties(); }
let SS_ = null;
function ss_() {
  if (!SS_) {
    const id = props_().getProperty('SHEET_ID');
    if (!id) throw new Error('The admin needs to run setup() first.');
    SS_ = SpreadsheetApp.openById(id);
  }
  return SS_;
}
function sh_(name) { return ss_().getSheetByName(name); }
function folder_() { return DriveApp.getFolderById(props_().getProperty('PHOTO_FOLDER_ID')); }

function rows_(name) {
  const sh = sh_(name), head = SHEETS[name], tz = ss_().getSpreadsheetTimeZone();
  const last = sh.getLastRow();
  if (last < 2) return [];
  const vals = sh.getRange(2, 1, last - 1, head.length).getValues();
  const out = [];
  vals.forEach((r, i) => {
    if (r[0] === '' || r[0] === null) return;
    const o = { _row: i + 2 };
    head.forEach((h, j) => {
      let v = r[j];
      if (v instanceof Date) v = /^(shiftStart|shiftEnd)$/.test(h) ? Utilities.formatDate(v, tz, 'HH:mm')
        : h === 'time' ? Utilities.formatDate(v, tz, 'h:mm a') : Utilities.formatDate(v, tz, 'yyyy-MM-dd');
      o[h] = v === null || v === undefined ? '' : (typeof v === 'string' ? v : (typeof v === 'number' ? v : String(v)));
    });
    out.push(o);
  });
  return out;
}
function val_(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'number') return String(v);
  if (typeof v === 'string' && /^[=+@]/.test(v)) return "'" + v;
  return v;
}
function append_(name, obj) {
  const sh = sh_(name), head = SHEETS[name], r = sh.getLastRow() + 1;
  sh.getRange(r, 1, 1, head.length).setNumberFormat('@').setValues([head.map(h => val_(obj[h]))]);
}
function update_(name, obj) {
  const head = SHEETS[name];
  sh_(name).getRange(obj._row, 1, 1, head.length).setNumberFormat('@').setValues([head.map(h => val_(obj[h]))]);
}
function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function newId_(p) { return p + Date.now().toString(36).toUpperCase() + Math.floor(Math.random() * 1296).toString(36).toUpperCase(); }
function num_(v) { const n = Number(v); return isFinite(n) ? n : 0; }
function clampNum_(v, lo, hi, d) { const n = Number(v); return isFinite(n) && String(v) !== '' ? Math.min(hi, Math.max(lo, Math.round(n))) : d; }
function text_(v, max) { return String(v === null || v === undefined ? '' : v).trim().slice(0, max); }
function isNo_(v) { return /^(no|false|0|inactive)$/i.test(String(v || '').trim()); }
function isDate_(s) { return /^\d{4}-\d{2}-\d{2}$/.test(String(s || '')); }
function esc_(s) { return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c])); }
function validTz_(tz) { try { return !!tz && Utilities.formatDate(new Date(), tz, 'Z') !== null && /\//.test(tz); } catch (e) { return false; } }
function tz_(emp) { return emp && validTz_(emp.timezone) ? emp.timezone : TZ_DEFAULT; }
function dateKey_(ms, tz) { return Utilities.formatDate(new Date(ms), tz, 'yyyy-MM-dd'); }
function fmtTime_(ms, tz) { return Utilities.formatDate(new Date(ms), tz, 'h:mm a'); }
function addDays_(ds, n) { const d = new Date(ds + 'T12:00:00Z'); d.setUTCDate(d.getUTCDate() + n); return d.toISOString().slice(0, 10); }
function weekday_(ds) { return new Date(ds + 'T12:00:00Z').getUTCDay(); }
function restDays_(s) { return String(s || '').split(',').map(x => DOW.indexOf(x.trim())).filter(i => i >= 0); }
function checkRange_(from, to, max) {
  if (to < from) throw new Error('The end date is before the start date.');
  const days = (new Date(to + 'T12:00:00Z') - new Date(from + 'T12:00:00Z')) / 864e5;
  if (days > (max || 92)) throw new Error('Pick a range of ' + (max || 92) + ' days or less.');
}

/* ============================== Requests: attendance corrections ============================== */


function fileCorrection_(u, r) {
  const emp = u.emp;
  if (!emp) throw new Error('No employee record for this account.');
  needConsent_(emp);
  if (!isDate_(r.date)) throw new Error('Pick the date to correct.');
  if (TYPES.indexOf(r.type) < 0) throw new Error('Pick which log to correct.');
  if (!/^\d{2}:\d{2}$/.test(String(r.time || ''))) throw new Error('Enter the correct time.');
  const reason = text_(r.reason, 500);
  if (!reason) throw new Error('Say what happened.');
  let logId = '';
  if (r.logId) {
    const log = rows_('Logs').find(l => l.logId === r.logId && l.empId === emp.id);
    if (!log) throw new Error('That log wasn’t found.');
    logId = log.logId;
  }
  append_('Corrections', { corrId: newId_('C'), empId: emp.id, name: emp.name, date: r.date, type: r.type, time: r.time,
    logId: logId, reason: reason, status: 'Pending', filedAt: Date.now(), decidedBy: '', decidedAt: '', adminNote: '' });
  notifyAdmins_('Attendance correction: ' + emp.name + ' (' + r.date + ')',
    esc_(emp.name) + ' asked to ' + (logId ? 'change' : 'add') + ' a ' + esc_(TYPE_LABEL[r.type]) + ' at ' + r.time +
    ' on ' + r.date + '.<br><br>Reason: ' + esc_(reason));
  return me_(u);
}

function cancelReq_(u, sheet, key, id) {
  const row = rows_(sheet).find(x => x[key] === id);
  if (!row || !u.emp || row.empId !== u.emp.id) throw new Error('Request not found.');
  if (row.status !== 'Pending') throw new Error('Only pending requests can be cancelled.');
  row.status = 'Cancelled';
  update_(sheet, row);
  return me_(u);
}

function adminRequests_(status) {
  return rows_('Corrections').filter(x => !status || x.status === status)
    .sort((a, b) => num_(b.filedAt) - num_(a.filedAt)).slice(0, 500).map(pubRow_);
}


function adminDecideCorrection_(u, id, status, note) {
  if (['Approved', 'Rejected', 'Pending'].indexOf(status) < 0) throw new Error('Bad status.');
  const row = rows_('Corrections').find(x => x.corrId === id);
  if (!row) throw new Error('Request not found.');
  if (status === 'Approved' && row.status !== 'Approved') {
    const existing = row.logId ? rows_('Logs').find(l => l.logId === row.logId) : null;
    const saved = adminSaveLog_(u, { logId: existing ? existing.logId : '', empId: row.empId, type: row.type, date: row.date,
      time: row.time, status: 'Approved', location: existing ? existing.location : '',
      note: 'Correction approved: ' + row.reason });
    if (!existing) {
      const log = rows_('Logs').find(l => l.logId === saved.logId);
      log.source = 'Correction';
      update_('Logs', log);
    }
  }
  Object.assign(row, { status: status, adminNote: text_(note, 500), decidedBy: u.email, decidedAt: Date.now() });
  update_('Corrections', row);
  tellEmployee_(row.empId, 'Your attendance correction was ' + status.toLowerCase(),
    'Your request to ' + (row.logId ? 'change' : 'add') + ' a ' + esc_(TYPE_LABEL[row.type]) + ' at ' + row.time + ' on ' +
    row.date + ' was <b>' + status.toLowerCase() + '</b>.' + (row.adminNote ? '<br><br>Note: ' + esc_(row.adminNote) : ''), status);
  return pubRow_(row);
}

function notifyAdmins_(subject, html, page) {
  try {
    MailApp.sendEmail({ to: admins_().join(','), name: 'SBS Check-In', subject: subject,
      htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px">' + html + '<br><br>Open SBS Check-In → ' + (page || 'Attendance Corrections') + ' to review it.</div>' });
  } catch (e) {}
}
function tellEmployee_(empId, subject, html, status) {
  if (status === 'Pending') return;
  const emp = rows_('Employees').find(e => e.id === empId);
  if (!emp || !emp.email) return;
  try {
    MailApp.sendEmail({ to: emp.email, name: 'SBS Check-In', subject: subject,
      htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px">Hi ' + esc_(emp.name.split(' ')[0]) + ',<br><br>' + html + '</div>' });
  } catch (e) {}
}

/* ============================== Holidays ============================== */

let HOL_ = null;
function holidays_() {
  if (!HOL_) { HOL_ = {}; rows_('Holidays').forEach(h => { HOL_[h.date] = { name: h.name, kind: h.kind === 'Special' ? 'Special' : 'Regular' }; }); }
  return HOL_;
}
function adminSaveHoliday_(h, originalDate) {
  h = h || {};
  if (!isDate_(h.date)) throw new Error('Pick the holiday date.');
  const name = text_(h.name, 120);
  if (!name) throw new Error('Enter the holiday name.');
  const kind = h.kind === 'Special' ? 'Special' : 'Regular';
  const all = rows_('Holidays');
  const existing = originalDate ? all.find(x => x.date === originalDate) : null;
  if (all.some(x => x !== existing && x.date === h.date)) throw new Error('There is already a holiday on ' + h.date + '.');
  const row = Object.assign(existing || {}, { date: h.date, name: name, kind: kind });
  if (existing) update_('Holidays', row); else append_('Holidays', row);
  HOL_ = null;
  return { date: row.date, name: row.name, kind: row.kind };
}
function adminDeleteHoliday_(date) {
  const row = rows_('Holidays').find(x => x.date === date);
  if (!row) throw new Error('Holiday not found.');
  sh_('Holidays').deleteRow(row._row);
  HOL_ = null;
  return true;
}

/* ============================== Payout details ============================== */

function cleanPayout_(method, details, allowEmpty) {
  method = String(method || '').trim();
  details = text_(details, 300);
  if (!details && allowEmpty) return { method: '', details: '' };
  if (['Wise', 'Stripe'].indexOf(method) < 0) throw new Error('Pick Wise or Stripe.');
  if (!details) throw new Error('Enter your ' + method + ' link or the email on your ' + method + ' account.');
  const isUrl = /^https:\/\/[^\s<>"']+$/i.test(details), isEmail = /^[^\s@<>"']+@[^\s@<>"']+\.[^\s@<>"']+$/.test(details);
  if (!isUrl && !isEmail) throw new Error('Enter a link that starts with https:// or an email address.');
  return { method: method, details: details };
}

function savePayout_(u, method, details) {
  if (!u.emp) throw new Error('No employee record for this account.');
  needConsent_(u.emp);
  const pm = cleanPayout_(method, details, false);
  const emp = rows_('Employees').find(e => e.id === u.emp.id);
  const before = emp.payoutMethod ? emp.payoutMethod + ': ' + emp.payoutDetails : 'none';
  emp.payoutMethod = pm.method; emp.payoutDetails = pm.details; emp.payoutUpdatedAt = Date.now();
  update_('Employees', emp);
  u.emp = emp;
  notifyAdmins_('Payout details changed: ' + emp.name,
    esc_(emp.name) + ' (' + esc_(emp.id) + ') changed their payout details.<br><br>Before: ' + esc_(before) +
    '<br>Now: ' + esc_(pm.method + ': ' + pm.details) +
    '<br><br>If you didn’t expect this, check with them before the next payout.', 'Employees');
  return me_(u);
}

/* ============================== Payroll (hourly contractors, USD, biweekly Friday cutoff) ============================== */

const CURRENCY = 'USD';
const DEFAULT_ANCHOR = '2026-12-25'; // a cutoff Friday; periods are the 14 days ending on it, then every 2 weeks
const PAY_DELAY_DAYS = 7;            // payday is the Friday one week after the cutoff

function anchor_() { const a = props_().getProperty('PAY_ANCHOR'); return isDate_(a) ? a : DEFAULT_ANCHOR; }
function adminPaySettings_(anchor) {
  if (anchor !== undefined) {
    if (!isDate_(anchor) || weekday_(anchor) !== 5) throw new Error('Pick a Friday as the cutoff date.');
    if (rows_('PayRuns').some(r => !isCutoff_(r.to, anchor))) throw new Error('Existing pay runs use the current schedule. Delete the drafts first, or keep the current cutoff Friday.');
    props_().setProperty('PAY_ANCHOR', anchor);
  }
  return { anchor: anchor_(), currency: CURRENCY };
}
function isCutoff_(d, anchor) {
  const diff = Math.round((new Date(d + 'T12:00:00Z') - new Date((anchor || anchor_()) + 'T12:00:00Z')) / 864e5);
  return diff % 14 === 0;
}
/** Cutoff Fridays around today: the current open period's end, plus past ones. */
function cutoffList_() {
  const today = dateKey_(Date.now(), TZ_DEFAULT), a = anchor_();
  const diff = Math.round((new Date(today + 'T12:00:00Z') - new Date(a + 'T12:00:00Z')) / 864e5);
  const next = addDays_(a, Math.ceil(diff / 14) * 14);
  const out = [];
  for (let i = -1; i < 12; i++) out.push(addDays_(next, -14 * i));
  return { current: next, list: out };
}

function adminPayRuns_() {
  const runs = rows_('PayRuns').sort((a, b) => a.to < b.to ? 1 : -1).map(r => {
    const o = pubRow_(r); o.totals = r.totals ? JSON.parse(r.totals) : null; return o;
  });
  const c = cutoffList_();
  return { runs: runs, anchor: anchor_(), currency: CURRENCY, current: c.current, cutoffs: c.list, payDelay: PAY_DELAY_DAYS };
}

function adminCreateRun_(end) {
  if (!isDate_(end) || !isCutoff_(end)) throw new Error('Pick one of the cutoff Fridays.');
  const runId = end;
  if (!rows_('PayRuns').some(r => r.runId === runId)) {
    append_('PayRuns', { runId: runId, from: addDays_(end, -13), to: end, payDate: addDays_(end, PAY_DELAY_DAYS), status: 'Draft',
      createdAt: Date.now(), updatedAt: Date.now(), finalizedAt: '', releasedAt: '', totals: '' });
    calcRun_(runId);
  }
  return adminRun_(runId);
}

function adminRun_(runId) {
  const run = rows_('PayRuns').find(r => r.runId === runId);
  if (!run) throw new Error('Pay run not found.');
  const o = pubRow_(run); o.totals = run.totals ? JSON.parse(run.totals) : null;
  const emps = {};
  rows_('Employees').forEach(e => emps[e.id] = e);
  o.slips = rows_('Payslips').filter(p => p.runId === runId).map(p => {
    const sl = JSON.parse(p.data), e = emps[sl.empId];
    // Show the contractor's current payout details until the run is released; after that, keep what was paid to.
    if (run.status !== 'Released' && e) { sl.payoutMethod = e.payoutMethod || ''; sl.payoutDetails = e.payoutDetails || ''; }
    sl.sentAt = num_(p.sentAt);
    return sl;
  }).sort((a, b) => a.name < b.name ? -1 : 1);
  return o;
}

function calcRun_(runId, onlyEmpId, adjOverride) {
  const run = rows_('PayRuns').find(r => r.runId === runId);
  if (!run) throw new Error('Pay run not found.');
  if (run.status !== 'Draft') throw new Error('This pay run is ' + run.status.toLowerCase() + '. Reopen it to make changes.');
  const old = rows_('Payslips').filter(p => p.runId === runId);
  const oldAdj = {};
  old.forEach(p => { try { oldAdj[p.empId] = JSON.parse(p.data).adj; } catch (e) {} });
  if (onlyEmpId) oldAdj[onlyEmpId] = adjOverride;
  const logs = rows_('Logs'), leaves = rows_('Leaves');
  const emps = rows_('Employees').filter(e => !isNo_(e.active) || old.some(p => p.empId === e.id));
  const slips = emps.map(emp => calcSlip_(emp, run, logs.filter(l => l.empId === emp.id), leaves.filter(l => l.empId === emp.id), oldAdj[emp.id]));
  const sh = sh_('Payslips');
  old.sort((a, b) => b._row - a._row).forEach(p => sh.deleteRow(p._row));
  slips.forEach(sl => append_('Payslips', { runId: runId, empId: sl.empId, name: sl.name, net: sl.net, data: JSON.stringify(sl), sentAt: '' }));
  const totals = { employees: slips.length, hours: 0, gross: 0, deductions: 0, net: 0, warnings: 0 };
  slips.forEach(sl => { totals.hours += sl.hours; totals.gross += sl.gross; totals.deductions += sl.totalDeductions; totals.net += sl.net; totals.warnings += sl.warnings.length; });
  ['hours', 'gross', 'deductions', 'net'].forEach(k => totals[k] = r2_(totals[k]));
  run.totals = JSON.stringify(totals); run.updatedAt = Date.now();
  update_('PayRuns', run);
  return adminRun_(runId);
}

function calcSlip_(emp, run, logs, leaves, adj) {
  adj = adj || {};
  const days = daySummaries_(emp, logs, leaves, run.from, run.to);
  const rate = num_(emp.rate);
  const WORKED = ['P', 'L', 'E', 'LE', 'INC', 'ON'];
  const c = { daysWorked: 0, workedMin: 0, leaveDays: 0, incomplete: 0,
    pendingLogs: logs.filter(l => l.status === 'Pending' && l.date >= run.from && l.date <= run.to).length };
  const daily = [];
  days.forEach(d => {
    if (d.workedMin > 0 || WORKED.indexOf(d.code) >= 0) {
      c.daysWorked++; c.workedMin += d.workedMin; if (d.code === 'INC') c.incomplete++;
      daily.push({ date: d.date, in: d.in, out: d.out, min: d.workedMin });
    }
    if (d.code === 'LV') c.leaveDays++;
  });
  const hours = r2_(c.workedMin / 60);
  const earnings = [], deductions = [], warnings = [];
  if (!rate) warnings.push('No hourly rate set. Add one on the Employees page.');
  if (!emp.payoutDetails) warnings.push('No payout details yet. Ask them to add their Wise or Stripe link.');
  if (c.pendingLogs) warnings.push(c.pendingLogs + ' log(s) in this period are still pending validation.');
  if (c.incomplete) warnings.push(c.incomplete + ' day(s) have no shift out, so those hours stop at the last log.');
  earnings.push({ label: 'Hours worked (' + hours + 'h × ' + fmtUsd_(rate) + ')', amount: hours * rate });
  const bonus = Math.max(0, num_(adj.bonus)), reimb = Math.max(0, num_(adj.reimbursement)), other = Math.max(0, num_(adj.deduction));
  if (bonus) earnings.push({ label: adj.bonusLabel ? text_(adj.bonusLabel, 60) : 'Bonus', amount: bonus });
  if (reimb) earnings.push({ label: adj.reimbursementLabel ? text_(adj.reimbursementLabel, 60) : 'Reimbursement', amount: reimb });
  if (other) deductions.push({ label: adj.deductionLabel ? text_(adj.deductionLabel, 60) : 'Deduction', amount: other });
  const gross = earnings.reduce((t, x) => t + x.amount, 0), ded = deductions.reduce((t, x) => t + x.amount, 0), net = gross - ded;
  if (net < 0) warnings.push('Net pay is below zero. Check the adjustments.');
  const R = x => Object.assign(x, { amount: r2_(x.amount) });
  return {
    empId: emp.id, name: emp.name, email: emp.email, department: emp.department, rate: rate, currency: CURRENCY, hours: hours,
    period: { from: run.from, to: run.to, payDate: run.payDate }, counts: c, daily: daily,
    earnings: earnings.map(R), deductions: deductions.map(R), gross: r2_(gross), totalDeductions: r2_(ded), net: r2_(net),
    payoutMethod: emp.payoutMethod || '', payoutDetails: emp.payoutDetails || '',
    adj: { bonus: bonus, bonusLabel: text_(adj.bonusLabel, 60), reimbursement: reimb, reimbursementLabel: text_(adj.reimbursementLabel, 60),
      deduction: other, deductionLabel: text_(adj.deductionLabel, 60), note: text_(adj.note, 300) },
    warnings: warnings,
  };
}

function r2_(n) { return Math.round((n + Number.EPSILON) * 100) / 100; }
function fmtUsd_(n) { return '$' + r2_(n).toLocaleString('en-US', { minimumFractionDigits: 2, maximumFractionDigits: 2 }); }

function adminAdjust_(runId, empId, adj) {
  if (!rows_('Employees').some(e => e.id === empId)) throw new Error('Employee not found.');
  return calcRun_(runId, empId, adj || {});
}

function adminRunStatus_(u, runId, status) {
  const run = rows_('PayRuns').find(r => r.runId === runId);
  if (!run) throw new Error('Pay run not found.');
  if (status === 'Finalized') {
    if (run.status !== 'Draft') throw new Error('Only a draft can be finalized.');
    run.status = 'Finalized'; run.finalizedAt = Date.now();
  } else if (status === 'Draft') {
    if (run.status === 'Released') throw new Error('Payslips were already released. Add a correction in the next pay run instead.');
    run.status = 'Draft'; run.finalizedAt = '';
  } else throw new Error('Bad status.');
  run.updatedAt = Date.now();
  update_('PayRuns', run);
  return adminRun_(runId);
}

function adminReleaseRun_(runId, link) {
  const run = rows_('PayRuns').find(r => r.runId === runId);
  if (!run) throw new Error('Pay run not found.');
  if (run.status !== 'Finalized') throw new Error('Finalize the pay run before releasing payslips.');
  const emps = {};
  rows_('Employees').forEach(e => emps[e.id] = e);
  let sent = 0, failed = 0;
  rows_('Payslips').filter(p => p.runId === runId).forEach(p => {
    const sl = JSON.parse(p.data), e = emps[sl.empId];
    if (e) { sl.payoutMethod = e.payoutMethod || ''; sl.payoutDetails = e.payoutDetails || ''; } // record where it was paid
    p.data = JSON.stringify(sl);
    if (sl.email) {
      try {
        MailApp.sendEmail({ to: sl.email, name: 'SBS Payroll', subject: 'Your payslip for ' + run.from + ' to ' + run.to,
          htmlBody: payslipHtml_(sl, /^https:\/\//.test(String(link || '')) ? link : '') });
        p.sentAt = Date.now(); sent++;
      } catch (err) { failed++; }
    } else failed++;
    update_('Payslips', p);
  });
  run.status = 'Released'; run.releasedAt = Date.now(); run.updatedAt = Date.now();
  update_('PayRuns', run);
  const out = adminRun_(runId); out.sent = sent; out.failed = failed;
  return out;
}

function adminDeleteRun_(runId) {
  const run = rows_('PayRuns').find(r => r.runId === runId);
  if (!run) throw new Error('Pay run not found.');
  if (run.status !== 'Draft') throw new Error('Only draft pay runs can be deleted.');
  const sh = sh_('Payslips');
  rows_('Payslips').filter(p => p.runId === runId).sort((a, b) => b._row - a._row).forEach(p => sh.deleteRow(p._row));
  sh_('PayRuns').deleteRow(run._row);
  return true;
}

function myPayslips_(u) {
  if (!u.emp) throw new Error('No employee record for this account.');
  const released = {};
  rows_('PayRuns').forEach(r => { if (r.status === 'Released') released[r.runId] = r; });
  return rows_('Payslips').filter(p => p.empId === u.emp.id && released[p.runId])
    .map(p => { const sl = JSON.parse(p.data); delete sl.warnings; delete sl.adj.note; sl.runId = p.runId; return sl; })
    .sort((a, b) => a.runId < b.runId ? 1 : -1);
}

function payslipHtml_(sl, link) {
  const row = (l, a) => '<tr><td style="padding:4px 0">' + esc_(l) + '</td><td style="padding:4px 0;text-align:right">' + fmtUsd_(a) + '</td></tr>';
  return '<div style="font-family:Arial,sans-serif;font-size:14px;color:#111;max-width:560px">' +
    '<p>Hi ' + esc_(sl.name.split(' ')[0]) + ',</p><p>Here is your payslip for <b>' + sl.period.from + ' to ' + sl.period.to + '</b>. Payday is <b>' + sl.period.payDate + '</b>.</p>' +
    '<div style="border:1px solid #E5E7EB;border-radius:10px;padding:16px">' +
    '<div style="font-size:12px;color:#6B7280">System Blue Solutions · ' + esc_(sl.empId) + ' · Independent contractor</div>' +
    '<div style="font-size:13px;color:#6B7280;margin-top:10px">Payout (USD)</div>' +
    '<div style="font-size:28px;font-weight:bold;color:#0F2557">' + fmtUsd_(sl.net) + '</div>' +
    '<h4 style="margin:16px 0 4px">Earnings</h4><table style="width:100%;border-collapse:collapse">' +
    sl.earnings.map(x => row(x.label, x.amount)).join('') + '</table>' +
    (sl.deductions.length ? '<h4 style="margin:16px 0 4px">Deductions</h4><table style="width:100%;border-collapse:collapse">' +
      sl.deductions.map(x => row(x.label, x.amount)).join('') + '</table>' : '') +
    '<table style="width:100%;border-collapse:collapse;margin-top:12px;border-top:1px solid #E5E7EB">' +
    '<tr><td style="padding:6px 0;font-weight:bold">Total payout</td><td style="padding:6px 0;text-align:right;font-weight:bold">' + fmtUsd_(sl.net) + '</td></tr></table>' +
    '<div style="font-size:12px;color:#6B7280;margin-top:8px">Paid to: ' + (sl.payoutMethod ? esc_(sl.payoutMethod + ' · ' + sl.payoutDetails) : 'no payout details on file') + '</div></div>' +
    (link ? '<p>You can also see it anytime in SBS Check-In → My Payroll: <a href="' + esc_(link) + '">' + esc_(link) + '</a></p>' : '') +
    '<p style="color:#6B7280;font-size:12px">If something looks wrong, reply to your admin before the next cutoff.</p></div>';
}
