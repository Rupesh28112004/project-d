/*****************************************************************************************
 * ALLO INNOWARE – Recurring Task Tracking, Pending Reports & Escalation Automation
 * ---------------------------------------------------------------------------------------
 * Works both inside Google Sheets AND as an Apps Script Web App / Sidebar / Popup UI:
 *   doGet(e)        – serves UI.html as a standalone Web App
 *   openAppDialog() – opens UI.html as a clean popup app inside Google Sheets
 *   openSidebar()   – opens UI.html as a compact sidebar inside Google Sheets
 *   setupSystem()   – builds the 5 sheets, formulas, validation, triggers; removes old/extra tabs + test rows
 *   handleEdit(e)   – installable onEdit: employee "Done" tick / manager "Acknowledged" tick
 *   runMonitor()    – every 30 min: overdue detection, daily rollover, manager/leadership alerts
 *   runAllTests()   – self-check of Tests 1–8: uses temporary rows, sends no real email, deletes them
 *                     afterwards and keeps only the pass/fail summary (shown in the App UI)
 *
 * Sheets: Task_Board · Manager_Console · Task_Master · Completion_Log · Config · Team
 * Team    – employees, role (Admin / Manager / Doer), who reports to which manager, PIN and permissions.
 *           The App shows each person only the tasks they may see (Doer = own, Manager = own + their doers).
 *****************************************************************************************/

const SS_ID = '1idZYdV8ZhTXgH2XupbF1gMb7IBwV6EswLZI7d-fVLdg';

const SH = {
  BOARD: 'Task_Board', CONSOLE: 'Manager_Console', MASTER: 'Task_Master', LOG: 'Completion_Log', CONFIG: 'Config',
  TESTS: 'Test_Results', GUIDE: 'How_It_Works', TEAM: 'Team'
};
// Tabs from the older version – deleted by setupSystem()
const OLD_TABS = ['Start Here', 'Manager_Dashboard', 'Email_Log', 'Run_Log'];
const TEST_HEAD = ['Run At', 'Test', 'Scenario (what was done)', 'Expected', 'Actual (what the system did)', 'Result'];
const TEST_PROP = 'LAST_TEST_RUN';   // Script Property holding the last self-check result

// Task_Board columns (1-based) – ONE row per task = its current open cycle
const B = { CYCLE: 1, TASKID: 2, TASK: 3, EMP: 4, FREQ: 5, DUE: 6, DUETIME: 7, PROOF: 8, STATUS: 9,
  INPUT: 10, DONE: 11, WA: 12, LASTAT: 13, LASTBY: 14, LASTPROOF: 15, CYCLENO: 16, MSG: 17 };
const B_HEAD = ['Cycle ID', 'Task ID', 'Task', 'Who', 'How often', 'Due date', 'Due time',
  'Proof needed', 'Status', '✍️ STEP 1: Ticket ID / today\'s update', '✅ STEP 2: Done',
  '📲 WhatsApp', 'Last done at', 'Last done by', 'Last proof', 'Cycle #', '💬 System message'];

// Task_Master columns
const M_HEAD = ['Task ID (auto)', '✍️ Task name', '✍️ Who will do it', 'Email (optional)', '✍️ How often',
  'Cycle days (auto)', 'Working days only (auto)', '✍️ Due time (HH:mm)', 'Proof type (auto)',
  'How to complete (instructions)', 'First due date (auto = today)', 'Active (auto = Yes)'];
const FREQS = ['Daily', 'Every 7 days', 'Every 15 days', 'Every 30 days'];

// Manager_Console columns – ONE row per overdue cycle (alert / escalation tracker)
const C = { CYCLE: 1, TASKID: 2, TASK: 3, EMP: 4, DUEAT: 5, DETECTED: 6, ALERTED: 7, ACTION: 8, ACK: 9,
  ACKAT: 10, ACKBY: 11, REMARK: 12, DONEAT: 13, ESCAT: 14, ESCREASON: 15, STATUS: 16, OUTCOME: 17 };
const C_HEAD = ['Cycle ID', 'Task ID', 'Task', 'Employee', 'Was Due At', 'Overdue Detected At',
  'Manager Alert Sent At', '👤 Manager Action', '👤 Acknowledged', 'Ack At', 'Ack By', '👤 Manager Remark',
  'Task Completed At', 'Leadership Escalated At', 'Escalation Reason', 'Status (auto)', 'Cycle Outcome'];
const ACTIONS = ['Followed up with employee', 'Deadline extended (see remark)', 'Task reassigned',
  'Escalate to leadership now'];

const LOG_HEAD = ['Logged At', 'Cycle ID', 'Task ID', 'Task', 'Assigned To', 'Cycle #', 'Was Due At',
  'Completed At', 'Completed By', 'Proof Type', 'Ticket ID / Update', 'Result', 'Next Due Date'];
let CFG_CACHE_ = null, TASKS_CACHE_ = null, SS_CACHE_ = null, TZ_CACHE_ = null;
let NOW_OVERRIDE_ = null;   // used only by the self-check (simulated clock)
let EMAIL_TRAIL_ = [];      // emails of this execution (the self-check counts them)

/* ================================ BASIC HELPERS ================================ */
function ss_() {
  if (SS_CACHE_) return SS_CACHE_;
  try {
    const act = SpreadsheetApp.getActiveSpreadsheet();
    if (act) return (SS_CACHE_ = act);
  } catch (e) {}
  return (SS_CACHE_ = SpreadsheetApp.openById(SS_ID));
}
function sh_(n) { return ss_().getSheetByName(n); }
function TZ_() { return TZ_CACHE_ || (TZ_CACHE_ = ss_().getSpreadsheetTimeZone()); }
function actorEmail_() {
  try { return Session.getActiveUser().getEmail() || ''; } catch (e) { return ''; }
}
function cfg_() {
  if (CFG_CACHE_) return CFG_CACHE_;
  const sh = sh_(SH.CONFIG), o = {};
  if (!sh) return (CFG_CACHE_ = o);
  const n = sh.getLastRow();
  if (n >= 2) sh.getRange(2, 1, n - 1, 2).getValues().forEach(r => { if (r[0]) o[String(r[0]).trim()] = r[1]; });
  return (CFG_CACHE_ = o);
}
function cfgNum_(k, d) { const v = cfg_()[k]; const n = Number(v); return (v === '' || v == null || isNaN(n)) ? d : n; }
function sysNow_() {
  return NOW_OVERRIDE_ ? new Date(NOW_OVERRIDE_.getTime()) : new Date();
}
function isTestClock_() { return !!NOW_OVERRIDE_; }
function isTestId_(id) { return /^X\d/.test(String(id)); }
function dkey_(d) { return Utilities.formatDate(d, TZ_(), 'yyyy-MM-dd'); }
function dateOnly_(d) { return Utilities.parseDate(dkey_(new Date(d)), TZ_(), 'yyyy-MM-dd'); }
function addDays_(d, n) { return dateOnly_(new Date(dateOnly_(d).getTime() + n * 86400000 + 12 * 3600000)); }
function at_(date, hhmm) { return Utilities.parseDate(dkey_(new Date(date)) + ' ' + hhmm, TZ_(), 'yyyy-MM-dd HH:mm'); }
function fmt_(d, p) { return (d instanceof Date) ? Utilities.formatDate(d, TZ_(), p || 'dd-MMM-yyyy HH:mm') : ''; }
function timeStr_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ_(), 'HH:mm');
  const s = String(v == null ? '' : v).trim();
  return /^\d{1,2}:\d{2}$/.test(s) ? ('0' + s).slice(-5) : '18:00';
}
function lastRowByCol_(sh, col) {
  const max = sh.getLastRow(); if (max < 1) return 0;
  const v = sh.getRange(1, col, max, 1).getValues();
  for (let i = v.length - 1; i >= 0; i--) if (v[i][0] !== '' && v[i][0] !== null) return i + 1;
  return 0;
}
function isWorkingDay_(d) {
  const days = String(cfg_().WORKING_DAYS || 'Mon,Tue,Wed,Thu,Fri,Sat').split(',')
    .map(s => s.trim().slice(0, 3).toLowerCase());
  return days.indexOf(Utilities.formatDate(d, TZ_(), 'EEE').toLowerCase()) >= 0;
}
function nextWorkingOnOrAfter_(d) {
  let x = dateOnly_(d);
  for (let i = 0; i < 14; i++) { if (isWorkingDay_(x)) return x; x = addDays_(x, 1); }
  return x;
}
function tasks_() {
  if (TASKS_CACHE_) return TASKS_CACHE_;
  const sh = sh_(SH.MASTER), o = {}, n = lastRowByCol_(sh, 1);
  if (n >= 2) sh.getRange(2, 1, n - 1, 12).getValues().forEach(r => {
    const id = String(r[0]).trim(); if (!id) return;
    o[id] = { id, name: String(r[1]), emp: String(r[2]).trim(), email: String(r[3]).trim(), freq: String(r[4]),
      days: Number(r[5]) || freqDays_(r[4]), workOnly: String(r[6]).toLowerCase().indexOf('y') === 0, dueTime: timeStr_(r[7]),
      proof: String(r[8]).trim() || 'Ticket ID', how: String(r[9]),
      firstDue: (r[10] instanceof Date) ? r[10] : null, active: String(r[11]).trim() };
  });
  return (TASKS_CACHE_ = o);
}
function isDaily_(t) { return t.days === 1; }
function freqDays_(f) {
  const s = String(f || '').toLowerCase();
  if (s.indexOf('daily') >= 0 || s.indexOf('every day') >= 0) return 1;
  const m = s.match(/(\d+)/); return m ? Number(m[1]) : 0;
}

/* ================================ APPS SCRIPT UI ENTRYPOINTS ================================ */
function doGet() {
  return HtmlService.createTemplateFromFile('UI').evaluate()
    .setTitle('Allo Innoware · Recurring Task Tracker')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function openAppDialog() {
  const html = HtmlService.createTemplateFromFile('UI').evaluate().setWidth(1080).setHeight(680);
  SpreadsheetApp.getUi().showModalDialog(html, 'Allo Innoware · Recurring Task Tracker');
}
function openSidebar() {
  const html = HtmlService.createTemplateFromFile('UI').evaluate().setTitle('Task Tracker');
  SpreadsheetApp.getUi().showSidebar(html);
}

/* ================================ ADD / EDIT TASKS (Task_Master) ================================ */
function onMasterEdit_(row0, nrows) {
  const sh = sh_(SH.MASTER);
  const ids = lastRowByCol_(sh, 1) > 1 ? sh.getRange(2, 1, lastRowByCol_(sh, 1) - 1, 1).getValues().map(r => String(r[0])) : [];
  let maxN = 0;
  ids.forEach(id => { const m = id.match(/^T(\d+)$/); if (m) maxN = Math.max(maxN, Number(m[1])); });
  const msgs = [];
  for (let row = row0; row < row0 + nrows; row++) {
    if (row < 2) continue;
    const rg = sh.getRange(row, 1, 1, 12), r = rg.getValues()[0];
    const name = String(r[1]).trim(), who = String(r[2]).trim(), freq = String(r[4]).trim();
    if (!name || !who || !freq) continue;
    const days = freqDays_(freq);
    if (!days) { msgs.push('Row ' + row + ': "How often" must be Daily or "Every N days"'); continue; }
    if (/^X\d/.test(String(r[0]))) continue;
    if (!String(r[0]).trim()) { maxN++; r[0] = 'T' + ('0' + maxN).slice(-2); }
    r[5] = days;
    if (!String(r[6]).trim()) r[6] = 'Yes';
    if (!String(r[7]).trim()) r[7] = days === 1 ? '11:00' : '18:00';
    if (!String(r[8]).trim()) r[8] = days === 1 ? 'Daily Update' : 'Ticket ID';
    if (!String(r[9]).trim()) r[9] = days === 1
      ? 'Type today\'s update in STEP 1 → tap 📲 to post it in WhatsApp → tick STEP 2'
      : 'Do the task on the portal → type the Ticket ID in STEP 1 → tick STEP 2';
    if (!(r[10] instanceof Date)) r[10] = dateOnly_(sysNow_());
    if (!String(r[11]).trim()) r[11] = 'Yes';
    sh.getRange(row, 8).setNumberFormat('@');
    r[7] = timeStr_(r[7]);
    rg.setValues([r]);
  }
  TASKS_CACHE_ = null;
  const added = syncBoard_();
  const updated = refreshBoardFromMaster_();
  SpreadsheetApp.flush();
  try {
    SpreadsheetApp.getActiveSpreadsheet().toast((added ? '✅ ' + added + ' new task(s) added to Task_Board. ' : '') +
      (updated ? 'Task_Board updated. ' : '') + msgs.join(' '), 'Task_Master', 6);
  } catch (x) {}
}
function refreshBoardFromMaster_() {
  const sh = sh_(SH.BOARD), tasks = tasks_(), n = lastRowByCol_(sh, 2);
  if (n < 2) return 0;
  const v = sh.getRange(2, 1, n - 1, 8).getValues();
  let changed = 0;
  for (let i = v.length - 1; i >= 0; i--) {
    const t = tasks[String(v[i][1])];
    if (!t) continue;
    if (t.active.toLowerCase() === 'no') { sh.deleteRow(i + 2); changed++; continue; }
    const want = [t.name, t.emp, t.freq];
    if (String(v[i][2]) !== want[0] || String(v[i][3]) !== want[1] || String(v[i][4]) !== want[2] ||
        timeStr_(v[i][6]) !== t.dueTime || String(v[i][7]) !== t.proof) {
      sh.getRange(i + 2, 3, 1, 3).setValues([want]);
      sh.getRange(i + 2, 7, 1, 2).setValues([[t.dueTime, t.proof]]);
      changed++;
    }
  }
  return changed;
}

/* ================================ CYCLE LOGIC ================================ */
function nextDue_(task, due, now) {
  const today = dateOnly_(now); due = dateOnly_(due);
  if (isDaily_(task)) {
    const base = due > today ? due : today;
    const n = addDays_(base, 1);
    return task.workOnly ? nextWorkingOnOrAfter_(n) : n;
  }
  if (!task.workOnly) {
    let n = addDays_(due, task.days);
    while (n < today) n = addDays_(n, task.days);
    return n;
  }
  // Working days only: follow the fixed schedule (first due + N, + 2N …) and move a date that falls on a
  // holiday/weekend to the next working day. Anchoring on the schedule stops the dates drifting by a day
  // each time one is shifted.
  let n = task.firstDue ? dateOnly_(task.firstDue) : due;
  while (n <= due || n < today) n = addDays_(n, task.days);
  return nextWorkingOnOrAfter_(n);
}
function newBoardRow_(t, due, cycleNo, lastAt, lastBy, lastProof, msg) {
  return [t.id + '-' + fmt_(due, 'yyyyMMdd'), t.id, t.name, t.emp, t.freq, due, t.dueTime, t.proof,
    null, '', false, null, lastAt || '', lastBy || '', lastProof || '', cycleNo, msg || ''];
}
function setRowVals_(sh, row, a) {
  sh.getRange(row, 1, 1, 8).setValues([a.slice(0, 8)]);
  sh.getRange(row, 10, 1, 2).setValues([a.slice(9, 11)]);
  sh.getRange(row, 13, 1, 5).setValues([a.slice(12, 17)]);
}
function boardRowOf_(id) {
  const sh = sh_(SH.BOARD), n = lastRowByCol_(sh, 2); if (n < 2) return 0;
  const v = sh.getRange(2, 2, n - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === id) return i + 2;
  return 0;
}
function boardRowByCycle_(cycleId) {
  const sh = sh_(SH.BOARD), n = lastRowByCol_(sh, 1); if (n < 2) return 0;
  const v = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === cycleId) return i + 2;
  return 0;
}
function countBoard_(id) {
  const sh = sh_(SH.BOARD), n = lastRowByCol_(sh, 2); if (n < 2) return 0;
  return sh.getRange(2, 2, n - 1, 1).getValues().filter(r => String(r[0]) === id).length;
}
function syncBoard_(extraIds) {
  const sh = sh_(SH.BOARD), tasks = tasks_();
  const last = lastRowByCol_(sh, 2);
  const have = new Set(last > 1 ? sh.getRange(2, 2, last - 1, 1).getValues().map(r => String(r[0])) : []);
  let row = Math.max(last, 1) + 1, added = 0;
  const today = dateOnly_(sysNow_());
  Object.keys(tasks).forEach(k => {
    const t = tasks[k];
    const want = t.active.toLowerCase() === 'yes' || (extraIds && extraIds.indexOf(t.id) >= 0);
    if (!want || have.has(t.id)) return;
    let due = t.firstDue ? dateOnly_(t.firstDue) : today;
    if (isDaily_(t) && due < today) due = today;
    if (t.workOnly) due = nextWorkingOnOrAfter_(due);
    sh.getRange(row, B.DONE).insertCheckboxes();
    sh.getRange(row, B.DUETIME).setNumberFormat('@');
    setRowVals_(sh, row, newBoardRow_(t, due, 1, '', '', '', '🆕 Cycle 1 created automatically'));
    have.add(t.id); row++; added++;
  });
  return added;
}

/* ================================ COMPLETION (single point) ================================ */
function logIndex_() {
  const sh = sh_(SH.LOG), n = sh.getLastRow(), o = { cycles: {}, tickets: {} };
  if (n < 2) return o;
  sh.getRange(2, 1, n - 1, 13).getValues().forEach(r => {
    if (!r[1]) return;
    o.cycles[String(r[1])] = { completedAt: r[7], result: String(r[11]) };
    if (r[9] === 'Ticket ID' && String(r[10]).trim()) o.tickets[String(r[10]).trim().toUpperCase()] = String(r[1]);
  });
  return o;
}
function validateProof_(task, proof, idx) {
  if (task.proof === 'Daily Update') {
    if (proof.length < 15) return 'Type the update you shared in the WhatsApp group (min 15 characters) before marking Done';
    return null;
  }
  if (!proof) return 'Enter the portal Ticket ID before marking Done';
  if (!/^[A-Za-z0-9][A-Za-z0-9\-_\/#.]{2,39}$/.test(proof))
    return 'Ticket ID "' + proof + '" looks invalid (3–40 letters/numbers, no spaces)';
  const used = idx.tickets[proof.toUpperCase()];
  if (used) return 'Ticket ID ' + proof + ' was already used for cycle ' + used + ' – enter the new ticket';
  return null;
}
function completeCycle_(row, who) {
  const sh = sh_(SH.BOARD);
  const r = sh.getRange(row, 1, 1, 17).getValues()[0];
  const now = sysNow_(), stamp = ' (' + fmt_(now, 'dd-MMM HH:mm') + ')';
  const reject = m => {
    sh.getRange(row, B.DONE).setValue(false);
    sh.getRange(row, B.MSG).setValue('❌ ' + m + stamp);
    SpreadsheetApp.flush();
    return { ok: false, msg: m };
  };
  const task = tasks_()[String(r[B.TASKID - 1])];
  if (!task || !r[0]) return reject('Task not found in Task_Master');
  const cycleId = String(r[0]);
  const proof = String(r[B.INPUT - 1] == null ? '' : r[B.INPUT - 1]).trim();
  const idx = logIndex_();
  if (idx.cycles[cycleId]) return reject('Cycle ' + cycleId + ' is already recorded – no duplicate created');
  const err = validateProof_(task, proof, idx);
  if (err) return reject(err);

  const due = dateOnly_(r[B.DUE - 1]);
  const dueAt = at_(due, timeStr_(r[B.DUETIME - 1]));
  const lateH = (now.getTime() - dueAt.getTime()) / 36e5;
  const result = lateH > 0 ? 'Late by ' + lateH.toFixed(1) + ' h' : 'On time';
  const next = nextDue_(task, due, now);
  const cno = Number(r[B.CYCLENO - 1]) || 1;
  const by = who || (task.emp + ' (assignee – ticked on Task_Board)');

  sh_(SH.LOG).appendRow([new Date(), cycleId, task.id, task.name, task.emp, cno, dueAt, now, by, task.proof,
    proof, result, next]);
  markConsoleCompleted_(cycleId, now);
  setRowVals_(sh, row, newBoardRow_(task, next, cno + 1, now, by, proof,
    '✅ Cycle ' + cno + ' closed – ' + result + '. Next cycle created automatically: due ' +
    fmt_(next, 'dd-MMM-yyyy (EEE)') + ' by ' + task.dueTime));
  SpreadsheetApp.flush();
  return { ok: true, cycleId, next, result };
}

/* ================================ MANAGER CONSOLE ================================ */
function consoleRowOf_(cycleId) {
  const sh = sh_(SH.CONSOLE), n = lastRowByCol_(sh, 1); if (n < 2) return 0;
  const v = sh.getRange(2, 1, n - 1, 1).getValues();
  for (let i = 0; i < v.length; i++) if (String(v[i][0]) === cycleId) return i + 2;
  return 0;
}
function consoleStatus_(r) {
  const out = r[C.OUTCOME - 1], esc = r[C.ESCAT - 1], al = r[C.ALERTED - 1];
  const ack = r[C.ACK - 1] === true && !!r[C.ACKAT - 1];
  if (out === 'Completed') return esc ? '✅ Resolved after escalation' : '✅ Resolved – task completed';
  if (out === 'Missed') return esc ? '🚨 Missed – escalated to leadership'
    : (ack ? '☑️ Missed – manager acknowledged (closed)' : '⛔ Missed – awaiting manager acknowledgement');
  if (esc) return '🚨 Escalated to leadership – task still pending';
  if (ack) return '👀 Acknowledged – awaiting completion';
  if (al) return '🔔 Manager alerted – awaiting acknowledgement';
  return '⏳ Overdue – manager alert queued';
}
function refreshConsoleRow_(row) {
  const sh = sh_(SH.CONSOLE);
  sh.getRange(row, C.STATUS).setValue(consoleStatus_(sh.getRange(row, 1, 1, 17).getValues()[0]));
}
function markConsoleCompleted_(cycleId, now) {
  const row = consoleRowOf_(cycleId); if (!row) return;
  const sh = sh_(SH.CONSOLE);
  if (!sh.getRange(row, C.DONEAT).getValue()) {
    sh.getRange(row, C.DONEAT).setValue(now);
    sh.getRange(row, C.OUTCOME).setValue('Completed');
  }
  refreshConsoleRow_(row);
}
function applyAck_(row, who) {
  const sh = sh_(SH.CONSOLE);
  const r = sh.getRange(row, 1, 1, 17).getValues()[0];
  if (r[C.ACK - 1] !== true) {
    sh.getRange(row, C.ACKAT, 1, 2).setValues([['', '']]);
    refreshConsoleRow_(row); return { ok: false, msg: 'unticked' };
  }
  if (!String(r[C.ACTION - 1]).trim()) {
    sh.getRange(row, C.ACK).setValue(false);
    sh.getRange(row, C.STATUS).setValue('❌ Choose a Manager Action first, then tick Acknowledged');
    return { ok: false, msg: 'Choose a Manager Action first' };
  }
  if (!r[C.ACKAT - 1]) sh.getRange(row, C.ACKAT, 1, 2).setValues([[sysNow_(), who || cfg_().MANAGER_NAME || 'Manager']]);
  refreshConsoleRow_(row);
  return { ok: true };
}

/* ================================ EDIT TRIGGER ================================ */
function handleEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet(), name = sh.getName();
  if (name === SH.MASTER) {
    const lk = LockService.getDocumentLock();
    if (!lk.tryLock(20000)) return;
    try { onMasterEdit_(e.range.getRow(), e.range.getNumRows()); } finally { lk.releaseLock(); }
    return;
  }
  if (name === SH.TEAM) {
    const lk = LockService.getDocumentLock();
    if (!lk.tryLock(20000)) return;
    try { onTeamEdit_(e.range.getRow(), e.range.getNumRows(), e.range.getNumColumns() === 1 ? e.range.getColumn() : 0); }
    finally { lk.releaseLock(); }
    return;
  }
  if (name !== SH.BOARD && name !== SH.CONSOLE) return;
  const col = e.range.getColumn(), r0 = e.range.getRow(), nr = e.range.getNumRows();
  const watch = name === SH.BOARD ? [B.DONE] : [C.ACK, C.ACTION];
  if (e.range.getNumColumns() !== 1 || watch.indexOf(col) < 0 || r0 < 2) return;
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return;
  try {
    let who = '';
    try { who = e.user ? e.user.getEmail() : ''; } catch (x) { who = ''; }
    for (let row = r0; row < r0 + nr; row++) {
      if (name === SH.BOARD) {
        if (sh.getRange(row, B.DONE).getValue() === true) completeCycle_(row, who);
      } else if (col === C.ACK) {
        applyAck_(row, who);
      } else {
        refreshConsoleRow_(row);
      }
    }
  } finally { lock.releaseLock(); }
}

/* ================================ MONITOR (time trigger) ================================ */
function runMonitor() { runMonitor_({ source: 'Time trigger (every 30 min)' }); }
function runMonitorManual() {
  const s = runMonitor_({ source: 'Manual (menu)' });
  try { SpreadsheetApp.getActiveSpreadsheet().toast('New overdue: ' + s.newOverdue + ' | Manager emails: ' + s.mgrEmails +
    ' | Employee reminders: ' + s.empEmails +
    ' | Leadership emails: ' + s.leadEmails + ' | Daily cycles rolled: ' + s.rolled, 'Monitor run finished', 8); } catch (x) {}
}
function runMonitor_(opts) {
  opts = opts || {};
  const t0 = Date.now();
  const only = opts.only ? new Set(opts.only) : null;
  // Real runs never touch the self-check's temporary X rows; self-check runs touch only their own rows
  const inScope = id => only ? only.has(String(id)) : !isTestId_(id);
  const stats = { rolled: 0, newOverdue: 0, mgrEmails: 0, leadEmails: 0, empEmails: 0 };
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) { logRun_(opts.source, stats, t0, 'SKIPPED – another run in progress'); return stats; }
  let result = 'OK', err = null;
  try {
    CFG_CACHE_ = null; TASKS_CACHE_ = null;
    const now = sysNow_(), tasks = tasks_();
    const grace = cfgNum_('ALERT_GRACE_MIN', 0), ackSla = cfgNum_('ACK_SLA_HOURS', 4), resSla = cfgNum_('RESOLVE_SLA_HOURS', 24);
    if (!only) { syncBoard_(); refreshBoardFromMaster_(); }
    const bsh = sh_(SH.BOARD), csh = sh_(SH.CONSOLE);
    const bn = lastRowByCol_(bsh, 1);
    const bv = bn > 1 ? bsh.getRange(2, 1, bn - 1, 17).getValues() : [];

    // 1) Overdue detection → one Manager_Console row per cycle (keyed by Cycle ID → never duplicated)
    const cn0 = lastRowByCol_(csh, 1);
    const existing = new Set(cn0 > 1 ? csh.getRange(2, 1, cn0 - 1, 1).getValues().map(r => String(r[0])) : []);
    let crow = Math.max(cn0, 1) + 1;
    bv.forEach(r => {
      const id = String(r[1]); if (!r[0] || !inScope(id)) return;
      const dueAt = at_(r[5], timeStr_(r[6]));
      if (now.getTime() > dueAt.getTime() + grace * 60000 && !existing.has(String(r[0]))) {
        csh.getRange(crow, C.ACK).insertCheckboxes();
        csh.getRange(crow, 1, 1, 17).setValues([[r[0], id, r[2], r[3], dueAt, now, '', '', false, '', '', '', '', '', '',
          '⏳ Overdue – manager alert queued', '']]);
        existing.add(String(r[0])); crow++; stats.newOverdue++;
      }
    });

    // 2) Daily rollover: a daily cycle not done by end of its day is closed as MISSED and today's cycle opens
    const today = dateOnly_(now);
    let idx = logIndex_();
    bv.forEach((r, i) => {
      const id = String(r[1]), t = tasks[id];
      if (!r[0] || !t || !isDaily_(t) || !inScope(id)) return;
      const due = dateOnly_(r[5]); if (due >= today) return;
      const cycleId = String(r[0]), cno = Number(r[15]) || 1;
      const next = t.workOnly ? nextWorkingOnOrAfter_(today) : today;
      if (!idx.cycles[cycleId]) {
        sh_(SH.LOG).appendRow([new Date(), cycleId, id, t.name, t.emp, cno, at_(due, t.dueTime), '', 'System (auto)',
          t.proof, '', 'MISSED', next]);
        idx.cycles[cycleId] = { result: 'MISSED' };
      }
      const crw = consoleRowOf_(cycleId); if (crw) csh.getRange(crw, C.OUTCOME).setValue('Missed');
      setRowVals_(bsh, i + 2, newBoardRow_(t, next, cno + 1, r[12], r[13], r[14],
        '⛔ Cycle ' + cno + ' (' + fmt_(due, 'dd-MMM') + ') was MISSED – logged & flagged to manager. New cycle due ' +
        fmt_(next, 'dd-MMM-yyyy (EEE)') + ' by ' + t.dueTime));
      stats.rolled++;
    });

    // 3) Sync completions, 4) manager alerts, 5) leadership escalations
    idx = logIndex_();
    const cn = lastRowByCol_(csh, 1);
    if (cn > 1) {
      const cv = csh.getRange(2, 1, cn - 1, 17).getValues();
      const toAlert = [], toEsc = [];
      cv.forEach((r, i) => {
        const row = i + 2; if (!inScope(r[1])) return;
        const lg = idx.cycles[String(r[0])];
        if (lg && lg.result !== 'MISSED' && !r[C.DONEAT - 1]) {
          r[C.DONEAT - 1] = lg.completedAt; r[C.OUTCOME - 1] = 'Completed';
          csh.getRange(row, C.DONEAT).setValue(lg.completedAt); csh.getRange(row, C.OUTCOME).setValue('Completed');
        }
        if (lg && lg.result === 'MISSED' && r[C.OUTCOME - 1] !== 'Missed') {
          r[C.OUTCOME - 1] = 'Missed'; csh.getRange(row, C.OUTCOME).setValue('Missed');
        }
        const out = r[C.OUTCOME - 1];
        if (out === 'Completed') return;
        if (!r[C.ALERTED - 1]) { toAlert.push({ row, r }); return; }
        if (r[C.ESCAT - 1]) return;
        const ack = r[C.ACK - 1] === true && !!r[C.ACKAT - 1];
        const h = (now.getTime() - new Date(r[C.ALERTED - 1]).getTime()) / 36e5;
        let reason = '';
        if (r[C.ACTION - 1] === 'Escalate to leadership now') reason = 'Manager requested leadership intervention';
        else if (!ack && h >= ackSla) reason = 'Manager did not acknowledge within ' + ackSla + ' h of the alert';
        else if (out !== 'Missed' && h >= resSla)
          reason = 'Task still not completed ' + resSla + ' h after the manager alert' + (ack ? ' (manager had acknowledged)' : '');
        if (reason) toEsc.push({ row, r, reason });
      });

      if (toAlert.length) {
        // Each item goes to the manager the employee reports to on the Team tab;
        // people without a manager there go to MANAGER_EMAIL from Config (one email per manager per run)
        TEAM_CACHE_ = null;
        const team = team_(), defMgr = String(cfg_().MANAGER_EMAIL || '').trim();
        const mgrOf = emp => {
          const p = findByName_(team, emp), m = p && p.mgr ? findByName_(team, p.mgr) : null;
          return m && m.active && m.email ? m.email : defMgr;
        };
        const byMgr = {};
        toAlert.forEach(x => { const k = mgrOf(x.r[C.EMP - 1]); (byMgr[k] = byMgr[k] || []).push(x); });
        Object.keys(byMgr).forEach(to => {
          const items = byMgr[to];
          sendMail_('MANAGER_ALERT', to, '⚠️ Pending recurring tasks – ' + items.length + ' item(s) not completed on time',
            managerHtml_(items, now, ackSla, resSla), items.map(x => x.r[0]));
          stats.mgrEmails++;
        });
        toAlert.forEach(x => { x.r[C.ALERTED - 1] = now; csh.getRange(x.row, C.ALERTED).setValue(now); });
        // Same-day reminder to each employee who has an email in Task_Master (one email per person per run;
        // it goes out together with the manager alert, so it is also sent only once per cycle)
        const byEmp = {};
        toAlert.forEach(x => {
          const t = tasks[String(x.r[C.TASKID - 1])];
          const p = t ? findByName_(team, t.emp) : null;
          const em = t ? (t.email || (p && p.active ? p.email : '')) : '';
          if (em && x.r[C.OUTCOME - 1] !== 'Missed') (byEmp[em] = byEmp[em] || []).push(x);
        });
        Object.keys(byEmp).forEach(em => {
          sendMail_('EMPLOYEE_REMINDER', em, 'Reminder – ' + byEmp[em].length + ' recurring task(s) overdue',
            employeeHtml_(byEmp[em], now), byEmp[em].map(x => x.r[0]));
          stats.empEmails++;
        });
      }
      if (toEsc.length) {
        sendMail_('LEADERSHIP_ESCALATION', String(cfg_().LEADERSHIP_EMAILS || '').trim(),
          '🚨 Escalation – ' + toEsc.length + ' recurring task(s) unresolved', leaderHtml_(toEsc, now),
          toEsc.map(x => x.r[0]));
        toEsc.forEach(x => {
          x.r[C.ESCAT - 1] = now; x.r[C.ESCREASON - 1] = x.reason;
          csh.getRange(x.row, C.ESCAT, 1, 2).setValues([[now, x.reason]]);
        });
        stats.leadEmails++;
      }
      csh.getRange(2, C.STATUS, cv.length, 1).setValues(cv.map(r => [consoleStatus_(r)]));
    }
    SpreadsheetApp.flush();
  } catch (e) {
    result = 'ERROR: ' + e.message; err = e;
  } finally {
    logRun_(opts.source, stats, t0, result);
    lock.releaseLock();
  }
  if (err) throw err;
  return stats;
}
function logRun_(source, s, t0, result) {
  // Run details go to the Apps Script execution log (Executions page), not to a sheet
  console.log(JSON.stringify({ source: source || '', rolled: s.rolled, newOverdue: s.newOverdue,
    mgrEmails: s.mgrEmails, leadEmails: s.leadEmails, ms: Date.now() - t0, result }));
}

/* ================================ EMAIL ================================ */
function sendMail_(type, to, subject, html, cycleIds) {
  const mode = String(cfg_().EMAIL_MODE || 'LIVE').toUpperCase();
  // The self-check never sends real emails – it only counts them
  if (mode === 'LIVE' && to && !isTestClock_()) MailApp.sendEmail({ to: to, subject: subject, htmlBody: html, name: 'Allo Task System' });
  EMAIL_TRAIL_.push({ type, to, cycles: cycleIds.join(', '), subject });
}
function table_(head, rows) {
  const th = 'style="background:#1f3864;color:#fff;padding:6px 10px;text-align:left;font-size:13px"';
  const td = 'style="border-bottom:1px solid #ddd;padding:6px 10px;font-size:13px"';
  return '<table style="border-collapse:collapse;font-family:Arial">' +
    '<tr>' + head.map(h => '<th ' + th + '>' + h + '</th>').join('') + '</tr>' +
    rows.map(r => '<tr>' + r.map(c => '<td ' + td + '>' + c + '</td>').join('') + '</tr>').join('') + '</table>';
}
function lateText_(dueAt, now) { const h = (now.getTime() - new Date(dueAt).getTime()) / 36e5; return h.toFixed(1) + ' h'; }
function managerHtml_(items, now, ackSla, resSla) {
  const url = ss_().getUrl() + '#gid=' + sh_(SH.CONSOLE).getSheetId();
  const rows = items.map(x => [x.r[C.EMP - 1], x.r[C.TASK - 1], fmt_(x.r[C.DUEAT - 1]), lateText_(x.r[C.DUEAT - 1], now),
    x.r[C.OUTCOME - 1] === 'Missed' ? '⛔ Daily cycle MISSED' : '🔴 Still pending']);
  return '<div style="font-family:Arial;font-size:14px">' +
    '<p>Hi ' + (cfg_().MANAGER_NAME || 'Manager') + ',</p>' +
    '<p>The following recurring task(s) were <b>not completed by their due time</b> (checked ' + fmt_(now) + '):</p>' +
    table_(['Employee', 'Task', 'Was due', 'Overdue by', 'State'], rows) +
    '<p><b>What you need to do – within ' + ackSla + ' hours:</b></p><ol>' +
    '<li>Follow up with the employee.</li>' +
    '<li>Open <a href="' + url + '">Manager_Console</a>, choose a <b>Manager Action</b> for each row and tick <b>Acknowledged</b>.</li>' +
    '<li>The employee closes the task by entering the Ticket ID / update and ticking Done on Task_Board – the console updates itself.</li></ol>' +
    '<p>⏱ If a row is not acknowledged within <b>' + ackSla + ' h</b>, or the task is still not completed <b>' + resSla +
    ' h</b> after this alert, it is escalated to leadership automatically.</p>' +
    '<p style="color:#888;font-size:12px">Automated message – Recurring Task System. You get only one alert per task cycle.</p></div>';
}
function employeeHtml_(items, now) {
  const url = ss_().getUrl() + '#gid=' + sh_(SH.BOARD).getSheetId();
  const rows = items.map(x => [x.r[C.TASK - 1], fmt_(x.r[C.DUEAT - 1]), lateText_(x.r[C.DUEAT - 1], now)]);
  return '<div style="font-family:Arial;font-size:14px">' +
    '<p>Hi ' + items[0].r[C.EMP - 1] + ',</p>' +
    '<p>These recurring task(s) were not marked done by their due time. Your manager has been informed.</p>' +
    table_(['Task', 'Was due', 'Overdue by'], rows) +
    '<p>Please complete the task, then enter the Ticket ID / update and tick Done on ' +
    '<a href="' + url + '">Task_Board</a> (or in the Task App).</p>' +
    '<p style="color:#888;font-size:12px">Automated message – Recurring Task System. You get only one reminder per task cycle.</p></div>';
}
function leaderHtml_(items, now) {
  const url = ss_().getUrl() + '#gid=' + sh_(SH.CONSOLE).getSheetId();
  const rows = items.map(x => [x.r[C.EMP - 1], x.r[C.TASK - 1], fmt_(x.r[C.DUEAT - 1]), fmt_(x.r[C.ALERTED - 1]),
    (x.r[C.ACK - 1] === true && x.r[C.ACKAT - 1]) ? 'Yes – ' + (x.r[C.ACTION - 1] || '') : '<b style="color:#c00">No</b>',
    x.reason]);
  return '<div style="font-family:Arial;font-size:14px"><p>Dear Leadership team,</p>' +
    '<p>The following recurring task issue(s) breached the escalation SLA (checked ' + fmt_(now) + '):</p>' +
    table_(['Employee', 'Task', 'Was due', 'Manager alerted', 'Manager acknowledged', 'Why escalated'], rows) +
    '<p>Live tracker: <a href="' + url + '">Manager_Console</a></p>' +
    '<p style="color:#888;font-size:12px">Automated escalation – sent once per task cycle.</p></div>';
}

/* ================================ TEAM, ROLES & PERMISSIONS ================================ */
// Team sheet: one row per person. Role decides WHOSE tasks a person sees:
//   Admin   – everyone's tasks
//   Manager – own tasks + tasks of every person whose "Reports to" is this manager
//   Doer    – own tasks only
// The permission checkboxes decide WHAT they may do with those tasks.
// Sign-in: the sheet owner is always Admin (no PIN). Everyone else signs in to the App with
// email / Emp ID + PIN, so employees never need access to the Google Sheet itself.
const TM = { ID: 1, NAME: 2, EMAIL: 3, ROLE: 4, MGR: 5, PIN: 6, ACTIVE: 7,
  P_VIEW: 8, P_CREATE: 9, P_COMPLETE: 10, P_EDIT: 11, P_ACK: 12, P_TEAM: 13, P_SETTINGS: 14, ADDED: 15 };
const TM_HEAD = ['Emp ID (auto)', '✍️ Name', '✍️ Email', '✍️ Role', '✍️ Reports to (Manager)', '✍️ PIN (4–6 digits)',
  '✅ Active', '👁 View tasks', '➕ Create tasks', '✔️ Mark done', '✏️ Edit / pause tasks', '☑️ Acknowledge alerts',
  '👥 Manage team', '⚙️ Settings', 'Added at'];
const ROLES = ['Admin', 'Manager', 'Doer'];
const PERMS = ['view', 'create', 'complete', 'edit', 'ack', 'team', 'settings'];
const PERM_LABELS = { view: 'View tasks', create: 'Create tasks', complete: 'Mark tasks done', edit: 'Edit / pause tasks',
  ack: 'Acknowledge alerts', team: 'Manage team', settings: 'Settings & self-check' };
const ROLE_DEFAULTS = {
  Admin:   { view: true, create: true, complete: true, edit: true, ack: true, team: true, settings: true },
  Manager: { view: true, create: true, complete: true, edit: true, ack: true, team: false, settings: false },
  Doer:    { view: true, create: false, complete: true, edit: false, ack: false, team: false, settings: false }
};
const SESSION_SEC = 6 * 3600;   // App sign-in lasts 6 hours (CacheService maximum)
let TEAM_CACHE_ = null;

function key_(s) { return String(s == null ? '' : s).trim().toLowerCase(); }
function normRole_(s) { const k = key_(s); return ROLES.filter(r => r.toLowerCase() === k)[0] || 'Doer'; }
function ownerEmail_() { try { return Session.getEffectiveUser().getEmail() || ''; } catch (e) { return ''; } }

function team_() {
  if (TEAM_CACHE_) return TEAM_CACHE_;
  const sh = sh_(SH.TEAM), out = [];
  if (sh) {
    const n = lastRowByCol_(sh, TM.NAME);
    if (n >= 2) sh.getRange(2, 1, n - 1, TM_HEAD.length).getValues().forEach((r, i) => {
      const name = String(r[TM.NAME - 1]).trim(); if (!name) return;
      const perms = {};
      PERMS.forEach((p, j) => { perms[p] = r[TM.P_VIEW - 1 + j] === true; });
      out.push({ row: i + 2, id: String(r[TM.ID - 1]).trim(), name, email: String(r[TM.EMAIL - 1]).trim(),
        role: normRole_(r[TM.ROLE - 1]), mgr: String(r[TM.MGR - 1]).trim(), pin: String(r[TM.PIN - 1]).trim(),
        active: r[TM.ACTIVE - 1] !== false && key_(r[TM.ACTIVE - 1]) !== 'no', perms });
    });
  }
  return (TEAM_CACHE_ = out);
}
function findByName_(team, name) { const k = key_(name); return team.filter(e => key_(e.name) === k)[0] || null; }

// Names (lower-case) of everyone whose tasks this person may see; null = everyone (Admin)
function scopeOf_(p, team) {
  if (p.role === 'Admin') return null;
  const s = new Set([key_(p.name)]);
  if (p.role === 'Manager') team.forEach(e => { if (key_(e.mgr) === key_(p.name)) s.add(key_(e.name)); });
  return s;
}
function userOf_(p, team, via) {
  return { id: p.id, name: p.name, email: p.email, role: p.role, mgr: p.mgr, via,
    perms: Object.assign({}, p.perms), scope: scopeOf_(p, team) };
}
function canSee_(u, emp) { return !u.scope || u.scope.has(key_(emp)); }

// Who is using the App right now? null = must sign in.
function me_(token) {
  const team = team_(), active = team.filter(e => e.active);
  const au = key_(actorEmail_()), owner = key_(ownerEmail_());
  // 1) The sheet owner (and anyone running the popup/sidebar inside the Sheet, who can see every tab anyway)
  if (au && owner && au === owner) {
    const p = active.filter(e => key_(e.email) === owner)[0];
    const all = {}; PERMS.forEach(k => { all[k] = true; });
    return { id: p ? p.id : 'OWNER', name: p ? p.name : 'Owner', email: au, role: 'Admin', mgr: '', via: 'owner',
      perms: all, scope: null };
  }
  // 2) Google sign-in email that matches a Team row (works on Google Workspace domains)
  if (au) { const p = active.filter(e => key_(e.email) === au)[0]; if (p) return userOf_(p, team, 'google'); }
  // 3) App sign-in with PIN
  if (token) {
    const id = CacheService.getScriptCache().get('tok_' + token);
    const p = id && active.filter(e => e.id === id)[0];
    if (p) return userOf_(p, team, 'pin');
  }
  return null;
}
function need_(token, perm) {
  const u = me_(token);
  if (!u) throw new Error('Please sign in again.');
  if (perm && !u.perms[perm]) throw new Error('You do not have permission to: ' + PERM_LABELS[perm] + '. Ask your admin.');
  return u;
}
function actorLabel_(u) { return u.email ? u.email + ' (via App)' : u.name + ' (' + u.id + ', via App)'; }

function uiLogin(login, pin) {
  const k = key_(login), p0 = String(pin || '').trim();
  if (!k || !p0) return { ok: false, msg: 'Enter your email (or Emp ID) and PIN.' };
  const cache = CacheService.getScriptCache(), fk = 'fail_' + k.slice(0, 200);
  const fails = Number(cache.get(fk) || 0);
  if (fails >= 5) return { ok: false, msg: 'Too many wrong tries. Please wait 15 minutes.' };
  TEAM_CACHE_ = null;
  const p = team_().filter(e => e.active && (key_(e.email) === k || key_(e.id) === k))[0];
  if (!p || !p.pin || p.pin !== p0) {
    cache.put(fk, String(fails + 1), 900);
    return { ok: false, msg: 'Wrong email / Emp ID or PIN.' };
  }
  cache.remove(fk);
  const token = Utilities.getUuid();
  cache.put('tok_' + token, p.id, SESSION_SEC);
  return { ok: true, token, msg: 'Welcome, ' + p.name + '!', state: getAppState(token) };
}
function uiLogout(token) {
  if (token) CacheService.getScriptCache().remove('tok_' + token);
  return { ok: true };
}

// Add or edit a person. Admin: anyone. A manager with "Manage team": only doers who report to them,
// and never more permissions than the manager has.
function uiSaveEmployee(token, e) {
  const u = need_(token, 'team');
  e = e || {};
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { ok: false, msg: 'System busy – please try again' };
  try {
    TEAM_CACHE_ = null;
    const team = team_(), sh = sh_(SH.TEAM);
    const isAdmin = u.role === 'Admin';
    const id = String(e.id || '').trim();
    const old = id ? team.filter(x => x.id === id)[0] : null;
    if (id && !old) return { ok: false, msg: 'Employee ' + id + ' not found.' };
    const name = String(e.name || '').trim(), email = String(e.email || '').trim();
    let role = normRole_(e.role), mgr = String(e.mgr || '').trim();
    const pin = String(e.pin || '').trim();
    if (!name) return { ok: false, msg: 'Name is required.' };
    if (email && !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) return { ok: false, msg: 'Email looks wrong.' };
    if (team.some(x => x !== old && key_(x.name) === key_(name))) return { ok: false, msg: 'Someone named "' + name + '" already exists.' };
    if (email && team.some(x => x !== old && key_(x.email) === key_(email))) return { ok: false, msg: 'That email is already used by another person.' };
    if (pin && !/^\d{4,6}$/.test(pin)) return { ok: false, msg: 'PIN must be 4–6 digits.' };
    if (!old && !pin) return { ok: false, msg: 'Give the new person a PIN (4–6 digits) so they can sign in.' };
    if (!isAdmin) {
      if (old && !(old.role === 'Doer' && key_(old.mgr) === key_(u.name))) return { ok: false, msg: 'You can only edit doers in your own team.' };
      role = 'Doer'; mgr = u.name;
    }
    if (mgr) {
      const m = findByName_(team, mgr);
      if (!m || !m.active || m.role === 'Doer') return { ok: false, msg: '"Reports to" must be an active Manager or Admin.' };
      if (old && m === old) return { ok: false, msg: 'A person cannot report to themselves.' };
      mgr = m.name;
    }
    if (old && old.role === 'Manager' && role === 'Doer' && team.some(x => key_(x.mgr) === key_(old.name) && x.active))
      return { ok: false, msg: old.name + ' still has doers reporting to them. Move those doers to another manager first.' };
    const perms = {};
    PERMS.forEach(p => {
      const want = e.perms && e.perms[p] !== undefined ? !!e.perms[p] : ROLE_DEFAULTS[role][p];
      perms[p] = isAdmin ? want : (want && !!u.perms[p] && p !== 'team' && p !== 'settings');
    });
    const active = e.active === undefined ? true : !!e.active;

    let row = old ? old.row : Math.max(lastRowByCol_(sh, TM.NAME), lastRowByCol_(sh, TM.ID), 1) + 1;
    let newId = id;
    if (!old) {
      let maxN = 0;
      team.forEach(x => { const m = x.id.match(/^E(\d+)$/); if (m) maxN = Math.max(maxN, Number(m[1])); });
      newId = 'E' + ('0' + (maxN + 1)).slice(-2);
    }
    sh.getRange(row, TM.ACTIVE, 1, 8).insertCheckboxes();
    sh.getRange(row, TM.PIN).setNumberFormat('@');
    sh.getRange(row, 1, 1, TM_HEAD.length).setValues([[newId, name, email, role, mgr, pin || (old ? old.pin : ''), active,
      perms.view, perms.create, perms.complete, perms.edit, perms.ack, perms.team, perms.settings,
      old ? sh.getRange(row, TM.ADDED).getValue() : new Date()]]);

    // A rename follows the person: their tasks and the doers who report to them
    if (old && key_(old.name) !== key_(name)) renamePerson_(old.name, name);
    TEAM_CACHE_ = null;
    refreshTeamValidation_();
    SpreadsheetApp.flush();
    return { ok: true, msg: (old ? 'Saved ' : 'Added ') + name + ' (' + newId + ', ' + role + (mgr ? ' → reports to ' + mgr : '') + ').',
      state: getAppState(token) };
  } finally { lock.releaseLock(); }
}
function renamePerson_(from, to) {
  const k = key_(from);
  const m = sh_(SH.MASTER), mn = lastRowByCol_(m, 2);
  if (mn >= 2) {
    const v = m.getRange(2, 3, mn - 1, 1).getValues();
    let hit = false;
    v.forEach(r => { if (key_(r[0]) === k) { r[0] = to; hit = true; } });
    if (hit) { m.getRange(2, 3, mn - 1, 1).setValues(v); TASKS_CACHE_ = null; refreshBoardFromMaster_(); }
  }
  const t = sh_(SH.TEAM), tn = lastRowByCol_(t, TM.NAME);
  if (tn >= 2) {
    const v = t.getRange(2, TM.MGR, tn - 1, 1).getValues();
    v.forEach(r => { if (key_(r[0]) === k) r[0] = to; });
    t.getRange(2, TM.MGR, tn - 1, 1).setValues(v);
  }
}

// Direct edits on the Team sheet: auto Emp ID, Active, Added at, and the role's default permissions
function onTeamEdit_(row0, nrows, col) {
  const sh = sh_(SH.TEAM);
  TEAM_CACHE_ = null;
  let maxN = 0;
  team_().forEach(x => { const m = x.id.match(/^E(\d+)$/); if (m) maxN = Math.max(maxN, Number(m[1])); });
  for (let row = Math.max(row0, 2); row < row0 + nrows; row++) {
    const rg = sh.getRange(row, 1, 1, TM_HEAD.length), r = rg.getValues()[0];
    if (!String(r[TM.NAME - 1]).trim()) continue;
    const fresh = !String(r[TM.ID - 1]).trim();
    if (fresh) { maxN++; r[TM.ID - 1] = 'E' + ('0' + maxN).slice(-2); }
    r[TM.ROLE - 1] = normRole_(r[TM.ROLE - 1]);
    if (fresh || col === TM.ROLE) {
      const d = ROLE_DEFAULTS[r[TM.ROLE - 1]];
      PERMS.forEach((p, j) => { r[TM.P_VIEW - 1 + j] = d[p]; });
    }
    if (fresh) r[TM.ACTIVE - 1] = true;
    if (!(r[TM.ADDED - 1] instanceof Date)) r[TM.ADDED - 1] = new Date();
    sh.getRange(row, TM.ACTIVE, 1, 8).insertCheckboxes();
    rg.setValues([r]);
  }
  TEAM_CACHE_ = null;
  refreshTeamValidation_();
}

// Dropdowns: Team "Reports to" = active managers/admins; Task_Master "Who will do it" = active team members
function refreshTeamValidation_() {
  const team = team_().filter(e => e.active);
  const sh = sh_(SH.TEAM), m = sh_(SH.MASTER);
  const mgrs = team.filter(e => e.role !== 'Doer').map(e => e.name);
  const rgM = sh.getRange(2, TM.MGR, 299, 1);
  if (mgrs.length) rgM.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(mgrs, true).setAllowInvalid(false).build());
  else rgM.clearDataValidations();
  if (m) {
    const rgW = m.getRange('C2:C200');
    if (team.length) rgW.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(team.map(e => e.name), true)
      .setAllowInvalid(true).setHelpText('Pick a person from the Team tab').build());
    else rgW.clearDataValidations();
  }
}

// Builds (or repairs) the Team tab. The first time, everyone already named on Task_Master is added as a Doer
// (no PIN yet – set one in the App's Team page or on this sheet before they sign in).
function setupTeam_() {
  const ss = ss_();
  let sh = ss.getSheetByName(SH.TEAM);
  const isNew = !sh;
  if (!sh) sh = ss.insertSheet(SH.TEAM);
  sh.getRange(1, 1, 1, TM_HEAD.length).setValues([TM_HEAD]);
  styleHead_(sh, TM_HEAD.length, '#5b2c6f');
  sh.getRange(2, TM.ROLE, 299, 1).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ROLES, true).build());
  sh.getRange(2, TM.PIN, 299, 1).setNumberFormat('@');
  sh.getRange(2, TM.ADDED, 299, 1).setNumberFormat('dd-mmm-yyyy hh:mm');
  sh.getRange(1, TM.ROLE).setNote('Admin = sees everyone\'s tasks\nManager = own tasks + their doers\' tasks\nDoer = own tasks only');
  sh.getRange(1, TM.MGR).setNote('For a Doer: pick the manager they report to. That manager then sees and handles their tasks.');
  sh.getRange(1, TM.PIN).setNote('Used to sign in to the App (with Email or Emp ID). Keep this sheet private: do not share it with employees.');
  sh.getRange(1, TM.P_VIEW, 1, 7).setBackground('#7d3c98');
  [75, 180, 210, 85, 190, 95, 65, 75, 80, 75, 90, 100, 85, 75, 130].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenColumns(2);
  sh.setTabColor('#8e44ad');
  const lr = Math.max(lastRowByCol_(sh, TM.NAME), 1);
  if (lr >= 2) sh.getRange(2, TM.ACTIVE, lr - 1, 8).insertCheckboxes();
  const fmt = (f, bg) => SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(f).setBackground(bg)
    .setRanges([sh.getRange('A2:O300')]).build();
  sh.setConditionalFormatRules([
    fmt('=AND($B2<>"",$G2=FALSE)', '#eeeeee'),
    fmt('=$D2="Admin"', '#f5eef8'), fmt('=$D2="Manager"', '#eaf2f8'), fmt('=$D2="Doer"', '#fdfefe')]);
  TEAM_CACHE_ = null;
  if (isNew && !team_().length) {
    const names = [];
    Object.keys(tasks_()).forEach(k => { const t = tasks_()[k]; if (!isTestId_(k) && t.emp && names.indexOf(t.emp) < 0) names.push(t.emp); });
    names.sort().forEach((n, i) => {
      const row = i + 2, d = ROLE_DEFAULTS.Doer;
      const em = (Object.keys(tasks_()).map(k => tasks_()[k]).filter(t => t.emp === n && t.email)[0] || {}).email || '';
      sh.getRange(row, TM.ACTIVE, 1, 8).insertCheckboxes();
      sh.getRange(row, 1, 1, TM_HEAD.length).setValues([['E' + ('0' + (i + 1)).slice(-2), n, em, 'Doer', '', '', true,
        d.view, d.create, d.complete, d.edit, d.ack, d.team, d.settings, new Date()]]);
    });
    TEAM_CACHE_ = null;
  }
  refreshTeamValidation_();
  return 'Team tab ready';
}
function setupTeam() { const m = setupTeam_(); try { ss_().toast(m, 'Team', 5); } catch (x) {} return m; }

/* ================================ UI API (JSON-safe, no Date objects) ================================ */
// Every UI call carries the App sign-in token. What comes back is cut down to what this person may see.
function getAppState(token) {
  CFG_CACHE_ = null; TASKS_CACHE_ = null; TEAM_CACHE_ = null;
  if (!sh_(SH.BOARD) || !sh_(SH.CONFIG) || !sh_(SH.MASTER)) setupSystem();
  if (!sh_(SH.TEAM)) setupTeam_();
  if (!sh_(SH.GUIDE)) { try { buildGuideSheet(); } catch (x) { console.log('Guide not built: ' + x.message); } }
  const u = me_(token);
  if (!u) return { needLogin: true };
  const P = u.perms, see = emp => P.view && canSee_(u, emp);
  const now = sysNow_(), today = dateOnly_(now), cfg = cfg_(), tasks = tasks_(), teamAll = team_();

  // Board tasks
  const bsh = sh_(SH.BOARD), bn = lastRowByCol_(bsh, 1);
  const bv = bn > 1 ? bsh.getRange(2, 1, bn - 1, 17).getValues() : [];
  const board = bv.filter(r => r[0] && r[1] && !isTestId_(r[1]) && see(r[3])).map(r => {
    const dueDate = dateOnly_(r[5]), dueTime = timeStr_(r[6]), dueAt = at_(dueDate, dueTime);
    const diffMs = now.getTime() - dueAt.getTime();
    const isOverdue = diffMs > 0;
    const isDueToday = !isOverdue && dkey_(dueDate) === dkey_(today);
    const daysAway = Math.round((dueDate.getTime() - today.getTime()) / 86400000);
    const statusKind = isOverdue ? 'overdue' : (isDueToday ? 'today' : 'open');
    const statusText = isOverdue
      ? ('Overdue by ' + (diffMs / 36e5).toFixed(1) + ' h')
      : (isDueToday ? ('Due today by ' + dueTime) : ('Due in ' + daysAway + ' day(s)'));
    const taskId = String(r[1]);
    return {
      cycleId: String(r[0]), taskId,
      task: String(r[2]), emp: String(r[3]), freq: String(r[4]),
      dueDateStr: fmt_(dueDate, 'dd-MMM-yyyy (EEE)'), dueIso: dkey_(dueDate), dueTime,
      dueMs: dueAt.getTime(), proofType: String(r[7] || 'Ticket ID'),
      statusKind, statusText,
      lastAt: r[12] instanceof Date ? fmt_(r[12], 'dd-MMM HH:mm') : '',
      lastBy: String(r[13] || ''), lastProof: String(r[14] || ''),
      cycleNo: Number(r[15]) || 1, msg: String(r[16] || ''),
      how: tasks[taskId] ? tasks[taskId].how : ''
    };
  }).sort((a, b) => a.dueMs - b.dueMs);

  // Manager Console
  const csh = sh_(SH.CONSOLE), cn = lastRowByCol_(csh, 1);
  const cv = cn > 1 ? csh.getRange(2, 1, cn - 1, 17).getValues() : [];
  const alerts = cv.filter(r => r[0] && !isTestId_(r[1]) && see(r[3])).map(r => {
    const st = consoleStatus_(r);
    const acked = r[C.ACK - 1] === true && !!r[C.ACKAT - 1];
    return {
      cycleId: String(r[0]), taskId: String(r[1]),
      task: String(r[2]), emp: String(r[3]),
      wasDue: fmt_(r[C.DUEAT - 1], 'dd-MMM HH:mm'),
      detectedAt: fmt_(r[C.DETECTED - 1], 'dd-MMM HH:mm'),
      alertedAt: fmt_(r[C.ALERTED - 1], 'dd-MMM HH:mm'),
      action: String(r[C.ACTION - 1] || ''), acked,
      ackAt: fmt_(r[C.ACKAT - 1], 'dd-MMM HH:mm'), ackBy: String(r[C.ACKBY - 1] || ''),
      remark: String(r[C.REMARK - 1] || ''),
      doneAt: fmt_(r[C.DONEAT - 1], 'dd-MMM HH:mm'),
      escAt: fmt_(r[C.ESCAT - 1], 'dd-MMM HH:mm'), escReason: String(r[C.ESCREASON - 1] || ''),
      status: st, outcome: String(r[C.OUTCOME - 1] || ''),
      needsAction: st.indexOf('awaiting') >= 0 || st.indexOf('scalated to leadership') >= 0 || st.indexOf('queued') >= 0
    };
  }).reverse();

  // Completion Log (recent 30) & Team Stats
  const lsh = sh_(SH.LOG), ln = lsh.getLastRow();
  const lv = (ln > 1 ? lsh.getRange(2, 1, ln - 1, 13).getValues() : []).filter(r => r[1] && !isTestId_(r[2]) && see(r[4]));
  const cutoff30 = now.getTime() - 30 * 86400000;
  const empStats = {};
  const ensureEmp = e => {
    if (!empStats[e]) empStats[e] = { emp: e, open: 0, dueToday: 0, overdue: 0, awaitAck: 0, escalated: 0, comp30: 0, missed: 0, onTime: 0, totalLogs: 0 };
    return empStats[e];
  };
  board.forEach(b => {
    const s = ensureEmp(b.emp);
    s.open++;
    if (b.statusKind === 'today') s.dueToday++;
    if (b.statusKind === 'overdue') s.overdue++;
  });
  alerts.forEach(a => {
    const s = ensureEmp(a.emp);
    if (a.status.indexOf('awaiting') >= 0 && a.status.indexOf('acknowledgement') >= 0) s.awaitAck++;
    if (a.status.indexOf('scalated to leadership') >= 0) s.escalated++;
  });
  lv.forEach(r => {
    const s = ensureEmp(String(r[4]));
    s.totalLogs++;
    const res = String(r[11]);
    if (res === 'MISSED') s.missed++;
    else {
      if (r[7] instanceof Date && r[7].getTime() >= cutoff30) s.comp30++;
      if (res === 'On time') s.onTime++;
    }
  });
  const team = Object.keys(empStats).sort().map(k => {
    const s = empStats[k];
    s.onTimePct = s.totalLogs ? Math.round((s.onTime / s.totalLogs) * 100) : null;
    return s;
  });

  const logs = lv.slice(-30).reverse().map(r => ({
    cycleId: String(r[1]), taskId: String(r[2]), task: String(r[3]), emp: String(r[4]),
    cycleNo: Number(r[5]) || 1, completedAt: r[7] instanceof Date ? fmt_(r[7], 'dd-MMM HH:mm') : '-',
    by: String(r[8] || ''), proofType: String(r[9] || ''), proof: String(r[10] || ''),
    result: String(r[11] || ''), nextDue: r[12] instanceof Date ? fmt_(r[12], 'dd-MMM-yyyy') : ''
  }));

  // Master tasks
  const master = Object.keys(tasks).filter(k => !isTestId_(k) && see(tasks[k].emp)).map(k => {
    const t = tasks[k];
    return { id: t.id, name: t.name, emp: t.emp, freq: t.freq,
      days: t.days, dueTime: t.dueTime, proof: t.proof, active: t.active };
  });

  // Last self-check result (kept in Script Properties, not in a sheet)
  let tests = { runAt: '', summary: '', rows: [] };
  if (P.settings) {
    try { tests = JSON.parse(PropertiesService.getScriptProperties().getProperty(TEST_PROP) || 'null') || tests; } catch (x) {}
  }

  // People this person may assign tasks to: Admin = anyone active; others = themselves + their doers
  const activeTeam = teamAll.filter(e => e.active);
  let assignable = activeTeam.filter(e => canSee_(u, e.name)).map(e => e.name);
  if (!teamAll.length) assignable = Object.keys(empStats);          // no Team yet: old free-text behaviour
  if (!P.create) assignable = [];
  else if (u.role === 'Doer') assignable = assignable.filter(n => key_(n) === key_(u.name));
  // Team page: Admin sees everyone; a manager with "Manage team" sees their own doers
  const people = !P.team ? [] : teamAll
    .filter(e => u.role === 'Admin' || (key_(e.mgr) === key_(u.name) && e.role === 'Doer'))
    .map(e => ({ id: e.id, name: e.name, email: e.email, role: e.role, mgr: e.mgr, active: e.active,
      hasPin: !!e.pin, pin: e.pin, perms: e.perms }));   // PIN shown only to people who may manage this person
  let appUrl = '';
  try { appUrl = ScriptApp.getService().getUrl() || ''; } catch (x) {}

  return {
    nowStr: fmt_(now, 'dd-MMM-yyyy HH:mm'),
    sheetUrl: P.settings ? ss_().getUrl() : '',
    me: { id: u.id, name: u.name, email: u.email, role: u.role, mgr: u.mgr, via: u.via, perms: P,
      scopeCount: u.scope ? u.scope.size : null },
    employees: assignable.sort(),
    people,
    appUrl,
    managers: activeTeam.filter(e => e.role !== 'Doer').map(e => e.name).sort(),
    roles: u.role === 'Admin' ? ROLES : ['Doer'],
    permList: PERMS.map(k => ({ key: k, label: PERM_LABELS[k] })),
    roleDefaults: ROLE_DEFAULTS,
    actions: ACTIONS,
    freqs: FREQS,
    board, alerts, team, logs, master, tests,
    config: !P.settings ? {} : {
      MANAGER_NAME: String(cfg.MANAGER_NAME || ''),
      MANAGER_EMAIL: String(cfg.MANAGER_EMAIL || ''),
      LEADERSHIP_EMAILS: String(cfg.LEADERSHIP_EMAILS || ''),
      WORKING_DAYS: String(cfg.WORKING_DAYS || 'Mon,Tue,Wed,Thu,Fri,Sat'),
      ALERT_GRACE_MIN: cfgNum_('ALERT_GRACE_MIN', 0),
      ACK_SLA_HOURS: cfgNum_('ACK_SLA_HOURS', 4),
      RESOLVE_SLA_HOURS: cfgNum_('RESOLVE_SLA_HOURS', 24),
      EMAIL_MODE: String(cfg.EMAIL_MODE || 'LIVE')
    }
  };
}

// `name` = the person selected in the App's employee filter. A Google sign-in email is used when
// available; otherwise the selected name; and only if neither exists, the assignee (marked as assumed).
function uiCompleteTask(token, cycleId, proof) {
  const u = need_(token, 'complete');
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { ok: false, msg: 'System busy – please try again' };
  try {
    const row = boardRowByCycle_(String(cycleId || ''));
    if (!row) return { ok: false, msg: 'Cycle ' + cycleId + ' is no longer open (already completed or rolled over)', state: getAppState(token) };
    const bsh = sh_(SH.BOARD);
    if (!canSee_(u, bsh.getRange(row, B.EMP).getValue())) return { ok: false, msg: 'This task is not in your team.' };
    bsh.getRange(row, B.INPUT).setValue(String(proof || '').trim());
    bsh.getRange(row, B.DONE).setValue(true);
    const res = completeCycle_(row, actorLabel_(u));
    return { ok: res.ok, msg: res.ok ? ('Completed! Next cycle due ' + fmt_(res.next, 'dd-MMM-yyyy') + ' (' + res.result + ')') : res.msg, state: getAppState(token) };
  } finally { lock.releaseLock(); }
}

function uiAcknowledge(token, cycleId, action, remark) {
  const u = need_(token, 'ack');
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { ok: false, msg: 'System busy – please try again' };
  try {
    const row = consoleRowOf_(String(cycleId || ''));
    if (!row) return { ok: false, msg: 'Alert row not found' };
    const csh = sh_(SH.CONSOLE);
    if (!canSee_(u, csh.getRange(row, C.EMP).getValue())) return { ok: false, msg: 'This alert is not for your team.' };
    csh.getRange(row, C.ACTION).setValue(String(action || '').trim());
    csh.getRange(row, C.REMARK).setValue(String(remark || '').trim());
    csh.getRange(row, C.ACK).setValue(true);
    const res = applyAck_(row, actorLabel_(u));
    SpreadsheetApp.flush();
    return { ok: res.ok, msg: res.ok ? 'Acknowledged and recorded.' : res.msg, state: getAppState(token) };
  } finally { lock.releaseLock(); }
}

function uiAddTask(token, p) {
  const u = need_(token, 'create');
  p = p || {};
  const name = String(p.name || '').trim();
  let emp = String(p.emp || '').trim();
  const freq = String(p.freq || '').trim();
  const dueTime = String(p.dueTime || '').trim();
  if (!name || !emp || !freq) return { ok: false, msg: 'Please fill Task name, Assigned To, and Frequency.' };
  if (!freqDays_(freq)) return { ok: false, msg: 'Frequency must be Daily or "Every N days".' };
  TEAM_CACHE_ = null;
  const team = team_();
  if (team.length) {
    const person = findByName_(team, emp);
    if (!person || !person.active) return { ok: false, msg: '"' + emp + '" is not an active person on the Team page.' };
    if (!canSee_(u, person.name) || (u.role === 'Doer' && key_(person.name) !== key_(u.name)))
      return { ok: false, msg: 'You can only give tasks to ' + (u.role === 'Doer' ? 'yourself.' : 'people in your team.') };
    emp = person.name;
  }
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { ok: false, msg: 'System busy – please try again' };
  try {
    const m = sh_(SH.MASTER);
    const row = Math.max(lastRowByCol_(m, 1), lastRowByCol_(m, 2), 1) + 1;
    m.getRange(row, 2).setValue(name);
    m.getRange(row, 3).setValue(emp);
    m.getRange(row, 5).setValue(freq);
    if (dueTime) m.getRange(row, 8).setValue(dueTime);
    onMasterEdit_(row, 1);
    return { ok: true, msg: 'Task added and synced to Task_Board!', state: getAppState(token) };
  } finally { lock.releaseLock(); }
}

function uiToggleTaskActive(token, taskId, activeVal) {
  const u = need_(token, 'edit');
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { ok: false, msg: 'System busy – please try again' };
  try {
    const m = sh_(SH.MASTER), n = lastRowByCol_(m, 1);
    for (let r = 2; r <= n; r++) {
      if (String(m.getRange(r, 1).getValue()).trim() === String(taskId)) {
        if (!canSee_(u, m.getRange(r, 3).getValue())) return { ok: false, msg: 'This task is not in your team.' };
        m.getRange(r, 12).setValue(activeVal === 'Yes' ? 'Yes' : 'No');
        TASKS_CACHE_ = null;
        syncBoard_();
        refreshBoardFromMaster_();
        SpreadsheetApp.flush();
        return { ok: true, msg: 'Task ' + taskId + ' set to ' + activeVal, state: getAppState(token) };
      }
    }
    return { ok: false, msg: 'Task not found' };
  } finally { lock.releaseLock(); }
}

function uiSaveConfig(token, u) {
  need_(token, 'settings');
  u = u || {};
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return { ok: false, msg: 'System busy – please try again' };
  try {
    const cfg = sh_(SH.CONFIG), n = cfg.getLastRow();
    const keys = cfg.getRange(2, 1, n - 1, 1).getValues().map(r => String(r[0]).trim());
    Object.keys(u).forEach(k => {
      const idx = keys.indexOf(k);
      if (idx >= 0) cfg.getRange(idx + 2, 2).setValue(u[k]);
    });
    CFG_CACHE_ = null;
    SpreadsheetApp.flush();
    return { ok: true, msg: 'Settings saved.', state: getAppState(token) };
  } finally { lock.releaseLock(); }
}

function uiRunMonitor(token) {
  need_(token, 'settings');
  const s = runMonitor_({ source: 'App UI (manual)' });
  return {
    ok: true,
    msg: 'Monitor finished — New overdue: ' + s.newOverdue + ', Manager emails: ' + s.mgrEmails + ', Employee reminders: ' + s.empEmails +
      ', Leadership emails: ' + s.leadEmails + ', Daily rolled: ' + s.rolled,
    state: getAppState(token)
  };
}

function uiRunTests(token) {
  need_(token, 'settings');
  const summary = runAllTests();
  return { ok: summary.indexOf('8/8') === 0, msg: 'Self-check finished: ' + summary + ' (temporary rows removed, no emails sent)', state: getAppState(token) };
}

/* ================================ CLEAN-UP (run once, safe to re-run) ================================ */
// Deletes the old extra tabs, every 🧪 test row (X1–X5) and the old test rows in Config.
function cleanUpSheet() {
  const ss = ss_();
  const before = ss.getSheets().map(s => s.getName());
  let owner = '';
  try { owner = Session.getEffectiveUser().getEmail(); } catch (e) { owner = ''; }
  if (sh_(SH.BOARD)) setBoardStatusFormula_();          // stop using the old SYS_NOW test clock
  if (sh_(SH.CONFIG)) setupConfig_(owner);              // keep the 8 real settings only
  if (sh_(SH.MASTER) && sh_(SH.BOARD) && sh_(SH.CONSOLE) && sh_(SH.LOG)) resetTestData_();
  const removed = OLD_TABS.filter(n => { const s = ss.getSheetByName(n); if (s) { ss.deleteSheet(s); return true; } return false; });
  SpreadsheetApp.flush();
  const msg = 'Removed tabs: ' + (removed.join(', ') || 'none') + ' | Test rows removed | Tabs now: ' +
    ss.getSheets().map(s => s.getName()).join(', ');
  console.log(msg + ' | Tabs before: ' + before.join(', '));
  try { ss.toast(msg, 'Clean-up finished', 10); } catch (x) {}
  return msg;
}
function setupConfig_(owner) {
  const cfg = sh_(SH.CONFIG);
  const old = {};
  if (cfg.getLastRow() >= 2) cfg.getRange(2, 1, cfg.getLastRow() - 1, 2).getValues()
    .forEach(r => { if (r[0]) old[String(r[0]).trim()] = r[1]; });
  const keep = (k, d) => (old[k] === undefined || old[k] === '') ? d : old[k];
  const cfgRows = [
    ['Setting', 'Value', 'Meaning'],
    ['MANAGER_NAME', keep('MANAGER_NAME', 'Priya Mehta (Ops Manager)'), 'Name used in alert emails'],
    ['MANAGER_EMAIL', keep('MANAGER_EMAIL', owner), 'Receives the same-day pending-task alert'],
    ['LEADERSHIP_EMAILS', keep('LEADERSHIP_EMAILS', owner), 'Comma-separated list – receives escalations'],
    ['WORKING_DAYS', keep('WORKING_DAYS', 'Mon,Tue,Wed,Thu,Fri,Sat'), 'Daily tasks are due only on these days'],
    ['ALERT_GRACE_MIN', keep('ALERT_GRACE_MIN', 0), 'Minutes after the due time before the manager is alerted'],
    ['ACK_SLA_HOURS', keep('ACK_SLA_HOURS', 4), 'Manager must acknowledge within X h of the alert, else escalate'],
    ['RESOLVE_SLA_HOURS', keep('RESOLVE_SLA_HOURS', 24), 'Task must be completed within X h of the alert, else escalate'],
    ['EMAIL_MODE', keep('EMAIL_MODE', 'LIVE'), 'LIVE = send emails | DRY_RUN = do not send (alert times are still recorded)']];
  cfg.getDataRange().clearDataValidations();
  cfg.clear();
  cfg.getRange(1, 1, cfgRows.length, 3).setValues(cfgRows);
  styleHead_(cfg, 3, '#404040');
  cfg.setColumnWidth(1, 190); cfg.setColumnWidth(2, 260); cfg.setColumnWidth(3, 470);
  cfg.getRange('B2:B9').setBackground('#fff8dc');
  cfg.getRange('B9').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['LIVE', 'DRY_RUN']).build());
  CFG_CACHE_ = null;

}
function setBoardStatusFormula_() {
  const b = sh_(SH.BOARD);
  b.getRange('I1').setFormula('={"Status";ARRAYFORMULA(IF(F2:F="","",IF(NOW()>F2:F+TIMEVALUE(G2:G),' +
    '"🔴 OVERDUE · "&TEXT(NOW()-(F2:F+TIMEVALUE(G2:G)),"[h]")&" h late",IF(INT(NOW())=F2:F,' +
    '"🟡 DUE TODAY by "&G2:G,"🟢 Open · due in "&(F2:F-INT(NOW()))&" day(s)"))))}');
  ss_().getNamedRanges().forEach(nr => { if (nr.getName() === 'SYS_NOW') nr.remove(); });
}

/* ================================ SETUP ================================ */
function setupSystem() {
  const ss = ss_();
  ss.setSpreadsheetTimeZone('Asia/Kolkata'); TZ_CACHE_ = null;
  ss.setRecalculationInterval(SpreadsheetApp.RecalculationInterval.MINUTE);
  let owner = '';
  try { owner = Session.getEffectiveUser().getEmail(); } catch (e) { owner = ''; }

  const order = [SH.BOARD, SH.CONSOLE, SH.MASTER, SH.LOG, SH.CONFIG];
  order.forEach(n => { if (!ss.getSheetByName(n)) ss.insertSheet(n); });
  order.forEach((n, i) => { ss.setActiveSheet(ss.getSheetByName(n)); ss.moveActiveSheet(i + 1); });

  // Remove old tabs, all test rows and old Config rows FIRST (works even if a later step fails)
  cleanUpSheet();

  // ---- Task_Master
  const m = sh_(SH.MASTER);
  m.getRange(1, 1, 1, M_HEAD.length).setValues([M_HEAD]); styleHead_(m, M_HEAD.length, '#7b3f00');
  m.getRange('H:H').setNumberFormat('@'); m.getRange('K:K').setNumberFormat('dd-mmm-yyyy');
  if (lastRowByCol_(m, 1) < 2) {
    const today = dateOnly_(new Date());
    m.getRange(2, 1, 5, 12).setValues([
      ['T01', 'Daily Operations Update – post in WhatsApp Ops group', 'Ravi Sharma (Employee A)', '', 'Daily', 1, 'Yes', '11:00', 'Daily Update',
        'Type today\'s update in STEP 1 → tap 📲 to post it in WhatsApp → tick STEP 2', today, 'Yes'],
      ['T02', 'Amazon Seller Central – stock & price sync', 'Sonu Patel (Employee B)', '', 'Every 7 days', 7, 'Yes', '18:00', 'Ticket ID',
        'Do the task on the portal → type the Ticket ID in STEP 1 → tick STEP 2', today, 'Yes'],
      ['T03', 'Flipkart returns & claims reconciliation', 'Amit Verma (Employee C)', '', 'Every 15 days', 15, 'Yes', '18:00', 'Ticket ID',
        'Do the task on the portal → type the Ticket ID in STEP 1 → tick STEP 2', addDays_(today, 3), 'Yes'],
      ['T04', 'Monthly payment settlement check (Amazon + Flipkart)', 'Neha Gupta (Employee D)', '', 'Every 30 days', 30, 'Yes', '18:00', 'Ticket ID',
        'Do the task on the portal → type the Ticket ID in STEP 1 → tick STEP 2', addDays_(today, 10), 'Yes'],
      ['T05', 'Myntra listing quality audit', 'Amit Verma (Employee C)', '', 'Every 7 days', 7, 'Yes', '18:00', 'Ticket ID',
        'Do the task on the portal → type the Ticket ID in STEP 1 → tick STEP 2', today, 'Yes']]);
  }
  m.getRange('A1:L1').setBackground('#9e9e9e');
  ['B1', 'C1', 'E1', 'H1'].forEach(a => m.getRange(a).setBackground('#b45f06'));
  m.getRange('J1').setBackground('#7b3f00');
  m.getRange('B1').setNote('ADD A NEW TASK: fill Task name, Who, How often (and Due time). Everything else fills itself and appears on Task_Board immediately.');
  m.getRange('E1').setNote('Daily, Every 7 days, Every 15 days, Every 30 days – or any "Every N days".');
  m.getRange('L1').setNote('Set to No to pause a task.');
  m.getRange('B2:C200').setBackground('#fff2cc'); m.getRange('E2:E200').setBackground('#fff2cc');
  m.getRange('H2:H200').setBackground('#fff2cc');
  m.getRange('A2:A200').setFontColor('#777777'); m.getRange('F2:G200').setFontColor('#777777');
  m.getRange('I2:I200').setFontColor('#777777'); m.getRange('K2:L200').setFontColor('#777777');
  m.getRange('E2:E200').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(FREQS, true).setAllowInvalid(true).build());
  m.getRange('G2:G200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No']).build());
  m.getRange('I2:I200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Ticket ID', 'Daily Update']).build());
  m.getRange('L2:L200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No', 'TEST']).build());
  [70, 220, 140, 150, 110, 80, 90, 90, 100, 380, 110, 70].forEach((w, i) => m.setColumnWidth(i + 1, w));
  TASKS_CACHE_ = null;

  // ---- Task_Board (clean, minimal visible columns)
  const b = sh_(SH.BOARD);
  b.getRange(1, 1, 1, B_HEAD.length).setValues([B_HEAD]); styleHead_(b, B_HEAD.length, '#1f3864');
  b.getRange('L1').setFormula('={"📲 WhatsApp";ARRAYFORMULA(IF(H2:H<>"Daily Update","",IF(J2:J="",' +
    '"⬅ type update in STEP 1",HYPERLINK("https://wa.me/?text="&ENCODEURL("Daily Ops Update – "&TEXT(F2:F,"dd-mmm-yyyy")&": "&J2:J),' +
    '"📲 Post to WhatsApp"))))}');
  b.getRange('J1:K1').setBackground('#b45f06');
  b.getRange('F:F').setNumberFormat('dd-mmm-yyyy (ddd)'); b.getRange('G:G').setNumberFormat('@');
  b.getRange('M:M').setNumberFormat('dd-mmm-yyyy hh:mm'); b.getRange('J:J').setNumberFormat('@');
  b.getRange('J2:K200').setBackground('#fff2cc');
  b.setFrozenColumns(4);
  [125, 60, 210, 130, 105, 130, 65, 105, 185, 280, 85, 175, 135, 160, 160, 60, 380].forEach((w, i) => b.setColumnWidth(i + 1, w));
  b.getRange('A2:Q200').setVerticalAlignment('middle').setWrap(true);
  b.getRange('C2:C200').setFontWeight('bold');
  b.getRange('K1').setNote('Tick AFTER entering the Ticket ID or daily update in STEP 1.');
  b.getRange('J1').setNote('Portal task: Ticket ID. Daily task: type your update text.');
  b.showColumns(1, 17);
  // Hide internal / redundant columns so Task_Board fits comfortably on screen
  b.hideColumns(B.CYCLE); b.hideColumns(B.TASKID); b.hideColumns(B.LASTBY); b.hideColumns(B.LASTPROOF); b.hideColumns(B.CYCLENO);
  const cf = (a1s, formula, bg, fc) => {
    const r = SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(formula).setBackground(bg);
    if (fc) r.setFontColor(fc);
    return r.setRanges(a1s.map(a => b.getRange(a))).build();
  };
  b.setConditionalFormatRules([
    cf(['A2:I200', 'L2:Q200'], '=REGEXMATCH($I2,"OVERDUE")', '#f4cccc'),
    cf(['A2:I200', 'L2:Q200'], '=REGEXMATCH($I2,"DUE TODAY")', '#fff2cc'),
    cf(['A2:I200', 'L2:Q200'], '=REGEXMATCH($I2,"Open")', '#e6f4ea')
  ]);
  syncBoard_();

  // ---- Manager_Console
  const c = sh_(SH.CONSOLE);
  c.getRange(1, 1, 1, C_HEAD.length).setValues([C_HEAD]); styleHead_(c, C_HEAD.length, '#7f0000');
  c.getRange('H1:I1').setBackground('#b45f06'); c.getRange('L1').setBackground('#b45f06');
  c.getRange('H2:H500').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ACTIONS, true).build());
  c.getRange('H2:I500').setBackground('#fff2cc'); c.getRange('L2:L500').setBackground('#fff2cc');
  ['E', 'F', 'G', 'J', 'M', 'N'].forEach(col => c.getRange(col + ':' + col).setNumberFormat('dd-mmm hh:mm'));
  c.setFrozenColumns(4);
  c.showColumns(1, 17); c.hideColumns(C.CYCLE); c.hideColumns(C.TASKID); c.hideColumns(C.DETECTED); c.hideColumns(C.OUTCOME);
  const ccf = (formula, bg) => SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(formula)
    .setBackground(bg).setRanges([c.getRange('A2:G500'), c.getRange('J2:K500'), c.getRange('M2:Q500')]).build();
  c.setConditionalFormatRules([
    ccf('=REGEXMATCH($P2,"scalated to leadership")', '#f4cccc'),
    ccf('=REGEXMATCH($P2,"awaiting")', '#fce5cd'),
    ccf('=REGEXMATCH($P2,"Resolved|closed")', '#d9ead3')
  ]);
  [125, 60, 190, 120, 105, 105, 105, 200, 95, 95, 150, 200, 105, 105, 250, 280, 90].forEach((w, i) => c.setColumnWidth(i + 1, w));

  // ---- Logs
  const lg = sh_(SH.LOG); lg.getRange(1, 1, 1, LOG_HEAD.length).setValues([LOG_HEAD]); styleHead_(lg, LOG_HEAD.length, '#274e13');
  ['A', 'G', 'H'].forEach(col => lg.getRange(col + ':' + col).setNumberFormat('dd-mmm-yyyy hh:mm'));
  lg.getRange('M:M').setNumberFormat('dd-mmm-yyyy'); lg.getRange('K:K').setNumberFormat('@');
  [130, 125, 60, 190, 110, 60, 130, 130, 190, 95, 300, 110, 100].forEach((w, i) => lg.setColumnWidth(i + 1, w));

  protectSystemCols_();
  installTriggers_();
  try { createFilterViews_(); } catch (x) {}

  [[SH.BOARD, '#34a853'], [SH.CONSOLE, '#4285f4'], [SH.MASTER, '#ff9900'], [SH.LOG, '#999999'], [SH.CONFIG, '#999999']]
    .forEach(x => sh_(x[0]).setTabColor(x[1]));

  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  setupTeam_();
  buildGuideSheet();
  ss.setActiveSheet(sh_(SH.BOARD));
  return 'Setup complete – guide + 5 tabs, test rows removed';
}

/* ================================ HOW_IT_WORKS (guide tab) ================================ */
// A plain-language guide as the first tab: which sheet is for whom, and worked examples of
// adding a task, completing a portal task, completing the daily task and the manager's part.
function buildGuideSheet() {
  const ss = ss_();
  const sh = ss.getSheetByName(SH.GUIDE) || ss.insertSheet(SH.GUIDE, 0);
  sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).breakApart();
  sh.clear(); sh.clearFormats();
  const H = 'H', S = 'S', R = '';   // row kinds: title/section heading, sub-heading (column titles), normal
  const rows = [
    [H, 'HOW THIS SHEET WORKS – Recurring Task Tracker', '', '', ''],
    [R, 'Recurring tasks (Daily, every 7 / 15 / 30 days) are listed on Task_Board. Each employee enters the Ticket ID or update and ticks Done – that is all. The system creates the next cycle, alerts the manager when something is late and escalates to leadership if it stays unresolved.', '', '', ''],
    [R, 'The same can be done from the Task App: menu ⚙️ Task System → Open Task App (or the Web App link).', '', '', ''],
    [R, '', '', '', ''],
    [H, '1. The tabs', '', '', ''],
    [S, 'Tab', 'Who uses it', 'What you do there', ''],
    [R, 'Task_Board', 'Employees', 'See your pending tasks. Enter Ticket ID / update in the yellow column, tick Done.', ''],
    [R, 'Manager_Console', 'Manager', 'One row per late task. Choose an action, add a remark, tick Acknowledged.', ''],
    [R, 'Task_Master', 'Owner', 'Add, change or pause recurring tasks (yellow columns only).', ''],
    [R, 'Completion_Log', 'Everyone (read only)', 'History: who completed what, when, with which Ticket ID / update, on time or late.', ''],
    [R, 'Config', 'Owner', 'Manager / leadership emails, alert timings, working days, email on/off.', ''],
    [R, 'Test_Results', 'Reviewers', 'Result of the last self-check of Tests 1–8 (scenario, expected, actual, PASS/FAIL).', ''],
    [R, 'Tip: Task_Board → Data → Filter views → "👤 <your name> – My Pending Tasks" shows only your tasks.', '', '', ''],
    [R, '', '', '', ''],
    [H, '2. Example – add a new recurring task (Owner, on Task_Master)', '', '', ''],
    [S, 'Step', 'What you do', 'Example', 'What the system does'],
    [R, '1', 'Go to the first empty row of Task_Master and fill the 4 yellow cells.', 'Task name: Weekly GST report · Who: Neha Gupta (Employee D) · How often: Every 7 days · Due time: 17:00', 'Fills the rest itself: Task ID (e.g. T06), cycle days = 7, proof type = Ticket ID, first due date = today, Active = Yes.'],
    [R, '2', 'Nothing else – go back to Task_Board.', '', 'A new row for the task appears on Task_Board with Cycle 1 and its due date.'],
    [R, '–', 'To pause a task later', 'Set "Active" to No', 'The task disappears from Task_Board until set back to Yes.'],
    [R, '', '', '', ''],
    [H, '3. Example – complete a portal task (Employee, on Task_Board)', '', '', ''],
    [S, 'Step', 'What you do', 'Example', 'What the system does'],
    [R, '1', 'Do the work on the portal and note the ticket number.', 'Sonu Patel finishes "Amazon Seller Central – stock & price sync" and gets ticket AMZ-CASE-18562934.', ''],
    [R, '2', 'On your row, type the Ticket ID in the yellow column "STEP 1".', 'AMZ-CASE-18562934', 'Checks it: 3–40 letters/numbers, not used before.'],
    [R, '3', 'Tick "STEP 2: Done".', '☑', 'Writes a Completion_Log row (who, when, ticket, On time / Late by x h), closes this cycle and puts the NEXT cycle on the same row: due date + 7 days, cycle # + 1, input cleared. A message in the last column confirms it.'],
    [R, '✗', 'If something is wrong', 'Done ticked with no ticket, or a ticket used before', 'Done is un-ticked and the reason is shown in the "System message" column. Nothing is recorded.'],
    [R, '', '', '', ''],
    [H, '4. Example – complete the daily WhatsApp update (Employee A)', '', '', ''],
    [S, 'Step', 'What you do', 'Example', 'What the system does'],
    [R, '1', 'Type today\'s update in STEP 1 (at least 15 characters).', '42 orders dispatched, 3 returns processed, no stock-outs.', 'Shows a "📲 Post to WhatsApp" link in the WhatsApp column.'],
    [R, '2', 'Click the link, choose the Ops group, press Send.', 'WhatsApp opens with the same text already typed', 'You do not type the update twice.'],
    [R, '3', 'Tick Done.', '☑', 'Saves the update text as proof in Completion_Log and opens the next working day\'s cycle.'],
    [R, '–', 'If nothing is done by the end of the day', '', 'The day is closed as MISSED in Completion_Log, the manager is alerted, and the next day\'s cycle opens.'],
    [R, '', '', '', ''],
    [H, '5. Example – manager alert and acknowledgement (Manager)', '', '', ''],
    [S, 'When', 'What happens', 'What the manager does', ''],
    [R, 'Within 30 min after the due time', 'ONE email to the manager listing every late task (and a reminder to the employee if their email is filled in on Task_Master). A row appears on Manager_Console.', 'Follow up with the employee.', ''],
    [R, 'Within 4 h of the email', 'Waits for the acknowledgement.', 'On Manager_Console choose a Manager Action (e.g. Followed up with employee), add a remark, tick Acknowledged. Ack time and name are recorded.', ''],
    [R, 'When the employee finishes', 'The same Manager_Console row shows "Task Completed At" and status Resolved.', 'Nothing.', ''],
    [R, '', '', '', ''],
    [H, '6. Escalation to leadership (automatic)', '', '', ''],
    [S, 'Rule', 'Default (change on Config)', '', ''],
    [R, 'Manager did not acknowledge', '4 h after the manager email (ACK_SLA_HOURS)', '', ''],
    [R, 'Task still not completed (even if acknowledged)', '24 h after the manager email (RESOLVE_SLA_HOURS)', '', ''],
    [R, 'Manager chose "Escalate to leadership now"', 'At the next check (within 30 min)', '', ''],
    [R, 'No repeated emails', 'Each late task is emailed to the manager once and to leadership at most once. Running the check again changes nothing.', '', ''],
    [R, '', '', '', ''],
    [H, '7. Checking that it all works', '', '', ''],
    [R, 'Menu ⚙️ Task System → Run self-check (Tests 1–8). It uses temporary test rows and a simulated clock, sends no real email, deletes the test rows afterwards and writes the result to Test_Results.', '', '', '']
  ];
  const vals = rows.map(r => r.slice(1));
  sh.getRange(1, 1, vals.length, 4).setNumberFormat('@').setHorizontalAlignment('left');
  sh.getRange(1, 1, vals.length, 4).setValues(vals);
  sh.getRange(1, 1, vals.length, 4).setWrap(true).setVerticalAlignment('top').setFontFamily('Arial').setFontSize(10);
  rows.forEach((r, i) => {
    const rg = sh.getRange(i + 1, 1, 1, 4);
    if (r[0] === H) {
      rg.merge().setFontWeight('bold').setFontSize(i === 0 ? 14 : 12).setBackground('#1f3864').setFontColor('#ffffff');
      sh.setRowHeight(i + 1, i === 0 ? 34 : 26);
    } else if (r[0] === S) {
      rg.setFontWeight('bold').setBackground('#d9e2f3');
    } else if (r[1] && !r[2] && !r[3] && !r[4]) {
      rg.merge();   // one long sentence across the row
    }
  });
  [190, 300, 330, 380].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setHiddenGridlines(true);
  sh.setFrozenRows(1);
  sh.setTabColor('#1f3864');
  ss.setActiveSheet(sh); ss.moveActiveSheet(1);
  return 'Guide written';
}
function styleHead_(sh, n, color) {
  sh.getRange(1, 1, 1, n).setFontWeight('bold').setFontColor('#ffffff').setBackground(color)
    .setWrap(true).setVerticalAlignment('middle');
  sh.setFrozenRows(1); sh.setRowHeight(1, 44);
}
function protectSystemCols_() {
  const ss = ss_();
  ss.getProtections(SpreadsheetApp.ProtectionType.RANGE).forEach(p => { if (String(p.getDescription()).indexOf('SYS:') === 0) p.remove(); });
  const prot = (sh, a1, d) => sh.getRange(a1).protect().setDescription('SYS: ' + d).setWarningOnly(true);
  const b = sh_(SH.BOARD), c = sh_(SH.CONSOLE);
  prot(b, 'A1:I', 'System columns – employees only edit column J (proof) and K (Done)');
  prot(b, 'L1:Q', 'System columns');
  prot(c, 'A1:G', 'System columns – manager edits Action / Acknowledged / Remark only');
  prot(c, 'J1:K', 'System columns'); prot(c, 'M1:Q', 'System columns');
  prot(sh_(SH.LOG), 'A1:Z', 'History – written by the system only');
}
function installTriggers_() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['runMonitor', 'handleEdit'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('runMonitor').timeBased().everyMinutes(30).create();
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(ss_()).onEdit().create();
}
function createFilterViews_() {
  const ss = ss_(), sid = sh_(SH.BOARD).getSheetId();
  const hdr = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  const base = 'https://sheets.googleapis.com/v4/spreadsheets/' + ss.getId();
  const meta = JSON.parse(UrlFetchApp.fetch(base + '?fields=sheets(properties(sheetId),filterViews(filterViewId,title))',
    { headers: hdr }).getContentText());
  const reqs = [];
  (meta.sheets || []).forEach(s => (s.filterViews || []).forEach(f => {
    if (String(f.title).indexOf('👤') === 0) reqs.push({ deleteFilterView: { filterId: f.filterViewId } });
  }));
  const tasks = tasks_(), emps = [];
  Object.keys(tasks).forEach(k => { const t = tasks[k]; if (t.active === 'Yes' && emps.indexOf(t.emp) < 0) emps.push(t.emp); });
  emps.sort();
  emps.forEach(n => reqs.push({ addFilterView: { filter: {
    title: '👤 ' + n + ' – My Pending Tasks',
    range: { sheetId: sid, startRowIndex: 0, startColumnIndex: 0, endColumnIndex: 17 },
    filterSpecs: [{ columnIndex: 3, filterCriteria: { condition: { type: 'TEXT_EQ', values: [{ userEnteredValue: n }] } } }]
  } } }));
  if (!reqs.length) return {};
  const res = JSON.parse(UrlFetchApp.fetch(base + ':batchUpdate', { method: 'post', contentType: 'application/json',
    headers: hdr, payload: JSON.stringify({ requests: reqs }) }).getContentText());
  const out = {};
  (res.replies || []).forEach(r => { if (r.addFilterView) {
    const f = r.addFilterView.filter; out[f.title.replace('👤 ', '').replace(' – My Pending Tasks', '')] = f.filterViewId; } });
  return out;
}
/* ================================ MENU ================================ */
function onOpen() {
  try {
    SpreadsheetApp.getUi().createMenu('⚙️ Task System')
      .addItem('🚀 Open Task App (Popup UI)', 'openAppDialog')
      .addItem('📌 Open Task App (Sidebar)', 'openSidebar')
      .addSeparator()
      .addItem('Run monitor check now', 'runMonitorManual')
      .addItem('Run self-check (Tests 1–8)', 'runAllTests')
      .addItem('🧹 Clean up sheet (remove test data & old tabs)', 'cleanUpSheet')
      .addItem('📖 Rebuild How_It_Works guide', 'buildGuideSheet')
      .addItem('👥 Set up / repair Team tab', 'setupTeam')
      .addSeparator()
      .addItem('Setup / repair system', 'setupSystem')
      .addToUi();
  } catch (e) {}
}
// Deletes every temporary self-check row (Task IDs X1–X5) from all sheets
function resetTestData_() {
  [[SH.MASTER, 1], [SH.BOARD, 2], [SH.CONSOLE, 2], [SH.LOG, 3]].forEach(x => {
    const sh = sh_(x[0]), last = lastRowByCol_(sh, x[1]); if (last < 2) return;
    const v = sh.getRange(2, x[1], last - 1, 1).getValues();
    for (let i = v.length - 1; i >= 0; i--) if (/^X\d/.test(String(v[i][0]))) sh.deleteRow(i + 2);
  });
  TASKS_CACHE_ = null;
}

/* ================================ TEST RUNNER (Tests 1–8) ================================ */
// Rewrites the Test_Results tab with the last self-check run (one row per test, newest run only)
function writeTestResults_(out, summary) {
  const ss = ss_();
  const sh = ss.getSheetByName(SH.TESTS) || ss.insertSheet(SH.TESTS);
  sh.clear();
  sh.getRange(1, 1, 1, TEST_HEAD.length).setValues([TEST_HEAD]);
  styleHead_(sh, TEST_HEAD.length, '#38761d');
  if (out.length) sh.getRange(2, 1, out.length, TEST_HEAD.length).setValues(out);
  const foot = out.length + 3;
  sh.getRange(foot, 1, 3, 2).setValues([
    ['Summary', summary],
    ['How it runs', 'Menu ⚙️ Task System → Run self-check, or App → History → Run Self-Check. Temporary task rows (X1–X5) and a simulated clock are used; no real emails are sent; the rows are deleted afterwards.'],
    ['Design notes', 'SLA reasoning and the daily-task method are explained in DESIGN.md (GitHub).']]);
  sh.getRange(foot, 1, 3, 1).setFontWeight('bold');
  sh.getRange('A:A').setNumberFormat('dd-mmm-yyyy hh:mm');
  [130, 230, 380, 380, 480, 80].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.getRange(2, 1, Math.max(out.length, 1) + 4, TEST_HEAD.length).setWrap(true).setVerticalAlignment('top');
  const res = sh.getRange(2, 6, Math.max(out.length, 1), 1);
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenTextContains('PASS').setBackground('#d9ead3').setRanges([res]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenTextContains('FAIL').setBackground('#f4cccc').setRanges([res]).build()]);
  sh.setTabColor('#38761d');
}
function runAllTests() {
  const out = [];
  const T = (n, what, exp, act, pass) => out.push([new Date(), n, what, exp, act, pass ? '✅ PASS' : '❌ FAIL']);
  const ids = ['X1', 'X2', 'X3', 'X4', 'X5'];
  EMAIL_TRAIL_ = [];
  try {
    resetTestData_(); CFG_CACHE_ = null;
    const D = dateOnly_(new Date()), D1 = addDays_(D, 1);
    const mm = sh_(SH.MASTER);
    const defs = [
      ['X1', '🧪 Portal Task – 7-day (Tests 1, 2, 8)', 'Test – Employee B', 'Every 7 days', 7, 'No', '18:00', 'Ticket ID'],
      ['X2', '🧪 Daily Ops Update (Test 3)', 'Test – Employee A', 'Daily', 1, 'Yes', '11:00', 'Daily Update'],
      ['X3', '🧪 Portal Task – 15-day, manager acts (Tests 4, 5)', 'Test – Employee C', 'Every 15 days', 15, 'No', '10:00', 'Ticket ID'],
      ['X4', '🧪 Portal Task – 30-day, manager ignores alert (Test 6a)', 'Test – Employee D', 'Every 30 days', 30, 'No', '10:00', 'Ticket ID'],
      ['X5', '🧪 Portal Task – 7-day, acknowledged but not done (Test 6b)', 'Test – Employee B', 'Every 7 days', 7, 'No', '10:00', 'Ticket ID']];
    let mrow = lastRowByCol_(mm, 1) + 1;
    defs.forEach(d => {
      mm.getRange(mrow, 8).setNumberFormat('@');
      mm.getRange(mrow, 1, 1, 12).setValues([[d[0], d[1], d[2], '', d[3], d[4], d[5], d[6], d[7], 'Automated test case',
        d[4] === 1 ? nextWorkingOnOrAfter_(D) : D, 'TEST']]);
      mrow++;
    });
    TASKS_CACHE_ = null;
    NOW_OVERRIDE_ = at_(D, '08:00');
    syncBoard_(ids);
    const bsh = sh_(SH.BOARD), csh = sh_(SH.CONSOLE);
    const bGet = id => bsh.getRange(boardRowOf_(id), 1, 1, 17).getValues()[0];
    const setIn = (id, v) => {
      const r = boardRowOf_(id);
      bsh.getRange(r, B.INPUT).setValue(v); bsh.getRange(r, B.DONE).setValue(true); SpreadsheetApp.flush();
      return completeCycle_(r, null);
    };
    const logRows = () => { const s = sh_(SH.LOG), n = s.getLastRow(); return n < 2 ? [] : s.getRange(2, 1, n - 1, 13).getValues(); };
    // Emails are counted in memory (EMAIL_TRAIL_) – the self-check never sends real emails
    const emailRows = () => EMAIL_TRAIL_.map(e => ['', '', e.type, e.to, e.cycles, e.subject, '']);
    const cGet = cyc => { const r = consoleRowOf_(cyc); return r ? csh.getRange(r, 1, 1, 17).getValues()[0] : null; };
    const rj = x => x.ok ? 'ACCEPTED' : 'rejected ("' + x.msg + '")';

    /* ---------- TEST 2: single-point completion ---------- */
    NOW_OVERRIDE_ = at_(D, '09:00');
    const x1c1 = String(bGet('X1')[0]);
    const a = setIn('X1', ''), b = setIn('X1', 'TKT 77'), c = setIn('X1', 'TKT-1001');
    const l1 = logRows().filter(r => r[1] === x1c1);
    T('Test 2 – Single-point completion',
      'Employee B works only on Task_Board row X1: (a) ticks Done with no Ticket ID, (b) enters invalid "TKT 77" + Done, (c) enters "TKT-1001" + Done.',
      '(a) and (b) rejected, Done un-ticked, reason shown in col Q. (c) accepted: Completion_Log row written by the system with who / when / ticket. Employee touched no other sheet.',
      '(a) ' + rj(a) + ' | (b) ' + rj(b) + ' | (c) ' + rj(c) + ' | Completion_Log rows for ' + x1c1 + ': ' + l1.length +
      (l1[0] ? ' → ticket ' + l1[0][10] + ', by "' + l1[0][8] + '", at ' + fmt_(l1[0][7]) + ', ' + l1[0][11] : ''),
      !a.ok && !b.ok && c.ok && l1.length === 1 && String(l1[0][10]) === 'TKT-1001');

    /* ---------- TEST 1: recurring cycle ---------- */
    let r = bGet('X1');
    const ok1 = dkey_(r[5]) === dkey_(addDays_(D, 7)) && Number(r[15]) === 2 && r[9] === '' && r[10] === false && String(r[0]) !== x1c1;
    const s1 = 'after cycle 1 → cycle ID ' + r[0] + ', due ' + fmt_(r[5], 'dd-MMM-yyyy') + ', cycle #' + r[15] + ', ticket cell empty: ' + (r[9] === '');
    NOW_OVERRIDE_ = at_(addDays_(D, 7), '12:00');
    const d2 = setIn('X1', 'TKT-1002'); r = bGet('X1');
    const ok1b = d2.ok && dkey_(r[5]) === dkey_(addDays_(D, 14)) && Number(r[15]) === 3;
    T('Test 1 – Recurring cycle (7-day)',
      'Closed cycle 1 of X1 (due ' + fmt_(D, 'dd-MMM') + ') with TKT-1001; then on ' + fmt_(addDays_(D, 7), 'dd-MMM') + ' closed cycle 2 with TKT-1002.',
      'Each completion closes the cycle and the system itself creates the next cycle: due +7 days, cycle # +1, input cleared. Still one row per task.',
      s1 + ' | after cycle 2 → due ' + fmt_(r[5], 'dd-MMM-yyyy') + ', cycle #' + r[15] + ' | Task_Board rows for X1: ' + countBoard_('X1'),
      ok1 && ok1b && countBoard_('X1') === 1);

    /* ---------- TEST 3: daily task ---------- */
    const dDue = dateOnly_(bGet('X2')[5]);
    NOW_OVERRIDE_ = at_(dDue, '09:30');
    const t3a = setIn('X2', 'done');
    const upd = 'Daily ops update: 42 orders dispatched, 3 returns processed, no stock-outs.';
    const rr = boardRowOf_('X2');
    bsh.getRange(rr, B.INPUT).setValue(upd); SpreadsheetApp.flush();
    const wa = bsh.getRange(rr, B.WA).getDisplayValue();
    bsh.getRange(rr, B.DONE).setValue(true);
    const t3b = completeCycle_(rr, null);
    const lgd = logRows().filter(x => x[2] === 'X2' && x[11] !== 'MISSED');
    const x2 = bGet('X2'), nextD = dateOnly_(x2[5]), expNext = nextWorkingOnOrAfter_(addDays_(dDue, 1));
    const missedCycle = String(x2[0]), dayAfter = addDays_(nextD, 1);
    NOW_OVERRIDE_ = at_(dayAfter, '09:00');
    runMonitor_({ only: ['X2'], source: 'TEST 3 – daily missed' });
    const lm = logRows().filter(x => x[1] === missedCycle);
    const x2b = bGet('X2'), cm = cGet(missedCycle);
    T('Test 3 – Daily task (no Ticket ID)',
      'Employee A: (a) typed "done" + Done; (b) typed the real update in col J (WhatsApp link appears) + Done at 09:30; (c) next working day did nothing → monitor ran next morning.',
      '(a) rejected (too short). (b) link shown, update text stored as proof, "On time", next cycle = next working day. (c) missed day auto-closed as MISSED, manager alerted, new cycle opened.',
      '(a) ' + rj(t3a) + ' | (b) col L shows "' + wa + '", ' + rj(t3b) + ', log result "' + (lgd[0] ? lgd[0][11] : '-') + '", proof "' +
      (lgd[0] ? String(lgd[0][10]).slice(0, 30) + '…' : '-') + '", next due ' + fmt_(nextD, 'dd-MMM (EEE)') +
      ' | (c) Completion_Log: ' + (lm[0] ? lm[0][11] : 'none') + ', console: ' + (cm ? cm[C.STATUS - 1] + ', alert ' + fmt_(cm[C.ALERTED - 1]) : 'none') +
      ', new cycle due ' + fmt_(x2b[5], 'dd-MMM (EEE)'),
      !t3a.ok && wa.indexOf('WhatsApp') >= 0 && t3b.ok && lgd.length === 1 && dkey_(nextD) === dkey_(expNext) &&
      lm.length === 1 && lm[0][11] === 'MISSED' && cm && cm[C.ALERTED - 1] instanceof Date &&
      dkey_(x2b[5]) === dkey_(nextWorkingOnOrAfter_(dayAfter)));

    /* ---------- TEST 4: same-day manager alert ---------- */
    const cyc = {}; ['X3', 'X4', 'X5'].forEach(id => cyc[id] = String(bGet(id)[0]));
    NOW_OVERRIDE_ = at_(D, '09:59');
    const e0 = emailRows().length;
    runMonitor_({ only: ['X3', 'X4', 'X5'], source: 'TEST 4 – before due' });
    const before = emailRows().length - e0;
    NOW_OVERRIDE_ = at_(D, '10:30');
    runMonitor_({ only: ['X3', 'X4', 'X5'], source: 'TEST 4 – after due' });
    const em4 = emailRows().slice(e0);
    const al = ['X3', 'X4', 'X5'].map(id => cGet(cyc[id]));
    const sameDay = al.every(x => x && x[C.ALERTED - 1] instanceof Date && dkey_(x[C.ALERTED - 1]) === dkey_(D));
    T('Test 4 – Same-day manager alert',
      'X3, X4, X5 due ' + fmt_(D, 'dd-MMM') + ' 10:00, nobody completed them. Monitor ran at 09:59 (before due) and 10:30 (after due).',
      '09:59 → no email. 10:30 → one Manager_Console row per task + ONE consolidated email to MANAGER_EMAIL the same day listing all three.',
      '09:59 emails: ' + before + ' | 10:30 emails: ' + em4.length + ' → ' + em4.map(x => x[2] + ' to ' + x[3] + ' [' + x[4] + ']').join('; ') +
      ' | alert stamped same day for all 3: ' + sameDay,
      before === 0 && em4.length === 1 && em4[0][2] === 'MANAGER_ALERT' && sameDay);

    /* ---------- TEST 5: manager acknowledgement ---------- */
    NOW_OVERRIDE_ = at_(D, '11:00');
    const cr3 = consoleRowOf_(cyc.X3), cr5 = consoleRowOf_(cyc.X5);
    csh.getRange(cr3, C.ACK).setValue(true); const k0 = applyAck_(cr3, 'Ops Manager (test)');
    csh.getRange(cr3, C.ACTION).setValue('Followed up with employee');
    csh.getRange(cr3, C.REMARK).setValue('Called Employee C – will close by 1 pm');
    csh.getRange(cr3, C.ACK).setValue(true); const k1 = applyAck_(cr3, 'Ops Manager (test)');
    csh.getRange(cr5, C.ACTION).setValue('Followed up with employee');
    csh.getRange(cr5, C.ACK).setValue(true); applyAck_(cr5, 'Ops Manager (test)');
    const st3a = csh.getRange(cr3, C.STATUS).getValue();
    NOW_OVERRIDE_ = at_(D, '13:00'); const c3 = setIn('X3', 'TKT-3001');
    NOW_OVERRIDE_ = at_(D, '13:30'); runMonitor_({ only: ['X3', 'X4', 'X5'], source: 'TEST 5' });
    const r3 = cGet(cyc.X3);
    T('Test 5 – Manager acknowledgement & follow-through',
      'Manager ticked Acknowledged on X3 without an action; then chose "Followed up with employee" + remark and ticked again (11:00). Employee C completed X3 with TKT-3001 at 13:00.',
      'Ack without action rejected. Ack with action stamps Ack At / Ack By → "Acknowledged – awaiting completion". After completion the same row shows Task Completed At and "Resolved"; no escalation.',
      'no-action ack: ' + rj(k0) + ' | ack: ' + rj(k1) + ' → "' + st3a + '", ack at ' + fmt_(r3[C.ACKAT - 1]) + ' by ' + r3[C.ACKBY - 1] +
      ' | completion: ' + rj(c3) + ' | console now: completed at ' + fmt_(r3[C.DONEAT - 1]) + ', "' + r3[C.STATUS - 1] + '", escalated: ' + (r3[C.ESCAT - 1] ? 'yes' : 'no'),
      !k0.ok && k1.ok && String(st3a).indexOf('Acknowledged') >= 0 && c3.ok && r3[C.DONEAT - 1] instanceof Date &&
      String(r3[C.STATUS - 1]).indexOf('Resolved') >= 0 && !r3[C.ESCAT - 1]);

    /* ---------- TEST 6 + 7: escalation & timing ---------- */
    const lead = () => emailRows().filter(x => x[2] === 'LEADERSHIP_ESCALATION').length;
    const L0 = lead();
    NOW_OVERRIDE_ = at_(D, '14:00');
    runMonitor_({ only: ['X3', 'X4', 'X5'], source: 'TEST 7 – 3.5 h' });
    const x4a = cGet(cyc.X4), L1 = lead();
    NOW_OVERRIDE_ = at_(D, '14:45');
    runMonitor_({ only: ['X3', 'X4', 'X5'], source: 'TEST 6a – 4.25 h' });
    const x4b = cGet(cyc.X4), L2 = lead();
    NOW_OVERRIDE_ = at_(D1, '10:00');
    runMonitor_({ only: ['X3', 'X4', 'X5'], source: 'TEST 7 – 23.5 h' });
    const x5a = cGet(cyc.X5), L3 = lead();
    NOW_OVERRIDE_ = at_(D1, '10:45');
    runMonitor_({ only: ['X3', 'X4', 'X5'], source: 'TEST 6b – 24.25 h' });
    const x5b = cGet(cyc.X5), x3z = cGet(cyc.X3), L4 = lead();
    T('Test 6 – Leadership escalation',
      'X4: manager never acknowledged. X5: manager acknowledged but employee never completed. Monitor ran at alert + 4.25 h and alert + 24.25 h.',
      'X4 escalated at +4 h (reason: no acknowledgement). X5 escalated at +24 h (reason: not completed although acknowledged). X3 (completed) never escalated. One leadership email each time.',
      'X4: escalated ' + fmt_(x4b[C.ESCAT - 1]) + ' – "' + x4b[C.ESCREASON - 1] + '" | X5: escalated ' + fmt_(x5b[C.ESCAT - 1]) + ' – "' + x5b[C.ESCREASON - 1] +
      '" | X3 escalated: ' + (x3z[C.ESCAT - 1] ? 'yes' : 'no') + ' | leadership emails: +' + (L2 - L1) + ' then +' + (L4 - L3),
      !!x4b[C.ESCAT - 1] && String(x4b[C.ESCREASON - 1]).indexOf('acknowledge') >= 0 && !!x5b[C.ESCAT - 1] &&
      String(x5b[C.ESCREASON - 1]).indexOf('not completed') >= 0 && !x3z[C.ESCAT - 1] && L2 - L1 === 1 && L4 - L3 === 1);
    T('Test 7 – Escalation timing (SLA)',
      'Same scenario checked just BEFORE each SLA limit: alert + 3.5 h (ack SLA = ' + cfgNum_('ACK_SLA_HOURS', 4) + ' h) and alert + 23.5 h (resolve SLA = ' + cfgNum_('RESOLVE_SLA_HOURS', 24) + ' h).',
      'Nothing escalates before its SLA: X4 not escalated at 3.5 h; X5 not escalated at 23.5 h; zero leadership emails in those runs.',
      'at 3.5 h: X4 escalated = ' + (x4a[C.ESCAT - 1] ? 'yes' : 'no') + ', leadership emails +' + (L1 - L0) +
      ' | at 23.5 h: X5 escalated = ' + (x5a[C.ESCAT - 1] ? 'yes' : 'no') + ', leadership emails +' + (L3 - L2),
      !x4a[C.ESCAT - 1] && L1 === L0 && !x5a[C.ESCAT - 1] && L3 === L2);

    /* ---------- TEST 8: no duplicates ---------- */
    const snap = () => JSON.stringify({ consoleRows: lastRowByCol_(csh, 1), emails: emailRows().length, logRows: logRows().length,
      boardRowsPerTask: ids.map(countBoard_).join('/') });
    const s0 = snap();
    for (let i = 0; i < 3; i++) runMonitor_({ only: ids, source: 'TEST 8 – re-run ' + (i + 1) });
    const sA = snap();
    const reuse = setIn('X1', 'TKT-1001');
    const x1Logs0 = logRows().filter(x => x[2] === 'X1').length;
    const rowX1 = boardRowOf_('X1');
    bsh.getRange(rowX1, B.INPUT).setValue('TKT-1003'); bsh.getRange(rowX1, B.DONE).setValue(true); SpreadsheetApp.flush();
    const dbl1 = completeCycle_(rowX1, null), dbl2 = completeCycle_(rowX1, null);
    const x1Logs1 = logRows().filter(x => x[2] === 'X1').length;
    T('Test 8 – No duplicate cycles, entries or emails',
      'Ran the monitor 3 more times at the same moment; re-used Ticket TKT-1001; fired the completion twice for one tick (double trigger).',
      'Counts identical after the re-runs (no new console rows, emails, log rows; 1 board row per task). Re-used ticket rejected. Double trigger → only 1 log row.',
      'before ' + s0 + ' | after 3 re-runs ' + sA + ' | re-used ticket: ' + rj(reuse) + ' | double trigger: 1st ' + rj(dbl1) + ', 2nd ' + rj(dbl2) +
      ', X1 log rows ' + x1Logs0 + ' → ' + x1Logs1,
      s0 === sA && !reuse.ok && dbl1.ok && !dbl2.ok && x1Logs1 === x1Logs0 + 1);
  } catch (e) {
    T('ERROR', 'Test runner stopped', '-', e.message + ' ' + (e.stack || ''), false);
  } finally {
    NOW_OVERRIDE_ = null;
    EMAIL_TRAIL_ = [];
    // Remove every temporary row so the sheets keep only real data
    try { resetTestData_(); } catch (x) { T('CLEANUP', 'Removing temporary rows', '-', x.message, false); }
    SpreadsheetApp.flush();
  }
  const pass = out.filter(x => x[5].indexOf('PASS') >= 0).length;
  const summary = pass + '/' + out.length + ' passed';
  // Keep only the pass/fail summary (Script Properties – no sheet needed). Shown in App UI → History.
  const cut = (s, n) => { s = String(s); return s.length > n ? s.slice(0, n) + '…' : s; };
  PropertiesService.getScriptProperties().setProperty(TEST_PROP, JSON.stringify({
    runAt: fmt_(new Date()), summary,
    rows: out.map(x => ({ name: x[1], expected: cut(x[3], 300), actual: cut(x[4], 400), result: x[5] }))
  }));
  // Visible evidence for reviewers: the full result of the last run in the Test_Results tab
  try { writeTestResults_(out, summary); } catch (x) { console.log('Test_Results not written: ' + x.message); }
  try { SpreadsheetApp.getActiveSpreadsheet().toast('Self-check: ' + summary + ' – temporary rows removed', 'Tests finished', 10); } catch (x) {}
  return summary;
}
