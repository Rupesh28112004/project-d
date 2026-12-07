/*****************************************************************************************
 * ALLO INNOWARE – Recurring Task Tracking, Pending Reports & Escalation Automation
 * ---------------------------------------------------------------------------------------
 * One script builds and runs the whole system:
 *   setupSystem()   – builds all sheets, formulas, validation, triggers, employee views (safe to re-run)
 *   handleEdit(e)   – installable onEdit: employee "Done" tick / manager "Acknowledged" tick
 *   runMonitor()    – every 30 min: overdue detection, daily rollover, manager alert, leadership escalation
 *   runAllTests()   – runs Test 1–8 on isolated 🧪 test tasks with simulated time → Test_Results sheet
 *****************************************************************************************/

const SS_ID = '1idZYdV8ZhTXgH2XupbF1gMb7IBwV6EswLZI7d-fVLdg';

const SH = {
  START: 'Start Here', BOARD: 'Task_Board', DASH: 'Manager_Dashboard', CONSOLE: 'Manager_Console',
  MASTER: 'Task_Master', LOG: 'Completion_Log', EMAIL: 'Email_Log', RUN: 'Run_Log',
  TEST: 'Test_Results', CONFIG: 'Config'
};

// Task_Board columns (1-based) – ONE row per task = its current open cycle
const B = { CYCLE: 1, TASKID: 2, TASK: 3, EMP: 4, FREQ: 5, DUE: 6, DUETIME: 7, PROOF: 8, STATUS: 9,
  INPUT: 10, DONE: 11, WA: 12, LASTAT: 13, LASTBY: 14, LASTPROOF: 15, CYCLENO: 16, MSG: 17 };
const B_HEAD = ['Cycle ID', 'Task ID', 'Task', 'Assigned To', 'Frequency', 'Due Date', 'Due By',
  'Proof Required', 'Status (auto)', '✍️ ENTER HERE: Ticket ID / Daily Update', '✅ Mark Done',
  'WhatsApp (daily task)', 'Last Completed At', 'Last Completed By', 'Last Proof', 'Cycle #', 'System Message'];

// Task_Master columns
const M_HEAD = ['Task ID', 'Task Name', 'Assigned To', 'Employee Email', 'Frequency', 'Cycle Days',
  'Working Days Only', 'Due By (HH:mm)', 'Proof Type', 'How to Complete', 'First Due Date', 'Active'];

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
const EMAIL_HEAD = ['Sent At (real time)', 'Effective "Now"', 'Type', 'To', 'Cycle IDs', 'Subject', 'Mode'];
const RUN_HEAD = ['Run At (real time)', 'Effective "Now"', 'Source', 'Daily Cycles Rolled', 'New Overdue Items',
  'Manager Emails', 'Leadership Emails', 'Duration (ms)', 'Result'];
const TEST_HEAD = ['Run At', 'Test', 'What was done', 'Expected', 'Actual (from the system)', 'Result'];

let CFG_CACHE_ = null, TASKS_CACHE_ = null, SS_CACHE_ = null, TZ_CACHE_ = null;
let NOW_OVERRIDE_ = null;   // used only by the test runner (simulated clock)

/* ================================ BASIC HELPERS ================================ */
function ss_() { return SS_CACHE_ || (SS_CACHE_ = SpreadsheetApp.openById(SS_ID)); }
function sh_(n) { return ss_().getSheetByName(n); }
function TZ_() { return TZ_CACHE_ || (TZ_CACHE_ = ss_().getSpreadsheetTimeZone()); }
function cfg_() {
  if (CFG_CACHE_) return CFG_CACHE_;
  const sh = sh_(SH.CONFIG), o = {};
  const n = sh.getLastRow();
  if (n >= 2) sh.getRange(2, 1, n - 1, 2).getValues().forEach(r => { if (r[0]) o[String(r[0]).trim()] = r[1]; });
  return (CFG_CACHE_ = o);
}
function cfgNum_(k, d) { const v = cfg_()[k]; const n = Number(v); return (v === '' || v == null || isNaN(n)) ? d : n; }
function sysNow_() {
  if (NOW_OVERRIDE_) return new Date(NOW_OVERRIDE_.getTime());
  const o = cfg_().TEST_NOW_OVERRIDE;
  return (o instanceof Date) ? o : new Date();
}
function isTestClock_() { return !!NOW_OVERRIDE_ || (cfg_().TEST_NOW_OVERRIDE instanceof Date); }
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
      days: Number(r[5]) || 1, workOnly: String(r[6]).toLowerCase().indexOf('y') === 0, dueTime: timeStr_(r[7]),
      proof: String(r[8]).trim() || 'Ticket ID', how: String(r[9]),
      firstDue: (r[10] instanceof Date) ? r[10] : null, active: String(r[11]).trim() };
  });
  return (TASKS_CACHE_ = o);
}
function isDaily_(t) { return t.days === 1; }

/* ================================ CYCLE LOGIC ================================ */
// Next due date is anchored to the schedule (previous due + N days), never typed by the employee.
function nextDue_(task, due, now) {
  const today = dateOnly_(now); due = dateOnly_(due);
  if (isDaily_(task)) {
    const base = due > today ? due : today;
    const n = addDays_(base, 1);
    return task.workOnly ? nextWorkingOnOrAfter_(n) : n;
  }
  let n = addDays_(due, task.days);
  while (n < today) n = addDays_(n, task.days);     // skip periods that are already fully in the past
  return n;
}
function newBoardRow_(t, due, cycleNo, lastAt, lastBy, lastProof, msg) {
  return [t.id + '-' + fmt_(due, 'yyyyMMdd'), t.id, t.name, t.emp, t.freq, due, t.dueTime, t.proof,
    null, '', false, null, lastAt || '', lastBy || '', lastProof || '', cycleNo, msg || ''];
}
// writes a board row but never touches the two ARRAYFORMULA columns (Status, WhatsApp)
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
function countBoard_(id) {
  const sh = sh_(SH.BOARD), n = lastRowByCol_(sh, 2); if (n < 2) return 0;
  return sh.getRange(2, 2, n - 1, 1).getValues().filter(r => String(r[0]) === id).length;
}
// Adds the first cycle for every active task that is not yet on the board (idempotent: keyed by Task ID)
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
    if (isDaily_(t)) { if (due < today) due = today; if (t.workOnly) due = nextWorkingOnOrAfter_(due); }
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
    if (proof.length < 15) return 'Type the update you shared in the WhatsApp group (min 15 characters) before ticking Done';
    return null;
  }
  if (!proof) return 'Enter the portal Ticket ID before ticking Done';
  if (!/^[A-Za-z0-9][A-Za-z0-9\-_\/#.]{2,39}$/.test(proof))
    return 'Ticket ID "' + proof + '" looks invalid (3–40 letters/numbers, no spaces)';
  const used = idx.tickets[proof.toUpperCase()];
  if (used) return 'Ticket ID ' + proof + ' was already used for cycle ' + used + ' – enter the new ticket';
  return null;
}
/** Closes the current cycle of a Task_Board row and opens the next one. Used by the sheet edit AND the tests. */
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
  const by = who || (task.emp + ' (via Task_Board)');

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
/** Manager ticks "Acknowledged": a Manager Action must be chosen first. Stamps who/when. */
function applyAck_(row, who) {
  const sh = sh_(SH.CONSOLE);
  const r = sh.getRange(row, 1, 1, 17).getValues()[0];
  if (r[C.ACK - 1] !== true) {                       // un-ticked → clear
    sh.getRange(row, C.ACKAT, 1, 2).setValues([['', '']]);
    refreshConsoleRow_(row); return { ok: false, msg: 'unticked' };
  }
  if (!String(r[C.ACTION - 1]).trim()) {
    sh.getRange(row, C.ACK).setValue(false);
    sh.getRange(row, C.STATUS).setValue('❌ Choose a Manager Action first, then tick Acknowledged');
    return { ok: false, msg: 'Manager Action missing' };
  }
  if (!r[C.ACKAT - 1]) sh.getRange(row, C.ACKAT, 1, 2).setValues([[sysNow_(), who || cfg_().MANAGER_NAME || 'Manager']]);
  refreshConsoleRow_(row);
  return { ok: true };
}

/* ================================ EDIT TRIGGER ================================ */
function handleEdit(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet(), name = sh.getName();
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
    ' | Leadership emails: ' + s.leadEmails + ' | Daily cycles rolled: ' + s.rolled, 'Monitor run finished', 8); } catch (x) {}
}

function runMonitor_(opts) {
  opts = opts || {};
  const t0 = Date.now();
  const only = opts.only ? new Set(opts.only) : null;
  const inScope = id => !only || only.has(String(id));
  const stats = { rolled: 0, newOverdue: 0, mgrEmails: 0, leadEmails: 0 };
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) { logRun_(opts.source, stats, t0, 'SKIPPED – another run in progress'); return stats; }
  let result = 'OK', err = null;
  try {
    CFG_CACHE_ = null; TASKS_CACHE_ = null;
    const now = sysNow_(), tasks = tasks_();
    const grace = cfgNum_('ALERT_GRACE_MIN', 0), ackSla = cfgNum_('ACK_SLA_HOURS', 4), resSla = cfgNum_('RESOLVE_SLA_HOURS', 24);
    if (!only) syncBoard_();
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
        if (r[C.ESCAT - 1]) return;                                   // max ONE leadership email per cycle
        const ack = r[C.ACK - 1] === true && !!r[C.ACKAT - 1];
        const h = (now.getTime() - new Date(r[C.ALERTED - 1]).getTime()) / 36e5;
        let reason = '';
        if (r[C.ACTION - 1] === 'Escalate to leadership now') reason = 'Manager requested leadership intervention';
        else if (!ack && h >= ackSla) reason = 'Manager did not acknowledge within ' + ackSla + ' h of the alert';
        else if (out !== 'Missed' && h >= resSla)
          reason = 'Task still not completed ' + resSla + ' h after the manager alert' + (ack ? ' (manager had acknowledged)' : '');
        if (reason) toEsc.push({ row, r, reason });
      });

      if (toAlert.length) {        // ONE consolidated email per run; stamped only after a successful send
        sendMail_('MANAGER_ALERT', String(cfg_().MANAGER_EMAIL || '').trim(),
          '⚠️ Pending recurring tasks – ' + toAlert.length + ' item(s) not completed on time',
          managerHtml_(toAlert, now, ackSla, resSla), toAlert.map(x => x.r[0]));
        toAlert.forEach(x => { x.r[C.ALERTED - 1] = now; csh.getRange(x.row, C.ALERTED).setValue(now); });
        stats.mgrEmails++;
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
      // 6) status column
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
  sh_(SH.RUN).appendRow([new Date(), sysNow_(), source || '', s.rolled, s.newOverdue, s.mgrEmails, s.leadEmails,
    Date.now() - t0, result]);
}

/* ================================ EMAIL ================================ */
function sendMail_(type, to, subject, html, cycleIds) {
  if (isTestClock_()) subject = '[TEST] ' + subject;
  const mode = String(cfg_().EMAIL_MODE || 'LIVE').toUpperCase();
  if (mode === 'LIVE' && to) MailApp.sendEmail({ to: to, subject: subject, htmlBody: html, name: 'Allo Task System' });
  sh_(SH.EMAIL).appendRow([new Date(), sysNow_(), type, to, cycleIds.join(', '), subject, mode]);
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

/* ================================ SETUP ================================ */
function setupSystem() {
  const ss = ss_();
  ss.setSpreadsheetTimeZone('Asia/Kolkata'); TZ_CACHE_ = null;
  ss.setRecalculationInterval(SpreadsheetApp.RecalculationInterval.MINUTE);
  const owner = Session.getEffectiveUser().getEmail();

  const order = [SH.START, SH.BOARD, SH.DASH, SH.CONSOLE, SH.MASTER, SH.LOG, SH.EMAIL, SH.RUN, SH.TEST, SH.CONFIG];
  order.forEach(n => { if (!ss.getSheetByName(n)) ss.insertSheet(n); });
  order.forEach((n, i) => { ss.setActiveSheet(ss.getSheetByName(n)); ss.moveActiveSheet(i + 1); });

  // ---- Config
  const cfg = sh_(SH.CONFIG);
  if (cfg.getLastRow() < 2) {
    cfg.getRange(1, 1, 11, 3).setValues([
      ['Setting', 'Value', 'Meaning'],
      ['MANAGER_NAME', 'Ops Manager', 'Name used in alert emails'],
      ['MANAGER_EMAIL', owner, 'Receives the same-day pending-task alert'],
      ['LEADERSHIP_EMAILS', owner, 'Comma-separated list – receives escalations'],
      ['WORKING_DAYS', 'Mon,Tue,Wed,Thu,Fri,Sat', 'Daily tasks are due only on these days'],
      ['ALERT_GRACE_MIN', 0, 'Minutes after the due time before the manager is alerted'],
      ['ACK_SLA_HOURS', 4, 'Manager must acknowledge within X h of the alert, else escalate'],
      ['RESOLVE_SLA_HOURS', 24, 'Task must be completed within X h of the alert, else escalate'],
      ['EMAIL_MODE', 'LIVE', 'LIVE = send emails | DRY_RUN = only write Email_Log'],
      ['TEST_NOW_OVERRIDE', '', 'Keep blank in production. A date-time here simulates "now" for demos'],
      ['EFFECTIVE_NOW', '=IF(B10="",NOW(),B10)', 'The "now" used by the Status formulas (named range SYS_NOW)']]);
  }
  styleHead_(cfg, 3, '#404040');
  cfg.getRange('B10:B11').setNumberFormat('dd-mmm-yyyy hh:mm');
  cfg.setColumnWidth(1, 190); cfg.setColumnWidth(2, 260); cfg.setColumnWidth(3, 470);
  cfg.getRange('B2:B10').setBackground('#fff8dc');
  ss.getNamedRanges().forEach(nr => { if (nr.getName() === 'SYS_NOW') nr.remove(); });
  ss.setNamedRange('SYS_NOW', cfg.getRange('B11'));
  cfg.getRange('B9').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['LIVE', 'DRY_RUN']).build());
  CFG_CACHE_ = null;

  // ---- Task_Master
  const m = sh_(SH.MASTER);
  m.getRange(1, 1, 1, M_HEAD.length).setValues([M_HEAD]); styleHead_(m, M_HEAD.length, '#7b3f00');
  m.getRange('H:H').setNumberFormat('@'); m.getRange('K:K').setNumberFormat('dd-mmm-yyyy');
  if (lastRowByCol_(m, 1) < 2) {
    const today = dateOnly_(new Date());
    m.getRange(2, 1, 4, 12).setValues([
      ['T01', 'Daily Operations Update', 'Employee A', '', 'Daily', 1, 'Yes', '11:00', 'Daily Update',
        'Type today\'s ops update in col J → click "📲 Post to WhatsApp" (col L) → tick ✅ Done', today, 'Yes'],
      ['T02', 'Portal Task A', 'Employee B', '', 'Every 7 days', 7, 'No', '18:00', 'Ticket ID',
        'Do the task on the portal → type the Ticket ID in col J → tick ✅ Done', today, 'Yes'],
      ['T03', 'Portal Task B', 'Employee C', '', 'Every 15 days', 15, 'No', '18:00', 'Ticket ID',
        'Do the task on the portal → type the Ticket ID in col J → tick ✅ Done', addDays_(today, 3), 'Yes'],
      ['T04', 'Portal Task C', 'Employee D', '', 'Every 30 days', 30, 'No', '18:00', 'Ticket ID',
        'Do the task on the portal → type the Ticket ID in col J → tick ✅ Done', addDays_(today, 10), 'Yes']]);
  }
  m.getRange('E2:E200').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Daily', 'Every 7 days', 'Every 15 days', 'Every 30 days'], true).setAllowInvalid(true).build());
  m.getRange('G2:G200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No']).build());
  m.getRange('I2:I200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Ticket ID', 'Daily Update']).build());
  m.getRange('L2:L200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['Yes', 'No', 'TEST']).build());
  [70, 210, 130, 170, 110, 80, 90, 90, 100, 430, 110, 70].forEach((w, i) => m.setColumnWidth(i + 1, w));
  TASKS_CACHE_ = null;

  // ---- Task_Board (employee operating sheet)
  const b = sh_(SH.BOARD);
  b.getRange(1, 1, 1, B_HEAD.length).setValues([B_HEAD]); styleHead_(b, B_HEAD.length, '#1f3864');
  b.getRange('I1').setFormula('={"Status (auto)";ARRAYFORMULA(IF(F2:F="","",IF(SYS_NOW>F2:F+TIMEVALUE(G2:G),' +
    '"🔴 OVERDUE · "&TEXT(SYS_NOW-(F2:F+TIMEVALUE(G2:G)),"[h]")&" h late",IF(INT(SYS_NOW)=F2:F,' +
    '"🟡 DUE TODAY by "&G2:G,"🟢 Open · due in "&(F2:F-INT(SYS_NOW))&" day(s)"))))}');
  b.getRange('L1').setFormula('={"WhatsApp (daily task)";ARRAYFORMULA(IF(H2:H<>"Daily Update","",IF(J2:J="",' +
    '"① type update in column J",HYPERLINK("https://wa.me/?text="&ENCODEURL("Daily Ops Update – "&TEXT(F2:F,"dd-mmm-yyyy")&": "&J2:J),' +
    '"📲 Post this update to WhatsApp"))))}');
  b.getRange('J1:K1').setBackground('#b45f06');
  b.getRange('F:F').setNumberFormat('dd-mmm-yyyy (ddd)'); b.getRange('G:G').setNumberFormat('@');
  b.getRange('M:M').setNumberFormat('dd-mmm-yyyy hh:mm'); b.getRange('J:J').setNumberFormat('@');
  b.getRange('J2:K200').setBackground('#fff2cc');
  b.setFrozenColumns(4);
  [125, 60, 190, 105, 105, 130, 65, 105, 190, 290, 75, 200, 135, 170, 170, 60, 420].forEach((w, i) => b.setColumnWidth(i + 1, w));
  b.getRange('A2:Q200').setVerticalAlignment('middle').setWrap(true);
  syncBoard_();

  // ---- Manager_Console
  const c = sh_(SH.CONSOLE);
  c.getRange(1, 1, 1, C_HEAD.length).setValues([C_HEAD]); styleHead_(c, C_HEAD.length, '#7f0000');
  c.getRange('H1:I1').setBackground('#b45f06'); c.getRange('L1').setBackground('#b45f06');
  c.getRange('H2:H500').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(ACTIONS, true).build());
  c.getRange('H2:I500').setBackground('#fff2cc'); c.getRange('L2:L500').setBackground('#fff2cc');
  ['E', 'F', 'G', 'J', 'M', 'N'].forEach(col => c.getRange(col + ':' + col).setNumberFormat('dd-mmm hh:mm'));
  c.setFrozenColumns(4);
  [125, 60, 190, 105, 105, 105, 105, 200, 95, 95, 150, 200, 105, 105, 260, 290, 90].forEach((w, i) => c.setColumnWidth(i + 1, w));

  // ---- Logs
  const lg = sh_(SH.LOG); lg.getRange(1, 1, 1, LOG_HEAD.length).setValues([LOG_HEAD]); styleHead_(lg, LOG_HEAD.length, '#274e13');
  ['A', 'G', 'H'].forEach(col => lg.getRange(col + ':' + col).setNumberFormat('dd-mmm-yyyy hh:mm'));
  lg.getRange('M:M').setNumberFormat('dd-mmm-yyyy'); lg.getRange('K:K').setNumberFormat('@');
  [130, 125, 60, 190, 110, 60, 130, 130, 190, 95, 300, 110, 100].forEach((w, i) => lg.setColumnWidth(i + 1, w));
  const em = sh_(SH.EMAIL); em.getRange(1, 1, 1, EMAIL_HEAD.length).setValues([EMAIL_HEAD]); styleHead_(em, EMAIL_HEAD.length, '#20124d');
  em.getRange('A:B').setNumberFormat('dd-mmm-yyyy hh:mm');
  [130, 130, 170, 200, 300, 420, 70].forEach((w, i) => em.setColumnWidth(i + 1, w));
  const rn = sh_(SH.RUN); rn.getRange(1, 1, 1, RUN_HEAD.length).setValues([RUN_HEAD]); styleHead_(rn, RUN_HEAD.length, '#20124d');
  rn.getRange('A:B').setNumberFormat('dd-mmm-yyyy hh:mm');
  [130, 130, 200, 90, 90, 90, 90, 80, 300].forEach((w, i) => rn.setColumnWidth(i + 1, w));
  const ts = sh_(SH.TEST); ts.getRange(1, 1, 1, TEST_HEAD.length).setValues([TEST_HEAD]); styleHead_(ts, TEST_HEAD.length, '#0c343d');
  ts.getRange('A:A').setNumberFormat('dd-mmm hh:mm');
  [100, 210, 380, 380, 520, 80].forEach((w, i) => ts.setColumnWidth(i + 1, w));
  ts.getRange('A:F').setWrap(true).setVerticalAlignment('top');

  buildDashboard_();
  protectSystemCols_();
  installTriggers_();
  let links = {};
  try { links = createFilterViews_(); } catch (x) { links = { _error: x.message }; }
  buildStartHere_(links);

  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  ss.setActiveSheet(sh_(SH.START));
  return 'Setup complete';
}
function styleHead_(sh, n, color) {
  sh.getRange(1, 1, 1, n).setFontWeight('bold').setFontColor('#ffffff').setBackground(color)
    .setWrap(true).setVerticalAlignment('middle');
  sh.setFrozenRows(1); sh.setRowHeight(1, 44);
}
function buildDashboard_() {
  const d = sh_(SH.DASH); d.clear();
  d.getRange('A1').setValue('MANAGER DASHBOARD – all employees at a glance (auto-updating)').setFontSize(14).setFontWeight('bold');
  d.getRange('A2').setFormula('="As of "&TEXT(SYS_NOW,"dd-mmm-yyyy hh:mm")&"   |   Alerts to acknowledge → Manager_Console"');
  const head = ['Employee', 'Open tasks', 'Due today', 'OVERDUE', 'Alerts awaiting your ack', 'Escalated to leadership',
    'Completed (last 30 d)', 'Missed (daily)', 'On-time %'];
  d.getRange(4, 1, 1, head.length).setValues([head]).setFontWeight('bold').setFontColor('#fff').setBackground('#1f3864').setWrap(true);
  const map = f => '=MAP(A5:A16,LAMBDA(e,IF(e="","",' + f + ')))';
  d.getRange('A5').setFormula('=IFERROR(SORT(UNIQUE(FILTER(Task_Board!D2:D,Task_Board!D2:D<>""))),"")');
  d.getRange('B5').setFormula(map('COUNTIF(Task_Board!D:D,e)'));
  d.getRange('C5').setFormula(map('COUNTIFS(Task_Board!D:D,e,Task_Board!I:I,"*DUE TODAY*")'));
  d.getRange('D5').setFormula(map('COUNTIFS(Task_Board!D:D,e,Task_Board!I:I,"*OVERDUE*")'));
  d.getRange('E5').setFormula(map('COUNTIFS(Manager_Console!D:D,e,Manager_Console!P:P,"*awaiting*acknowledgement*")'));
  d.getRange('F5').setFormula(map('COUNTIFS(Manager_Console!D:D,e,Manager_Console!P:P,"*scalated to leadership*")'));
  d.getRange('G5').setFormula(map('COUNTIFS(Completion_Log!E:E,e,Completion_Log!L:L,"<>MISSED",Completion_Log!H:H,">="&(SYS_NOW-30))'));
  d.getRange('H5').setFormula(map('COUNTIFS(Completion_Log!E:E,e,Completion_Log!L:L,"MISSED")'));
  d.getRange('I5').setFormula(map('IFERROR(COUNTIFS(Completion_Log!E:E,e,Completion_Log!L:L,"On time")/COUNTIFS(Completion_Log!E:E,e),"–")'));
  d.getRange('I5:I16').setNumberFormat('0%');
  d.getRange('A5:I16').setBorder(true, true, true, true, true, true, '#cccccc', SpreadsheetApp.BorderStyle.SOLID);
  d.getRange('D5:D16').setFontColor('#c00000').setFontWeight('bold');
  d.getRange('A18').setValue('🔎 Tasks needing action now (overdue / due today)').setFontWeight('bold');
  d.getRange('A19').setFormula('=IFERROR(QUERY(Task_Board!A1:Q,"select D, C, F, G, I where I contains \'OVERDUE\' or I contains \'DUE TODAY\' order by F",1),"Nothing pending ✔")');
  d.getRange('G18').setValue('📣 Open alerts & escalations').setFontWeight('bold');
  d.getRange('G19').setFormula('=IFERROR(QUERY(Manager_Console!A1:Q,"select D, C, E, G, I, N, P where P contains \'awaiting\' or P contains \'scalated to leadership\'",1),"No open alerts ✔")');
  [170, 90, 90, 90, 110, 110, 110, 90, 90, 100, 110, 110, 260].forEach((w, i) => d.setColumnWidth(i + 1, w));
  d.setFrozenRows(4);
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
  [SH.LOG, SH.EMAIL, SH.RUN].forEach(n => prot(sh_(n), 'A1:Z', 'Audit log – written by the system only'));
}
function installTriggers_() {
  ScriptApp.getProjectTriggers().forEach(t => {
    if (['runMonitor', 'handleEdit'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('runMonitor').timeBased().everyMinutes(30).create();
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(ss_()).onEdit().create();
}
// One saved filter view per employee on Task_Board = each employee's personal pending report,
// on the SAME rows they update (no copy of data, no duplicate entry).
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
  const res = JSON.parse(UrlFetchApp.fetch(base + ':batchUpdate', { method: 'post', contentType: 'application/json',
    headers: hdr, payload: JSON.stringify({ requests: reqs }) }).getContentText());
  const out = {};
  (res.replies || []).forEach(r => { if (r.addFilterView) {
    const f = r.addFilterView.filter; out[f.title.replace('👤 ', '').replace(' – My Pending Tasks', '')] = f.filterViewId; } });
  return out;
}
function buildStartHere_(links) {
  const s = sh_(SH.START); s.clear(); s.setHiddenGridlines(true);
  const url = ss_().getUrl(), gid = n => sh_(n).getSheetId();
  const L = [];
  const add = (a, b, style) => L.push([a, b || '', style || '']);
  add('ALLO INNOWARE – Recurring Task Tracking, Pending Reports & Escalation (working prototype)', '', 'title');
  add('Flow: task becomes due → employee acts → enters proof once → cycle closes & next cycle auto-created → overdue detected → same-day manager email → manager acknowledges → leadership escalation if SLA breached.', '', 'note');
  add('');
  add('1. FOR EMPLOYEES – work ONLY in Task_Board (one row = your current task cycle)', '', 'h');
  Object.keys(links).filter(k => k !== '_error').forEach(n =>
    add('   Open my personal pending-task view →', '=HYPERLINK("' + url + '#gid=' + gid(SH.BOARD) + '&fvid=' + links[n] + '","👤 ' + n + ' – My Pending Tasks")'));
  if (links._error) add('   (Personal views: Task_Board → Data → Filter views)', '');
  add('   Portal task (7 / 15 / 30 days): do the task on the portal → type the Ticket ID in column J → tick ✅ column K. That is all.');
  add('   Daily Ops Update: type today\'s update in column J → click "📲 Post this update to WhatsApp" (column L) → the same text opens in WhatsApp, send it to the Ops group → tick ✅ column K.');
  add('   The system then stamps WHO + WHEN + PROOF into Completion_Log, updates the manager console, and creates the next cycle with the next due date. The employee never opens another sheet.');
  add('   Wrong / missing / re-used Ticket ID, or a too-short daily update → the tick is reversed and column Q tells the employee what to fix.');
  add('');
  add('2. DAILY TASK – proposed completion method ("write once, post from the sheet")', '', 'h');
  add('   Problem: a WhatsApp post creates no Ticket ID and WhatsApp groups cannot be read by Google Sheets without a paid Business API.');
  add('   Method: the employee writes the daily update ONCE in Task_Board column J. Column L turns it into a one-tap WhatsApp share link, so the exact same text is posted to the group (no retyping). Ticking Done records the update text itself as the proof, plus who/when.');
  add('   Proof quality: minimum 15 characters, timestamp vs. 11:00 cut-off = On time / Late. The manager can compare the log text with the group message at any time.');
  add('   If nothing is entered by end of the working day, the cycle is automatically closed as MISSED (logged), the manager is alerted, and a new cycle opens the next working day (Mon–Sat, configurable).');
  add('   Future upgrade: WhatsApp Business Cloud API webhook → Apps Script doPost → auto-tick Done when the employee posts in the group.');
  add('');
  add('3. MANAGER – Manager_Dashboard (everyone at once) + Manager_Console (alerts)', '', 'h');
  add('   Manager_Dashboard: open / due today / overdue / awaiting ack / escalated / on-time % per employee, plus live lists. No need to check each employee.');
  add('   After the alert email the manager must: (1) follow up with the employee, (2) in Manager_Console choose a Manager Action, (3) tick Acknowledged (who + when are stamped). The row then shows if the task was completed afterwards.');
  add('');
  add('4. ESCALATION / SLA LOGIC (Config sheet, all values editable)', '', 'h');
  add('   Stage', 'Rule', 'sla');
  add('   Due time', 'Daily task: 11:00 on each working day.  Portal tasks: 18:00 on the due date. Status turns 🔴 OVERDUE automatically.');
  add('   L1 – Manager alert', 'Monitor runs every 30 min → first run after the due time (+ grace, default 0) sends ONE consolidated email listing every newly overdue task. Always the SAME DAY (≤30 min after due).');
  add('   Manager action', 'Acknowledge within 4 h (ACK_SLA_HOURS): choose action + tick Acknowledged.');
  add('   L2 – Leadership (no ack)', 'Alert not acknowledged 4 h after it was sent → escalate. Reason: the manager is the control point; silence = control failure, leadership must know the same day.');
  add('   L2 – Leadership (not done)', 'Task still not completed 24 h after the alert, even if acknowledged → escalate. Reason: 24 h = one full working day for the employee to finish after the follow-up.');
  add('   Manager-requested', 'Manager Action = "Escalate to leadership now" → escalated at the next run.');
  add('   Missed daily task', 'If the manager acknowledges it, it is closed (cannot be done late). If not acknowledged in 4 h → leadership.');
  add('   Resolution', 'As soon as the employee completes the task the row becomes ✅ Resolved – no further emails.');
  add('   Anti-spam', 'Max ONE manager email and ONE leadership email per task cycle; all items of a run are batched into one email; the timestamp in Manager_Console is the guard, so re-runs never resend.');
  add('');
  add('5. NO-DUPLICATE GUARANTEES', '', 'h');
  add('   One Task_Board row per task (key = Task ID) · one Manager_Console row per cycle (key = Cycle ID) · one Completion_Log row per cycle (checked before writing) · same Ticket ID cannot be used twice · LockService prevents two runs/edits at the same time.');
  add('');
  add('6. SHEETS', '', 'h');
  [[SH.BOARD, 'Employee operating sheet (the only place employees edit)'], [SH.DASH, 'Manager overview'],
   [SH.CONSOLE, 'Alerts, acknowledgement, escalation tracker'], [SH.MASTER, 'Recurring task master (add tasks here)'],
   [SH.LOG, 'Every closed cycle: who / when / proof / on time'], [SH.EMAIL, 'Every email sent'],
   [SH.RUN, 'Every automation run (success / failure)'], [SH.TEST, 'Test 1–8 evidence'], [SH.CONFIG, 'Emails, SLA hours, working days']]
    .forEach(x => add('   ', '=HYPERLINK("' + url + '#gid=' + gid(x[0]) + '","' + x[0] + '")  ', 'link:' + x[1]));
  add('');
  add('7. TESTS: menu ⚙️ Task System → "Run all test cases (1–8)". They use separate 🧪 test tasks and a simulated clock, send real [TEST] emails, and write PASS/FAIL evidence to Test_Results.', '', 'h');

  const vals = L.map(r => [r[0], r[1].indexOf('=') === 0 ? '' : r[1]]);
  s.getRange(1, 1, vals.length, 2).setValues(vals);
  L.forEach((r, i) => {
    const row = i + 1, rg = s.getRange(row, 1, 1, 2);
    if (r[1].indexOf('=') === 0) s.getRange(row, 2).setFormula(r[1]);
    if (r[2].indexOf('link:') === 0) s.getRange(row, 1).setValue('   ' + r[2].slice(5));
    if (r[2] === 'title') rg.setFontSize(15).setFontWeight('bold').setFontColor('#1f3864');
    if (r[2] === 'h') s.getRange(row, 1).setFontWeight('bold').setBackground('#dbe5f1').setFontSize(11);
    if (r[2] === 'sla') rg.setFontWeight('bold');
    if (r[2] === 'note') s.getRange(row, 1).setFontStyle('italic');
  });
  s.setColumnWidth(1, 330); s.setColumnWidth(2, 900);
  s.getRange(1, 1, vals.length, 2).setWrap(false).setVerticalAlignment('middle');
}

/* ================================ MENU ================================ */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('⚙️ Task System')
    .addItem('Run monitor now', 'runMonitorManual')
    .addItem('Run all test cases (1–8)', 'runAllTests')
    .addItem('Remove 🧪 test data', 'clearTestData')
    .addSeparator().addItem('Setup / repair system', 'setupSystem').addToUi();
}
function clearTestData() { resetTestData_(); }
function resetTestData_() {
  [[SH.MASTER, 1], [SH.BOARD, 2], [SH.CONSOLE, 2], [SH.LOG, 3]].forEach(x => {
    const sh = sh_(x[0]), last = lastRowByCol_(sh, x[1]); if (last < 2) return;
    const v = sh.getRange(2, x[1], last - 1, 1).getValues();
    for (let i = v.length - 1; i >= 0; i--) if (/^X\d/.test(String(v[i][0]))) sh.deleteRow(i + 2);
  });
  TASKS_CACHE_ = null;
}

/* ================================ TEST RUNNER (Tests 1–8) ================================ */
function runAllTests() {
  const out = [];
  const T = (n, what, exp, act, pass) => out.push([new Date(), n, what, exp, act, pass ? '✅ PASS' : '❌ FAIL']);
  const ids = ['X1', 'X2', 'X3', 'X4', 'X5'];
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
    const emailRows = () => { const s = sh_(SH.EMAIL), n = s.getLastRow(); return n < 2 ? [] : s.getRange(2, 1, n - 1, 7).getValues(); };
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
    NOW_OVERRIDE_ = at_(D, '14:00');          // 3.5 h after alert
    runMonitor_({ only: ['X3', 'X4', 'X5'], source: 'TEST 7 – 3.5 h' });
    const x4a = cGet(cyc.X4), L1 = lead();
    NOW_OVERRIDE_ = at_(D, '14:45');          // 4.25 h after alert
    runMonitor_({ only: ['X3', 'X4', 'X5'], source: 'TEST 6a – 4.25 h' });
    const x4b = cGet(cyc.X4), L2 = lead();
    NOW_OVERRIDE_ = at_(D1, '10:00');         // 23.5 h after alert
    runMonitor_({ only: ['X3', 'X4', 'X5'], source: 'TEST 7 – 23.5 h' });
    const x5a = cGet(cyc.X5), L3 = lead();
    NOW_OVERRIDE_ = at_(D1, '10:45');         // 24.25 h after alert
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
    const dbl1 = completeCycle_(rowX1, null), dbl2 = completeCycle_(rowX1, null);   // double click / double trigger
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
  }
  const ts = sh_(SH.TEST);
  const start = ts.getLastRow() + 2;
  const pass = out.filter(x => x[5].indexOf('PASS') >= 0).length;
  ts.getRange(start, 1, 1, 6).merge().setValue('══ Test run ' + fmt_(new Date()) + ' – ' + pass + '/' + out.length + ' passed ══')
    .setFontWeight('bold').setBackground('#d9ead3');
  ts.getRange(start + 1, 1, out.length, 6).setValues(out);
  ts.getRange(start + 1, 6, out.length, 1).setFontWeight('bold');
  try { SpreadsheetApp.getActiveSpreadsheet().toast(pass + '/' + out.length + ' tests passed – see Test_Results', 'Tests finished', 10); } catch (x) {}
  return pass + '/' + out.length + ' passed';
}
