/**
 * Allo Innoware – Recurring Task Tracker (Google Sheets + Apps Script)
 *
 * Flow: task becomes due -> employee enters Ticket ID / update in their own tab ->
 * cycle closes & next cycle is generated -> overdue detection -> same-day manager
 * alert -> manager acknowledges -> leadership escalation if still unresolved.
 *
 * Install: paste this file into Extensions > Apps Script, save, run `setup` once, click Allow.
 */

// ───────────────────────────── Constants ─────────────────────────────
const SHEETS = {
  README: 'README', CONFIG: 'Config', TEAM: 'Team', MASTER: 'Task_Master', CYCLES: 'Cycles',
  DASH: 'Manager Dashboard', ALERTS: 'Alert_Log', ACTIVITY: 'Activity_Log', TESTS: 'Test_Results',
};
const TAB_PREFIX = 'My Tasks - ';
const DT_FMT = 'dd-MMM-yyyy HH:mm';
const TZ_DEFAULT = 'Asia/Kolkata';

// Cycles columns (0-based index)
const C = { ID: 0, TASK_ID: 1, TASK: 2, EMP: 3, NO: 4, DUE: 5, PROOF_TYPE: 6, STATUS: 7, PROOF: 8,
  DONE_BY: 9, DONE_AT: 10, ON_TIME: 11, ALERTED_AT: 12, ACK: 13, ACK_AT: 14, ACK_BY: 15, NOTE: 16,
  ESC_AT: 17, ESC_REASON: 18, CREATED_AT: 19 };
const CYCLE_HEADERS = ['Cycle ID', 'Task ID', 'Task', 'Employee', 'Cycle #', 'Due At', 'Proof Type',
  'Status', 'Ticket ID / Update', 'Completed By', 'Completed At', 'On Time?', 'Manager Alerted At',
  'Manager Ack', 'Manager Ack At', 'Manager Ack By', 'Manager Note', 'Escalated At',
  'Escalation Reason', 'Created At'];

// Employee tab layout
const EMP_HEADER_ROW = 5;
const EMP_PROOF_COL = 7; // G
const EMP_HEADERS = ['Cycle ID', 'Task', 'Cycle #', 'Due', 'Status', 'What to enter',
  '✍ Your Ticket ID / Update', 'Completed At', 'Recorded By'];

// Dashboard detail layout
const DASH_ACK_COL = 9;  // I
const DASH_NOTE_COL = 10; // J
const DASH_DETAIL_HEADERS = ['Cycle ID', 'Employee', 'Task', 'Due', 'Status', 'Late by (h)',
  'Ticket ID / Update', 'Manager Alerted At', '✅ Ack', 'Manager Action / Note', 'Ack At',
  'Escalated At', 'Escalation Reason'];

const ALERT_HEADERS = ['Logged At (real)', 'System Time', 'Key', 'Cycle ID', 'Type', 'Recipient', 'Subject', 'Result'];
const ACTIVITY_HEADERS = ['Logged At (real)', 'System Time', 'Event', 'Cycle ID', 'Detail', 'By'];
const TYPE_MANAGER = 'MANAGER_ALERT';
const TYPE_LEADERSHIP = 'LEADERSHIP_ESCALATION';

// ───────────────────────────── Menu / triggers ─────────────────────────────
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Allo Ops')
    .addItem('▶ Run checks now (alerts & escalations)', 'runChecks')
    .addItem('↻ Refresh employee tabs & dashboard', 'refreshViews')
    .addSeparator()
    .addItem('🧪 Run test suite (Tests 1–8)', 'runAllTests')
    .addItem('⏩ Set simulated time…', 'promptSimulatedTime')
    .addItem('⏹ Clear simulated time (go live)', 'clearSimulatedTime')
    .addItem('🧹 Reset all cycles & logs', 'resetFromMenu')
    .addSeparator()
    .addItem('⚙ Setup / reinstall triggers', 'setup')
    .addToUi();
}

/** Run once. Safe to run again – it never duplicates sheets, triggers or cycles. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  if (ss.getSpreadsheetTimeZone() !== TZ_DEFAULT) ss.setSpreadsheetTimeZone(TZ_DEFAULT);
  ensureSystemSheets_();
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ACK_SECRET')) props.setProperty('ACK_SECRET', Utilities.getUuid());

  ScriptApp.getProjectTriggers().forEach(t => {
    if (['handleEdit', 'runChecks'].includes(t.getHandlerFunction())) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('handleEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('runChecks').timeBased().everyMinutes(15).create();

  withLock_(() => runChecksInternal_());
  const s1 = ss.getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
  ss.toast('Setup complete. Triggers installed: edit handler + 15-minute checks.', 'Allo Ops', 8);
}

function ensureSystemSheets_() {
  const ss = SpreadsheetApp.getActive();
  const make = (name, headers) => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (headers && sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, headers.length).setValues([headers])
        .setFontWeight('bold').setBackground('#1f3864').setFontColor('#ffffff');
      sh.setFrozenRows(1);
    }
    return sh;
  };
  [SHEETS.CONFIG, SHEETS.TEAM, SHEETS.MASTER].forEach(n => {
    if (!ss.getSheetByName(n)) throw new Error(`Missing sheet "${n}". It should have been pre-built – see README.`);
  });
  const cyc = make(SHEETS.CYCLES, CYCLE_HEADERS);
  cyc.getRange('F:F').setNumberFormat(DT_FMT);
  cyc.getRange('K:K').setNumberFormat(DT_FMT);
  cyc.getRange('M:M').setNumberFormat(DT_FMT);
  cyc.getRange('O:O').setNumberFormat(DT_FMT);
  cyc.getRange('R:R').setNumberFormat(DT_FMT);
  cyc.getRange('T:T').setNumberFormat(DT_FMT);
  make(SHEETS.ALERTS, ALERT_HEADERS).getRange('A:B').setNumberFormat(DT_FMT);
  make(SHEETS.ACTIVITY, ACTIVITY_HEADERS).getRange('A:B').setNumberFormat(DT_FMT);
  make(SHEETS.TESTS, null);
  make(SHEETS.DASH, null);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) throw new Error('Another run is in progress, try again in a moment.');
  try { return fn(); } finally { lock.releaseLock(); }
}

// ───────────────────────────── Config & master data ─────────────────────────────
function tz_() { return SpreadsheetApp.getActive().getSpreadsheetTimeZone(); }

function getConfig_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.CONFIG);
  const vals = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 2).getValues();
  const raw = {};
  vals.forEach(([k, v]) => { if (k) raw[String(k).trim()] = v; });
  const dayIdx = { sun: 0, mon: 1, tue: 2, wed: 3, thu: 4, fri: 5, sat: 6 };
  const workDays = String(raw['Working Days'] || 'Mon,Tue,Wed,Thu,Fri,Sat').split(',')
    .map(s => dayIdx[s.trim().slice(0, 3).toLowerCase()]).filter(x => x !== undefined);
  let holidays = [];
  const h = raw['Holidays'];
  if (h instanceof Date) holidays = [ymd_(h)];
  else if (h) holidays = String(h).split(/[,;\n]/).map(s => s.trim()).filter(Boolean);
  const sim = raw['Simulated Now'];
  return {
    managerEmail: String(raw['Manager Email'] || '').trim(),
    leadershipEmail: String(raw['Leadership Email'] || '').trim(),
    workDays, holidays,
    alertDelayMin: Number(raw['Manager Alert Delay (min)']) || 30,
    escTime: hhmm_(raw['Escalation Time'] || '11:00'),
    dryRun: raw['Dry Run'] === true || String(raw['Dry Run']).toUpperCase() === 'TRUE',
    simNow: sim instanceof Date ? sim : (sim ? new Date(sim) : null),
    webAppUrl: String(raw['Ack Web App URL'] || '').trim(),
    showCompletedDays: Number(raw['Show Completed (days)']) || 3,
  };
}

function setConfigValue_(key, value) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.CONFIG);
  const keys = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 1).getValues().map(r => String(r[0]).trim());
  const i = keys.indexOf(key);
  if (i < 0) throw new Error('Config key not found: ' + key);
  const cell = sh.getRange(i + 2, 2);
  cell.setValue(value);
  if (value instanceof Date) cell.setNumberFormat(DT_FMT);
  SpreadsheetApp.flush();
}

function now_(cfg) { return cfg.simNow ? new Date(cfg.simNow.getTime()) : new Date(); }

function getTasks_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.MASTER);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 9).getValues()
    .filter(r => r[0] && r[2])
    .map(r => ({
      id: String(r[0]).trim(), name: String(r[1]).trim(), employee: String(r[2]).trim(),
      freq: Math.max(1, Number(r[3]) || 1), proofType: String(r[4]).trim() || 'Ticket ID',
      dueTime: hhmm_(r[5] || '18:00'), firstDue: r[6] instanceof Date ? ymd_(r[6]) : String(r[6]).trim(),
      active: r[7] === true || String(r[7]).toUpperCase() === 'TRUE',
    }))
    .filter(t => t.active && /^\d{4}-\d{2}-\d{2}$/.test(t.firstDue));
}

function getTeam_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.TEAM);
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 2).getValues().filter(r => r[0])
    .map(r => ({ name: String(r[0]).trim(), email: String(r[1]).trim() }));
}

// ───────────────────────────── Date helpers (timezone-safe) ─────────────────────────────
function ymd_(d) { return Utilities.formatDate(d, tz_(), 'yyyy-MM-dd'); }
function fmt_(d) { return d instanceof Date ? Utilities.formatDate(d, tz_(), DT_FMT) : ''; }
function hhmm_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, tz_(), 'HH:mm');
  const m = String(v).match(/(\d{1,2}):(\d{2})/);
  return m ? `${m[1].padStart(2, '0')}:${m[2]}` : '18:00';
}
function addDaysYmd_(s, n) {
  const [y, m, d] = s.split('-').map(Number);
  return new Date(Date.UTC(y, m - 1, d + n, 12)).toISOString().slice(0, 10);
}
function weekday_(s) { const [y, m, d] = s.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d, 12)).getUTCDay(); }
function isWorkingDay_(s, cfg) { return cfg.workDays.includes(weekday_(s)) && !cfg.holidays.includes(s); }
function nextWorkingDay_(s, cfg) { // s itself if it is a working day
  let x = s;
  for (let i = 0; i < 30 && !isWorkingDay_(x, cfg); i++) x = addDaysYmd_(x, 1);
  return x;
}
function at_(s, hhmm) { return Utilities.parseDate(`${s} ${hhmm}`, tz_(), 'yyyy-MM-dd HH:mm'); }
function hoursBetween_(a, b) { return Math.round(((b - a) / 3600000) * 10) / 10; }

/** Escalation checkpoint: next working day after the alert date, at the configured time. */
function escalationCheckpoint_(alertedAt, cfg) {
  return at_(nextWorkingDay_(addDaysYmd_(ymd_(alertedAt), 1), cfg), cfg.escTime);
}

// ───────────────────────────── Cycle model ─────────────────────────────
function loadCycles_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.CYCLES);
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, CYCLE_HEADERS.length).getValues() : [];
}
function saveCycles_(rows) {
  if (!rows.length) return;
  SpreadsheetApp.getActive().getSheetByName(SHEETS.CYCLES)
    .getRange(2, 1, rows.length, CYCLE_HEADERS.length).setValues(rows);
}
function isDone_(r) { return r[C.DONE_AT] instanceof Date; }

function statusOf_(r, now) {
  if (isDone_(r)) return 'Completed';
  if (now >= r[C.DUE]) return 'Overdue';
  if (ymd_(r[C.DUE]) === ymd_(now)) return 'Due Today';
  return 'Upcoming';
}

/**
 * Recurrence engine. For each task the next cycle is generated when the latest cycle is
 * completed OR its due date has passed (so a missed cycle never blocks the next one).
 * Due dates are anchored to the schedule (first due + n × frequency), not to completion
 * date, so late completions do not make the schedule drift. Daily = every working day.
 * Idempotent: cycle IDs are deterministic (TaskID-C###) and checked before insert.
 */
function ensureCycles_(tasks, rows, cfg, now, events) {
  const ids = new Set(rows.map(r => r[C.ID]));
  tasks.forEach(task => {
    let last = null;
    rows.forEach(r => { if (r[C.TASK_ID] === task.id && (!last || r[C.NO] > last[C.NO])) last = r; });
    for (let guard = 0; guard < 400; guard++) {
      if (last && !isDone_(last) && now < last[C.DUE]) break; // current cycle still open & not yet due
      const no = last ? Number(last[C.NO]) + 1 : 1;
      let dueYmd;
      if (!last) dueYmd = nextWorkingDay_(task.firstDue, cfg);
      else if (task.freq === 1) dueYmd = nextWorkingDay_(addDaysYmd_(ymd_(last[C.DUE]), 1), cfg);
      else dueYmd = nextWorkingDay_(addDaysYmd_(task.firstDue, (no - 1) * task.freq), cfg);
      const id = `${task.id}-C${String(no).padStart(3, '0')}`;
      if (ids.has(id)) break;
      const row = new Array(CYCLE_HEADERS.length).fill('');
      row[C.ID] = id; row[C.TASK_ID] = task.id; row[C.TASK] = task.name; row[C.EMP] = task.employee;
      row[C.NO] = no; row[C.DUE] = at_(dueYmd, task.dueTime); row[C.PROOF_TYPE] = task.proofType;
      row[C.ACK] = false; row[C.CREATED_AT] = now;
      row[C.STATUS] = statusOf_(row, now);
      rows.push(row); ids.add(id); last = row;
      events.push(['CYCLE_CREATED', id, `${task.name} for ${task.employee}, due ${fmt_(row[C.DUE])}`, 'System']);
    }
  });
}

function completeCycle_(r, proof, by, now, events) {
  r[C.PROOF] = proof; r[C.DONE_BY] = by; r[C.DONE_AT] = now;
  r[C.ON_TIME] = now <= r[C.DUE] ? 'On time' : `Late (${hoursBetween_(r[C.DUE], now)} h)`;
  r[C.STATUS] = 'Completed';
  events.push(['COMPLETED', r[C.ID], `${r[C.PROOF_TYPE]}: ${proof} · ${r[C.ON_TIME]}`, by]);
}

function logEvents_(events, cfg) {
  if (!events.length) return;
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.ACTIVITY);
  const real = new Date(), sys = now_(cfg);
  const rows = events.map(e => [real, sys, e[0], e[1], e[2], e[3] || '']);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, ACTIVITY_HEADERS.length).setValues(rows);
}

// ───────────────────────────── Scheduled checks ─────────────────────────────
function runChecks() { return withLock_(() => runChecksInternal_()); }

function runChecksInternal_() {
  const cfg = getConfig_(), now = now_(cfg), events = [];
  const rows = loadCycles_();
  ensureCycles_(getTasks_(), rows, cfg, now, events);
  rows.forEach(r => { r[C.STATUS] = statusOf_(r, now); });
  const sent = loadSentKeys_();

  // 1) Same-day manager alert: due time + delay passed, still not done, never alerted.
  const toAlert = rows.filter(r => !isDone_(r) && !(r[C.ALERTED_AT] instanceof Date) &&
    now.getTime() >= r[C.DUE].getTime() + cfg.alertDelayMin * 60000 &&
    !sent.has(`${r[C.ID]}|${TYPE_MANAGER}`));
  if (toAlert.length) {
    const res = sendManagerAlert_(toAlert, cfg, now);
    if (res.ok) toAlert.forEach(r => {
      r[C.ALERTED_AT] = now;
      events.push(['MANAGER_ALERTED', r[C.ID], `${res.result} to ${cfg.managerEmail}`, 'System']);
    });
  }

  // 2) Leadership escalation at next-working-day checkpoint if task still open OR manager never acked.
  const toEsc = [];
  rows.forEach(r => {
    if (!(r[C.ALERTED_AT] instanceof Date) || r[C.ESC_AT] instanceof Date) return;
    if (sent.has(`${r[C.ID]}|${TYPE_LEADERSHIP}`)) return;
    if (now < escalationCheckpoint_(r[C.ALERTED_AT], cfg)) return;
    const reasons = [];
    if (!isDone_(r)) reasons.push('Task still pending');
    if (r[C.ACK] !== true) reasons.push('Manager did not acknowledge');
    if (reasons.length) toEsc.push({ r, reason: reasons.join(' + ') });
  });
  if (toEsc.length) {
    const res = sendLeadershipEscalation_(toEsc, cfg, now);
    if (res.ok) toEsc.forEach(({ r, reason }) => {
      r[C.ESC_AT] = now; r[C.ESC_REASON] = reason;
      events.push(['ESCALATED', r[C.ID], `${reason} · ${res.result} to ${cfg.leadershipEmail}`, 'System']);
    });
  }

  saveCycles_(rows);
  logEvents_(events, cfg);
  renderAll_(rows, cfg, now);
  return { alerted: toAlert.length, escalated: toEsc.length };
}

function refreshViews() {
  withLock_(() => {
    const cfg = getConfig_(), now = now_(cfg), rows = loadCycles_();
    rows.forEach(r => { r[C.STATUS] = statusOf_(r, now); });
    saveCycles_(rows);
    renderAll_(rows, cfg, now);
  });
}

// ───────────────────────────── Email ─────────────────────────────
function loadSentKeys_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.ALERTS);
  const n = sh.getLastRow() - 1;
  const keys = new Set();
  if (n > 0) sh.getRange(2, 1, n, ALERT_HEADERS.length).getValues()
    .forEach(r => { if (/^(SENT|DRY_RUN)/.test(String(r[7]))) keys.add(r[2]); });
  return keys;
}

function sendMail_(to, subject, html, cfg) {
  if (!to) return 'FAILED: no recipient configured';
  if (cfg.dryRun) return 'DRY_RUN (not sent)';
  try { MailApp.sendEmail({ to, subject, htmlBody: html, name: 'Allo Ops Bot' }); return 'SENT'; }
  catch (err) { return 'FAILED: ' + err.message; }
}

function logAlerts_(rows, type, to, subject, result, cfg) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.ALERTS);
  const real = new Date(), sys = now_(cfg);
  const out = rows.map(r => [real, sys, `${r[C.ID]}|${type}`, r[C.ID], type, to, subject, result]);
  sh.getRange(sh.getLastRow() + 1, 1, out.length, ALERT_HEADERS.length).setValues(out);
}

function dashUrl_() {
  const ss = SpreadsheetApp.getActive();
  return `${ss.getUrl()}#gid=${ss.getSheetByName(SHEETS.DASH).getSheetId()}`;
}

function ackToken_(id) {
  const secret = PropertiesService.getScriptProperties().getProperty('ACK_SECRET') || 'x';
  return Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(id, secret)).slice(0, 16);
}

const TD = 'style="border:1px solid #ccc;padding:6px 8px;font-size:13px"';
const TH = 'style="border:1px solid #ccc;padding:6px 8px;font-size:13px;background:#1f3864;color:#fff;text-align:left"';
function table_(headers, rows) {
  return `<table style="border-collapse:collapse">` +
    `<tr>${headers.map(h => `<th ${TH}>${h}</th>`).join('')}</tr>` +
    rows.map(r => `<tr>${r.map(c => `<td ${TD}>${c}</td>`).join('')}</tr>`).join('') + `</table>`;
}

function sendManagerAlert_(rows, cfg, now) {
  const subject = `[Allo Ops] ${rows.length} recurring task(s) pending – ${Utilities.formatDate(now, tz_(), 'dd MMM yyyy')}`;
  const body = rows.map(r => {
    const ack = cfg.webAppUrl ? `<a href="${cfg.webAppUrl}?c=${encodeURIComponent(r[C.ID])}&k=${ackToken_(r[C.ID])}">Acknowledge</a>` : 'Tick ✅ Ack on dashboard';
    return [r[C.EMP], r[C.TASK], fmt_(r[C.DUE]), `${hoursBetween_(r[C.DUE], now)} h`, r[C.PROOF_TYPE], ack];
  });
  const html = `<p>Hi,</p><p>The following recurring tasks were <b>not completed by their due time today</b>:</p>` +
    table_(['Employee', 'Task', 'Due', 'Overdue by', 'Proof needed', 'Action'], body) +
    `<p><b>What you need to do (by ${cfg.escTime} next working day):</b><br>` +
    `1. Follow up with the employee.<br>2. Acknowledge each item (link above, or tick ✅ Ack in the ` +
    `<a href="${dashUrl_()}">Manager Dashboard</a>) and add a short action note.<br>` +
    `If a task is still pending <i>or</i> not acknowledged at that time, it is escalated to leadership automatically.</p>` +
    `<p style="color:#888;font-size:12px">Automated message – one alert per task cycle, no repeats.</p>`;
  const result = sendMail_(cfg.managerEmail, subject, html, cfg);
  logAlerts_(rows, TYPE_MANAGER, cfg.managerEmail, subject, result, cfg);
  return { ok: !result.startsWith('FAILED'), result };
}

function sendLeadershipEscalation_(items, cfg, now) {
  const subject = `[Allo Ops – ESCALATION] ${items.length} recurring task(s) unresolved – ${Utilities.formatDate(now, tz_(), 'dd MMM yyyy')}`;
  const body = items.map(({ r, reason }) => [r[C.EMP], r[C.TASK], fmt_(r[C.DUE]),
    isDone_(r) ? `Completed ${fmt_(r[C.DONE_AT])}` : `Pending (${hoursBetween_(r[C.DUE], now)} h overdue)`,
    fmt_(r[C.ALERTED_AT]), r[C.ACK] === true ? `Yes – ${fmt_(r[C.ACK_AT])}${r[C.NOTE] ? ': ' + r[C.NOTE] : ''}` : '<b>No</b>',
    `<b>${reason}</b>`]);
  const html = `<p>Hi,</p><p>These items were flagged to the manager and remain unresolved past the escalation checkpoint:</p>` +
    table_(['Employee', 'Task', 'Due', 'Task status', 'Manager alerted', 'Manager ack', 'Reason'], body) +
    `<p>Live view: <a href="${dashUrl_()}">Manager Dashboard</a></p>` +
    `<p style="color:#888;font-size:12px">Automated message – each item is escalated once.</p>`;
  const result = sendMail_(cfg.leadershipEmail, subject, html, cfg);
  logAlerts_(items.map(i => i.r), TYPE_LEADERSHIP, cfg.leadershipEmail, subject, result, cfg);
  return { ok: !result.startsWith('FAILED'), result };
}

/** Optional: deploy as Web App (Execute as: Me, Access: Anyone) and paste URL in Config to enable one-click ack links. */
function doGet(e) {
  const id = e && e.parameter && e.parameter.c, k = e && e.parameter && e.parameter.k;
  if (!id || k !== ackToken_(id)) return HtmlService.createHtmlOutput('<h3>Invalid or expired link.</h3>');
  const msg = withLock_(() => {
    const cfg = getConfig_(), now = now_(cfg), rows = loadCycles_(), events = [];
    const r = rows.find(x => x[C.ID] === id);
    if (!r) return 'Task cycle not found.';
    if (r[C.ACK] === true) return `Already acknowledged on ${fmt_(r[C.ACK_AT])}.`;
    r[C.ACK] = true; r[C.ACK_AT] = now; r[C.ACK_BY] = 'Manager (email link)';
    events.push(['MANAGER_ACK', id, 'Acknowledged via email link', 'Manager']);
    saveCycles_(rows); logEvents_(events, cfg); renderAll_(rows, cfg, now);
    return `Acknowledged: ${r[C.TASK]} (${r[C.EMP]}). Please add an action note in the dashboard.`;
  });
  return HtmlService.createHtmlOutput(`<h3 style="font-family:sans-serif">${msg}</h3><p><a href="${dashUrl_()}">Open dashboard</a></p>`);
}

// ───────────────────────────── Edit handling (single point of update) ─────────────────────────────
function handleEdit(e) {
  if (!e || !e.range) return;
  const name = e.range.getSheet().getName();
  if (!name.startsWith(TAB_PREFIX) && name !== SHEETS.DASH) return;
  withLock_(() => routeEdit_(e));
}

function routeEdit_(e) {
  const sh = e.range.getSheet(), name = sh.getName();
  if (name.startsWith(TAB_PREFIX)) return onEmployeeEdit_(e, sh, name.slice(TAB_PREFIX.length));
  if (name === SHEETS.DASH) return onDashboardEdit_(e, sh);
}

function editorEmail_(e) {
  try { return (e.user && e.user.getEmail && e.user.getEmail()) || ''; } catch (err) { return ''; }
}

function onEmployeeEdit_(e, sh, employee) {
  const r0 = e.range.getRow(), nR = e.range.getNumRows(), c0 = e.range.getColumn(), nC = e.range.getNumColumns();
  if (EMP_PROOF_COL < c0 || EMP_PROOF_COL > c0 + nC - 1 || r0 + nR - 1 <= EMP_HEADER_ROW) return;
  const start = Math.max(r0, EMP_HEADER_ROW + 1), count = r0 + nR - start;
  const ids = sh.getRange(start, 1, count, 1).getValues().map(r => String(r[0]));
  const vals = sh.getRange(start, EMP_PROOF_COL, count, 1).getValues().map(r => String(r[0]).trim());

  const cfg = getConfig_(), now = now_(cfg), rows = loadCycles_(), events = [], msgs = [];
  const email = editorEmail_(e);
  const by = email ? `${employee} <${email}>` : `${employee} (own tab)`;
  ids.forEach((id, i) => {
    const c = rows.find(x => x[C.ID] === id);
    if (!c || c[C.EMP] !== employee) return;
    const val = vals[i];
    if (isDone_(c)) { // already completed: allow correction of proof only, never a second completion
      if (val && val !== String(c[C.PROOF])) {
        events.push(['PROOF_CORRECTED', id, `${c[C.PROOF]} → ${val}`, by]);
        c[C.PROOF] = val;
      }
      return;
    }
    if (!val) return;
    const min = c[C.PROOF_TYPE] === 'Ticket ID' ? 3 : 10;
    if (val.length < min) {
      msgs.push(c[C.PROOF_TYPE] === 'Ticket ID' ? `${id}: enter a valid Ticket ID.`
        : `${id}: paste the actual update you posted (min 10 characters).`);
      events.push(['REJECTED_INPUT', id, `"${val}" too short`, by]);
      return;
    }
    completeCycle_(c, val, by, now, events);
    msgs.push(`✔ ${c[C.TASK]} recorded (${c[C.ON_TIME]}).`);
  });
  ensureCycles_(getTasks_(), rows, cfg, now, events);
  rows.forEach(r => { r[C.STATUS] = statusOf_(r, now); });
  saveCycles_(rows);
  logEvents_(events, cfg);
  renderAll_(rows, cfg, now);
  if (msgs.length) SpreadsheetApp.getActive().toast(msgs.join('\n'), 'Allo Ops', 6);
}

function dashDetailHeaderRow_(sh) {
  const colA = sh.getRange(1, 1, sh.getLastRow() || 1, 1).getValues();
  for (let i = 0; i < colA.length; i++) if (colA[i][0] === 'Cycle ID') return i + 1;
  return -1;
}

function onDashboardEdit_(e, sh) {
  const hdr = dashDetailHeaderRow_(sh);
  const r0 = e.range.getRow(), nR = e.range.getNumRows(), c0 = e.range.getColumn(), nC = e.range.getNumColumns();
  if (hdr < 0 || r0 + nR - 1 <= hdr) return;
  const touchesAck = DASH_ACK_COL >= c0 && DASH_ACK_COL <= c0 + nC - 1;
  const touchesNote = DASH_NOTE_COL >= c0 && DASH_NOTE_COL <= c0 + nC - 1;
  if (!touchesAck && !touchesNote) return;
  const start = Math.max(r0, hdr + 1), count = r0 + nR - start;
  const block = sh.getRange(start, 1, count, DASH_NOTE_COL).getValues();
  const cfg = getConfig_(), now = now_(cfg), rows = loadCycles_(), events = [];
  const email = editorEmail_(e);
  const by = email ? `Manager <${email}>` : 'Manager (dashboard)';
  block.forEach(b => {
    const c = rows.find(x => x[C.ID] === b[0]);
    if (!c) return;
    if (touchesNote) {
      const note = String(b[DASH_NOTE_COL - 1]).trim();
      if (note !== String(c[C.NOTE])) { c[C.NOTE] = note; events.push(['MANAGER_NOTE', c[C.ID], note, by]); }
    }
    if (touchesAck && b[DASH_ACK_COL - 1] === true && c[C.ACK] !== true) {
      c[C.ACK] = true; c[C.ACK_AT] = now; c[C.ACK_BY] = by;
      events.push(['MANAGER_ACK', c[C.ID], `Acknowledged (task ${isDone_(c) ? 'already completed' : 'still pending'})`, by]);
    }
  });
  saveCycles_(rows);
  logEvents_(events, cfg);
  renderAll_(rows, cfg, now); // an un-ticked ack is restored: acknowledgement cannot be withdrawn
}

// ───────────────────────────── Rendering ─────────────────────────────
const STATUS_ORDER = { 'Overdue': 0, 'Due Today': 1, 'Upcoming': 2, 'Completed': 3 };
const STATUS_COLOR = { 'Overdue': '#f4cccc', 'Due Today': '#fff2cc', 'Upcoming': '#ffffff', 'Completed': '#d9ead3' };

function renderAll_(rows, cfg, now) {
  const team = getTeam_();
  team.forEach(t => renderEmployeeTab_(t.name, rows, cfg, now));
  renderDashboard_(rows, team, cfg, now);
  SpreadsheetApp.flush();
}

function simTag_(cfg) { return cfg.simNow ? '   ⏩ SIMULATED TIME (Config > Simulated Now)' : ''; }

function renderEmployeeTab_(employee, rows, cfg, now) {
  const ss = SpreadsheetApp.getActive();
  const name = TAB_PREFIX + employee;
  let sh = ss.getSheetByName(name);
  const isNew = !sh;
  if (!sh) sh = ss.insertSheet(name);
  const keepMs = cfg.showCompletedDays * 86400000;
  const list = rows.filter(r => r[C.EMP] === employee &&
      (!isDone_(r) || now - r[C.DONE_AT] <= keepMs))
    .sort((a, b) => (STATUS_ORDER[a[C.STATUS]] - STATUS_ORDER[b[C.STATUS]]) || (a[C.DUE] - b[C.DUE]));

  const maxRows = Math.max(sh.getMaxRows(), EMP_HEADER_ROW + list.length + 5);
  if (sh.getMaxRows() < maxRows) sh.insertRowsAfter(sh.getMaxRows(), maxRows - sh.getMaxRows());
  sh.getRange(1, 1, maxRows, EMP_HEADERS.length).clear().clearDataValidations();

  sh.getRange('A1').setValue(`My Tasks – ${employee}`).setFontSize(16).setFontWeight('bold').setFontColor('#1f3864');
  sh.getRange('A2').setValue('Your ONLY place to update work: type the Ticket ID (portal tasks) or paste the update you posted in the WhatsApp group (daily task) in the yellow column. Everything else is recorded automatically.')
    .setFontColor('#444');
  sh.getRange('A3').setValue(`Last refreshed: ${fmt_(now)}${simTag_(cfg)}`).setFontColor('#888').setFontStyle('italic');
  sh.getRange(EMP_HEADER_ROW, 1, 1, EMP_HEADERS.length).setValues([EMP_HEADERS])
    .setFontWeight('bold').setBackground('#1f3864').setFontColor('#fff');

  if (!list.length) {
    sh.getRange(EMP_HEADER_ROW + 1, 1).setValue('🎉 Nothing pending.');
  } else {
    const out = list.map(r => [r[C.ID], r[C.TASK], r[C.NO], r[C.DUE], r[C.STATUS],
      r[C.PROOF_TYPE] === 'Ticket ID' ? 'Portal Ticket ID' : 'Paste the WhatsApp update you posted',
      r[C.PROOF], r[C.DONE_AT], r[C.DONE_BY]]);
    const rng = sh.getRange(EMP_HEADER_ROW + 1, 1, out.length, EMP_HEADERS.length);
    rng.setValues(out);
    sh.getRange(EMP_HEADER_ROW + 1, 4, out.length, 1).setNumberFormat(DT_FMT);
    sh.getRange(EMP_HEADER_ROW + 1, 8, out.length, 1).setNumberFormat(DT_FMT);
    rng.setBorder(true, true, true, true, true, true, '#cccccc', SpreadsheetApp.BorderStyle.SOLID);
    list.forEach((r, i) => {
      const row = EMP_HEADER_ROW + 1 + i;
      sh.getRange(row, 1, 1, EMP_HEADERS.length).setBackground(STATUS_COLOR[r[C.STATUS]]);
      sh.getRange(row, EMP_PROOF_COL).setBackground(isDone_(r) ? '#d9ead3' : '#fff59d').setFontWeight('bold');
    });
  }
  if (isNew) {
    sh.setFrozenRows(EMP_HEADER_ROW);
    [110, 220, 60, 140, 95, 230, 300, 140, 200].forEach((w, i) => sh.setColumnWidth(i + 1, w));
    sh.setTabColor('#f1c232');
  }
  protectExcept_(sh, sh.getRange(EMP_HEADER_ROW + 1, EMP_PROOF_COL, Math.max(list.length, 1), 1));
}

function protectExcept_(sh, editable) {
  sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(p => p.remove());
  const p = sh.protect().setDescription('Only the yellow column is meant to be edited');
  p.setWarningOnly(true);
  p.setUnprotectedRanges([editable]);
}

function renderDashboard_(rows, team, cfg, now) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.DASH);
  const weekMs = 7 * 86400000;
  const recent = d => d instanceof Date && now - d <= weekMs;

  const sumHeaders = ['Employee', 'Overdue', 'Due Today', 'Upcoming', 'Awaiting Mgr Ack', 'Escalated (open)', 'Completed (7d)', 'Late (7d)'];
  const summary = team.map(t => {
    const m = rows.filter(r => r[C.EMP] === t.name);
    return [t.name,
      m.filter(r => r[C.STATUS] === 'Overdue').length,
      m.filter(r => r[C.STATUS] === 'Due Today').length,
      m.filter(r => r[C.STATUS] === 'Upcoming').length,
      m.filter(r => r[C.ALERTED_AT] instanceof Date && r[C.ACK] !== true).length,
      m.filter(r => r[C.ESC_AT] instanceof Date && !isDone_(r)).length,
      m.filter(r => isDone_(r) && recent(r[C.DONE_AT])).length,
      m.filter(r => isDone_(r) && recent(r[C.DONE_AT]) && String(r[C.ON_TIME]).startsWith('Late')).length];
  });

  const detail = rows.filter(r => r[C.STATUS] === 'Overdue' || r[C.STATUS] === 'Due Today' ||
      (r[C.ALERTED_AT] instanceof Date && (!isDone_(r) || r[C.ACK] !== true || recent(r[C.DONE_AT]))))
    .sort((a, b) => ((b[C.ESC_AT] instanceof Date) - (a[C.ESC_AT] instanceof Date)) ||
      (STATUS_ORDER[a[C.STATUS]] - STATUS_ORDER[b[C.STATUS]]) || (a[C.DUE] - b[C.DUE]));

  const sumStart = 4, detTitle = sumStart + summary.length + 3, detHdr = detTitle + 1;
  const need = detHdr + detail.length + 5;
  if (sh.getMaxRows() < need) sh.insertRowsAfter(sh.getMaxRows(), need - sh.getMaxRows());
  if (sh.getMaxColumns() < DASH_DETAIL_HEADERS.length) sh.insertColumnsAfter(sh.getMaxColumns(), DASH_DETAIL_HEADERS.length - sh.getMaxColumns());
  sh.getRange(1, 1, sh.getMaxRows(), DASH_DETAIL_HEADERS.length).clear().clearDataValidations();

  sh.getRange('A1').setValue('Manager Dashboard – Recurring Tasks').setFontSize(16).setFontWeight('bold').setFontColor('#1f3864');
  sh.getRange('A2').setValue(`As of ${fmt_(now)}${simTag_(cfg)}   ·   Tick ✅ Ack and add an action note for every alerted item before ${cfg.escTime} next working day, otherwise it escalates to leadership.`)
    .setFontColor('#444');
  sh.getRange(sumStart, 1, 1, sumHeaders.length).setValues([sumHeaders]).setFontWeight('bold').setBackground('#1f3864').setFontColor('#fff');
  if (summary.length) {
    sh.getRange(sumStart + 1, 1, summary.length, sumHeaders.length).setValues(summary)
      .setBorder(true, true, true, true, true, true, '#cccccc', SpreadsheetApp.BorderStyle.SOLID);
    summary.forEach((s, i) => { if (s[1] > 0) sh.getRange(sumStart + 1 + i, 2).setBackground('#f4cccc').setFontWeight('bold'); });
  }

  sh.getRange(detTitle, 1).setValue('Items needing attention (overdue / due today / alerted in last 7 days)').setFontWeight('bold').setFontSize(12);
  sh.getRange(detHdr, 1, 1, DASH_DETAIL_HEADERS.length).setValues([DASH_DETAIL_HEADERS]).setFontWeight('bold').setBackground('#1f3864').setFontColor('#fff');
  if (detail.length) {
    const out = detail.map(r => {
      const lateTo = isDone_(r) ? r[C.DONE_AT] : now;
      const late = lateTo > r[C.DUE] ? hoursBetween_(r[C.DUE], lateTo) : '';
      return [r[C.ID], r[C.EMP], r[C.TASK], r[C.DUE], r[C.STATUS], late, r[C.PROOF], r[C.ALERTED_AT],
        r[C.ACK] === true, r[C.NOTE], r[C.ACK_AT], r[C.ESC_AT], r[C.ESC_REASON]];
    });
    const rng = sh.getRange(detHdr + 1, 1, out.length, DASH_DETAIL_HEADERS.length);
    rng.setValues(out).setBorder(true, true, true, true, true, true, '#cccccc', SpreadsheetApp.BorderStyle.SOLID);
    [4, 8, 11, 12].forEach(col => sh.getRange(detHdr + 1, col, out.length, 1).setNumberFormat(DT_FMT));
    sh.getRange(detHdr + 1, DASH_ACK_COL, out.length, 1).insertCheckboxes();
    detail.forEach((r, i) => {
      const row = detHdr + 1 + i;
      sh.getRange(row, 1, 1, DASH_DETAIL_HEADERS.length).setBackground(
        r[C.ESC_AT] instanceof Date ? '#ea9999' : STATUS_COLOR[r[C.STATUS]]);
      if (r[C.ALERTED_AT] instanceof Date && r[C.ACK] !== true)
        sh.getRange(row, DASH_ACK_COL, 1, 2).setBackground('#fff59d');
    });
  } else {
    sh.getRange(detHdr + 1, 1).setValue('✅ Nothing needs attention.');
  }
  [110, 110, 200, 140, 95, 80, 200, 140, 60, 260, 140, 140, 260].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setTabColor('#cc0000');
}

// ───────────────────────────── Simulated time / reset ─────────────────────────────
function promptSimulatedTime() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('Simulated time', 'Enter date-time as yyyy-MM-dd HH:mm (e.g. 2026-11-30 18:45):', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const d = Utilities.parseDate(res.getResponseText().trim(), tz_(), 'yyyy-MM-dd HH:mm');
  setConfigValue_('Simulated Now', d);
  runChecks();
  SpreadsheetApp.getActive().toast(`System time is now ${fmt_(d)} and checks have run.`, 'Allo Ops', 6);
}

function clearSimulatedTime() {
  setConfigValue_('Simulated Now', '');
  runChecks();
}

function resetFromMenu() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('Reset', 'Delete all cycles, alert log and activity log, and start fresh?', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  withLock_(() => { resetData_(); runChecksInternal_(); });
}

function resetData_() {
  const ss = SpreadsheetApp.getActive();
  [SHEETS.CYCLES, SHEETS.ALERTS, SHEETS.ACTIVITY].forEach(n => {
    const sh = ss.getSheetByName(n);
    if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, sh.getLastColumn()).clearContent();
  });
  SpreadsheetApp.flush();
}

// ───────────────────────────── Test suite (Tests 1–8) ─────────────────────────────
/**
 * Runs the full scenario against the REAL code paths (the same edit handler employees and the
 * manager trigger, the same scheduled check), using simulated time. Results -> Test_Results tab.
 * Emails are really sent unless Config > Dry Run = TRUE.
 */
function runAllTests() {
  const results = [];
  const check = (test, what, expected, actual) =>
    results.push([test, what, String(expected), String(actual), String(expected) === String(actual) ? 'PASS' : 'FAIL']);

  try { withLock_(() => runTestSteps_(check)); }
  catch (err) { results.push(['ERROR', err.message, '', '', 'FAIL']); }
  writeTestResults_(results);
}

function runTestSteps_(check) {
  {
    const ss = SpreadsheetApp.getActive();
    const tasks = getTasks_();
    const byName = n => tasks.find(t => t.employee === n);
    const tA = byName('Employee A'), tB = byName('Employee B'), tC = byName('Employee C'), tD = byName('Employee D');
    if (!tA || !tB || !tC || !tD) throw new Error('Test suite expects one active task each for Employee A–D in Task_Master.');
    const cfg0 = getConfig_();
    const D = nextWorkingDay_(tB.firstDue, cfg0);
    const setNow = (ymdStr, hhmm) => setConfigValue_('Simulated Now', at_(ymdStr, hhmm));
    const cyc = id => loadCycles_().find(r => r[C.ID] === id);
    const cid = (t, n) => `${t.id}-C${String(n).padStart(3, '0')}`;
    const alertCount = () => { const s = ss.getSheetByName(SHEETS.ALERTS); return Math.max(s.getLastRow() - 1, 0); };
    const keysOf = type => { const s = ss.getSheetByName(SHEETS.ALERTS); const n = s.getLastRow() - 1;
      return n > 0 ? s.getRange(2, 3, n, 1).getValues().map(r => r[0]).filter(k => k.endsWith(type)) : []; };
    const editTab = (employee, cycleId, value) => {
      const sh = ss.getSheetByName(TAB_PREFIX + employee);
      const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => r[0]);
      const row = ids.indexOf(cycleId) + 1;
      if (row < 1) throw new Error(`${cycleId} not visible in ${employee}'s tab`);
      const cell = sh.getRange(row, EMP_PROOF_COL);
      cell.setValue(value);
      routeEdit_({ range: cell, value, user: null });
    };
    const editDash = (cycleId, col, value) => {
      const sh = ss.getSheetByName(SHEETS.DASH);
      const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => r[0]);
      const row = ids.indexOf(cycleId) + 1;
      if (row < 1) throw new Error(`${cycleId} not on dashboard`);
      const cell = sh.getRange(row, col);
      cell.setValue(value);
      routeEdit_({ range: cell, value, user: null });
    };

    // ── Fresh start at D 09:00
    resetData_();
    setNow(D, '09:00');
    runChecksInternal_();
    check('Setup', 'One cycle created per task', 4, loadCycles_().length);

    // ── Test 3: Daily task – proof is the update text pasted from WhatsApp
    setNow(D, '10:40');
    editTab('Employee A', cid(tA, 1), 'done');
    check('Test 3', 'Vague input ("done") rejected', false, isDone_(cyc(cid(tA, 1))));
    editTab('Employee A', cid(tA, 1), 'Ops update: 42 orders dispatched, 3 pending QC, no escalations');
    const a1 = cyc(cid(tA, 1)), a2 = cyc(cid(tA, 2));
    check('Test 3', 'Daily task completed with pasted update', 'Completed', a1[C.STATUS]);
    check('Test 3', 'Marked on time (before due time)', 'On time', a1[C.ON_TIME]);
    check('Test 3', 'Next daily cycle = next working day',
      fmt_(at_(nextWorkingDay_(addDaysYmd_(D, 1), cfg0), tA.dueTime)), a2 && fmt_(a2[C.DUE]));

    // ── Test 2 + Test 1: Employee B completes the 7-day task from their own tab
    setNow(D, '15:00');
    editTab('Employee B', cid(tB, 1), 'PT-1001');
    const b1 = cyc(cid(tB, 1)), b2 = cyc(cid(tB, 2));
    check('Test 2', 'Ticket ID typed once in own tab is saved to master Cycles', 'PT-1001', b1[C.PROOF]);
    check('Test 2', 'Completed By captured automatically', true, String(b1[C.DONE_BY]).includes('Employee B'));
    check('Test 2', 'Completed At captured automatically', fmt_(at_(D, '15:00')), fmt_(b1[C.DONE_AT]));
    check('Test 1', 'Cycle 1 closed', 'Completed', b1[C.STATUS]);
    check('Test 1', 'Cycle 2 generated automatically', true, !!b2);
    check('Test 1', 'Cycle 2 due = schedule + 7 days (no manual calculation)',
      fmt_(at_(nextWorkingDay_(addDaysYmd_(tB.firstDue, tB.freq), cfg0), tB.dueTime)), b2 && fmt_(b2[C.DUE]));
    check('Test 1', 'Exactly one open cycle for the task', 1, loadCycles_().filter(r => r[C.TASK_ID] === tB.id && !isDone_(r)).length);
    const bTab = ss.getSheetByName(TAB_PREFIX + 'Employee B').getRange('A:A').getValues().map(r => r[0]);
    check('Test 2', 'Employee B tab now shows next cycle', true, bTab.includes(cid(tB, 2)));

    // ── Test 4: Same-day manager alert for C and D (not completed by 18:00)
    setNow(D, '18:15');
    runChecksInternal_();
    check('Test 4', 'No alert before due + 30 min grace', 0, keysOf(TYPE_MANAGER).length);
    setNow(D, '18:45');
    runChecksInternal_();
    const mgrKeys = keysOf(TYPE_MANAGER).sort();
    check('Test 4', 'Manager alerted same day for C and D only', [cid(tC, 1), cid(tD, 1)].map(k => `${k}|${TYPE_MANAGER}`).sort().join(', '), mgrKeys.join(', '));
    check('Test 4', 'Alert date = due date (same day)', D, ymd_(cyc(cid(tC, 1))[C.ALERTED_AT]));

    // ── Test 5: Manager acknowledges C's item; C completes next morning
    setNow(D, '19:30');
    editDash(cid(tC, 1), DASH_NOTE_COL, 'Called C – portal was down, will file ticket by 10 AM');
    editDash(cid(tC, 1), DASH_ACK_COL, true);
    const c1a = cyc(cid(tC, 1));
    check('Test 5', 'Manager ack captured', true, c1a[C.ACK]);
    check('Test 5', 'Ack time captured', fmt_(at_(D, '19:30')), fmt_(c1a[C.ACK_AT]));
    check('Test 5', 'Manager action note captured', true, String(c1a[C.NOTE]).length > 0);
    const D1 = nextWorkingDay_(addDaysYmd_(D, 1), cfg0);
    setNow(D1, '09:30');
    editTab('Employee C', cid(tC, 1), 'PB-2001');
    const c1b = cyc(cid(tC, 1));
    check('Test 5', 'Underlying task later completed (system knows)', 'Completed', c1b[C.STATUS]);
    check('Test 5', 'Flagged as late completion', true, String(c1b[C.ON_TIME]).startsWith('Late'));

    // ── Test 7: Nothing escalates before the checkpoint
    setNow(D1, '10:55');
    runChecksInternal_();
    check('Test 7', 'No escalation before next-working-day 11:00 checkpoint', 0, keysOf(TYPE_LEADERSHIP).length);

    // ── Test 6: Leadership escalation for D (pending + no ack); C not escalated (acked + done)
    setNow(D1, '11:05');
    runChecksInternal_();
    const escKeys = keysOf(TYPE_LEADERSHIP);
    check('Test 6', 'Escalated to leadership: D only', `${cid(tD, 1)}|${TYPE_LEADERSHIP}`, escKeys.join(', '));
    check('Test 6', 'Escalation reason recorded', 'Task still pending + Manager did not acknowledge', cyc(cid(tD, 1))[C.ESC_REASON]);
    check('Test 6', 'Resolved+acked item (C) not escalated', '', cyc(cid(tC, 1))[C.ESC_AT]);

    // ── Test 8: Re-run everything – nothing duplicates
    const before = { cycles: loadCycles_().length, alerts: alertCount() };
    runChecksInternal_(); runChecksInternal_(); runChecksInternal_();
    editTab('Employee B', cid(tB, 1), 'PT-1001'); // same ticket entered again
    const all = loadCycles_();
    check('Test 8', 'Cycle count unchanged after 3 extra runs', before.cycles, all.length);
    check('Test 8', 'No duplicate cycle IDs', all.length, new Set(all.map(r => r[C.ID])).size);
    check('Test 8', 'No duplicate alert/escalation emails', before.alerts, alertCount());
    const completions = ss.getSheetByName(SHEETS.ACTIVITY).getDataRange().getValues()
      .filter(r => r[2] === 'COMPLETED' && r[3] === cid(tB, 1)).length;
    check('Test 8', 'Single completion entry for re-entered ticket', 1, completions);
  }
}

function writeTestResults_(results) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEETS.TESTS);
  sh.clear();
  const pass = results.filter(r => r[4] === 'PASS').length;
  sh.getRange('A1').setValue(`Test run ${fmt_(new Date())} – ${pass}/${results.length} checks passed`)
    .setFontWeight('bold').setFontSize(14).setFontColor(pass === results.length ? '#38761d' : '#cc0000');
  sh.getRange('A2').setValue('System is left at the simulated end state so you can inspect tabs, dashboard and logs. Use Allo Ops > Clear simulated time to go live.')
    .setFontColor('#666');
  const headers = ['Test', 'Check', 'Expected', 'Actual', 'Result'];
  sh.getRange(4, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#1f3864').setFontColor('#fff');
  if (results.length) {
    sh.getRange(5, 1, results.length, headers.length).setValues(results);
    results.forEach((r, i) => sh.getRange(5 + i, 5).setBackground(r[4] === 'PASS' ? '#d9ead3' : '#f4cccc'));
  }
  [80, 380, 300, 300, 70].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  SpreadsheetApp.getActive().setActiveSheet(sh);
  SpreadsheetApp.getActive().toast(`${pass}/${results.length} checks passed`, 'Allo Ops tests', 8);
}
