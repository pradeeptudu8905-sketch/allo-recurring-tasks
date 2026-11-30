// Offline test harness: mocks SpreadsheetApp/Utilities/MailApp etc. so src/Code.gs and its
// Tests 1-8 can run in plain Node. Usage: node tests/harness.js [path/to/Code.gs]
// Exits non-zero if any check fails.
const fs = require('fs');
const vm = require('vm');
const path = require('path');
const codePath = process.argv[2] || path.join(__dirname, '..', 'src', 'Code.gs');
const code = fs.readFileSync(codePath, 'utf8');
const OFFSET = 330; // Asia/Kolkata +05:30
const mails = [];

function colToNum(s) { let n = 0; for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64); return n; }

class Range {
  constructor(sh, r, c, nr, nc) { Object.assign(this, { sh, r, c, nr, nc }); }
  getRow() { return this.r; } getColumn() { return this.c; } getNumRows() { return this.nr; } getNumColumns() { return this.nc; }
  getSheet() { return this.sh; }
  getValues() { const o = []; for (let i = 0; i < this.nr; i++) { const row = []; for (let j = 0; j < this.nc; j++) { const v = (this.sh.d[this.r - 1 + i] || [])[this.c - 1 + j]; row.push(v === undefined ? '' : v); } o.push(row); } return o; }
  getValue() { return this.getValues()[0][0]; }
  setValues(v) { if (v.length !== this.nr || v[0].length !== this.nc) throw new Error(`setValues dims ${v.length}x${v[0].length} vs ${this.nr}x${this.nc}`); v.forEach((row, i) => row.forEach((x, j) => this.sh.set(this.r + i, this.c + j, x))); return this; }
  setValue(x) { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sh.set(this.r + i, this.c + j, x); return this; }
  clear() { for (let i = 0; i < this.nr; i++) for (let j = 0; j < this.nc; j++) this.sh.set(this.r + i, this.c + j, undefined); return this; }
  clearContent() { return this.clear(); }
  insertCheckboxes() { for (let i = 0; i < this.nr; i++) { const v = this.sh.get(this.r + i, this.c); if (v !== true) this.sh.set(this.r + i, this.c, false); } return this; }
}
const chain = ['setNumberFormat', 'setBackground', 'setFontWeight', 'setFontColor', 'setFontSize', 'setFontStyle', 'setBorder', 'clearDataValidations', 'setNote'];
chain.forEach(m => { Range.prototype[m] = function () { return this; }; });

class Sheet {
  constructor(name, id) { this.name = name; this.id = id; this.d = []; this.maxRows = 1000; this.maxCols = 26; }
  getName() { return this.name; } getSheetId() { return this.id; }
  get(r, c) { return (this.d[r - 1] || [])[c - 1]; }
  set(r, c, v) { if (r > this.maxRows) throw new Error(`row ${r} > max ${this.maxRows} on ${this.name}`); (this.d[r - 1] = this.d[r - 1] || [])[c - 1] = v; }
  getLastRow() { for (let i = this.d.length - 1; i >= 0; i--) if (this.d[i] && this.d[i].some(v => v !== undefined && v !== '')) return i + 1; return 0; }
  getLastColumn() { let m = 0; this.d.forEach(r => r && r.forEach((v, j) => { if (v !== undefined && v !== '') m = Math.max(m, j + 1); })); return m; }
  getMaxRows() { return this.maxRows; } getMaxColumns() { return this.maxCols; }
  insertRowsAfter(a, n) { this.maxRows += n; } insertColumnsAfter(a, n) { this.maxCols += n; }
  getRange(a, b, c, d) {
    if (typeof a === 'string') {
      let m = a.match(/^([A-Z]+)(\d+)$/); if (m) return new Range(this, +m[2], colToNum(m[1]), 1, 1);
      m = a.match(/^([A-Z]+):([A-Z]+)$/); if (m) return new Range(this, 1, colToNum(m[1]), this.maxRows, colToNum(m[2]) - colToNum(m[1]) + 1);
      throw new Error('A1 ' + a);
    }
    if (a < 1 || b < 1 || (c !== undefined && c < 1) || (d !== undefined && d < 1)) throw new Error(`bad range ${a},${b},${c},${d} on ${this.name}`);
    return new Range(this, a, b, c || 1, d || 1);
  }
  getDataRange() { return new Range(this, 1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); }
  setFrozenRows() {} setColumnWidth() {} setTabColor() {} clear() { this.d = []; }
  getProtections() { return []; }
  protect() { const p = { setDescription: () => p, setWarningOnly: () => p, setUnprotectedRanges: () => p, remove: () => {} }; return p; }
}
const sheets = {}; let nextId = 1;
const ss = {
  getSheetByName: n => sheets[n] || null,
  insertSheet: n => (sheets[n] = new Sheet(n, nextId++)),
  getSheets: () => Object.values(sheets), deleteSheet: s => delete sheets[s.name],
  getSpreadsheetTimeZone: () => 'Asia/Kolkata', setSpreadsheetTimeZone: () => {},
  getUrl: () => 'https://docs.google.com/spreadsheets/d/X/edit', toast: (m) => {}, setActiveSheet: () => {},
};
const pad = n => String(n).padStart(2, '0');
const MON = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const Utilities = {
  formatDate(d, tz, f) {
    const x = new Date(d.getTime() + OFFSET * 60000);
    return f.replace('yyyy', x.getUTCFullYear()).replace('MMM', MON[x.getUTCMonth()]).replace('MM', pad(x.getUTCMonth() + 1))
      .replace('dd', pad(x.getUTCDate())).replace('HH', pad(x.getUTCHours())).replace('mm', pad(x.getUTCMinutes()));
  },
  parseDate(s, tz, f) { const m = s.match(/(\d{4})-(\d{2})-(\d{2}) (\d{2}):(\d{2})/); return new Date(Date.UTC(+m[1], m[2] - 1, +m[3], +m[4], +m[5]) - OFFSET * 60000); },
  getUuid: () => 'uuid', computeHmacSha256Signature: () => [1, 2, 3], base64EncodeWebSafe: () => 'tokentokentoken12',
};
const ctx = {
  SpreadsheetApp: { getActive: () => ss, flush: () => {}, BorderStyle: { SOLID: 1 }, ProtectionType: { SHEET: 1 }, getUi: () => ({}) },
  Utilities, LockService: { getScriptLock: () => ({ tryLock: () => true, releaseLock: () => {} }) },
  PropertiesService: { getScriptProperties: () => ({ getProperty: () => 's', setProperty: () => {} }) },
  MailApp: { sendEmail: o => mails.push(o) },
  ScriptApp: { getProjectTriggers: () => [], deleteTrigger: () => {}, newTrigger: () => { const t = { forSpreadsheet: () => t, onEdit: () => t, timeBased: () => t, everyMinutes: () => t, create: () => t }; return t; } },
  HtmlService: {}, console,
};
Object.assign(globalThis, ctx);
vm.runInThisContext(code + '\n;globalThis.__api={setup,runAllTests,runChecksInternal_,loadCycles_};');

// Seed sheets like the real one (dates as IST-midnight Date objects, times as text)
const istMidnight = s => { const [y, m, d] = s.split('-').map(Number); return new Date(Date.UTC(y, m - 1, d) - OFFSET * 60000); };
const seed = (n, rows) => { const s = ss.insertSheet(n); s.d = rows.map(r => r.slice()); };
seed('README', [['x']]);
seed('Config', [['Setting', 'Value'], ['Manager Email', 'mgr@x.com'], ['Leadership Email', 'lead@x.com'], ['Working Days', 'Mon,Tue,Wed,Thu,Fri,Sat'],
  ['Holidays', istMidnight('2026-12-25')], ['Manager Alert Delay (min)', 30], ['Escalation Time', '11:00'], ['Dry Run', false], ['Simulated Now', ''], ['Ack Web App URL', ''], ['Show Completed (days)', 3]]);
seed('Team', [['Employee', 'Email'], ['Employee A', 'a'], ['Employee B', 'b'], ['Employee C', 'c'], ['Employee D', 'd']]);
seed('Task_Master', [['h'],
  ['T01', 'Daily Operations Update', 'Employee A', 1, 'Daily Update', '11:00', istMidnight('2026-11-30'), true],
  ['T02', 'Portal Task A', 'Employee B', 7, 'Ticket ID', '18:00', istMidnight('2026-11-30'), true],
  ['T03', 'Portal Task B', 'Employee C', 15, 'Ticket ID', '18:00', istMidnight('2026-11-30'), true],
  ['T04', 'Portal Task C', 'Employee D', 30, 'Ticket ID', '18:00', istMidnight('2026-11-30'), true]]);

const api = globalThis.__api;
api.setup();
api.runAllTests();
const t = sheets['Test_Results'];
console.log(t.get(1, 1));
for (let r = 5; r <= t.getLastRow(); r++) console.log(t.d[r - 1].slice(0, 5).map(v => String(v)).join(' | '));
console.log('\nEmails sent:', mails.length); mails.forEach(m => console.log(' -', m.to, '|', m.subject));
const fmt = v => v instanceof Date ? Utilities.formatDate(v, '', 'dd-MMM HH:mm') : v;
console.log('\nCycles:'); api.loadCycles_().forEach(r => console.log(' ', [0, 5, 7, 8, 11, 12, 13, 17, 18].map(i => fmt(r[i])).join(' | ')));
console.log('\nDashboard:'); sheets['Manager Dashboard'].d.forEach((r, i) => r && r.some(v => v !== undefined && v !== '') && console.log(i + 1, r.slice(0, 13).map(fmt).join(' | ')));
console.log('\nTab D:'); sheets['My Tasks - Employee D'].d.forEach((r, i) => r && r.some(v => v !== undefined) && console.log(i + 1, r.slice(0, 9).map(fmt).join(' | ')));

const tr = sheets['Test_Results'];
const failed = tr.d.slice(4).filter(r => r && r[4] === 'FAIL').length;
console.log(failed ? `\n${failed} CHECK(S) FAILED` : '\nALL CHECKS PASSED');
process.exit(failed ? 1 : 0);
