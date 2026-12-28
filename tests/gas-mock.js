// Minimal in-memory stand-ins for the Google Apps Script services used by the project,
// so the real source files in src/ can run unmodified under Node.
process.env.TZ = 'Asia/Taipei';
const fs = require('fs'), path = require('path'), vm = require('vm');

const pad = n => String(n).padStart(2, '0');
function formatDate(d, tz, f) {
  const p = Object.fromEntries(new Intl.DateTimeFormat('en-CA', { timeZone: tz, hourCycle: 'h23', year: 'numeric', month: '2-digit',
    day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit' }).formatToParts(d).map(x => [x.type, x.value]));
  const map = { yyyy: p.year, MM: p.month, dd: p.day, HH: p.hour, mm: p.minute, ss: p.second, M: String(+p.month), d: String(+p.day) };
  return f.replace(/yyyy|MM|dd|HH|mm|ss|M|d/g, k => map[k]);
}
// Any method not defined on the target is a chainable no-op (formatting, validation, ...).
const loose = target => new Proxy(target, { get: (t, k, self) => k in t ? t[k] : typeof k === 'symbol' ? undefined : () => self });
const display = v => v instanceof Date ? `${v.getFullYear()}/${pad(v.getMonth() + 1)}/${pad(v.getDate())}` : v == null ? '' : v === true ? 'TRUE' : v === false ? 'FALSE' : String(v);

class Sheet {
  constructor(name, rows = []) { this.name = name; this.rows = rows.map(r => [...r]); }
  api() {
    const s = this, a1 = t => { const m = t.match(/^([A-Z])(\d+)?(?::([A-Z])(\d+)?)?$/); const c = x => x.charCodeAt(0) - 64;
      return [+(m[2] || 1), c(m[1]), m[3] ? +(m[4] || 1) - +(m[2] || 1) + 1 : 1, m[3] ? c(m[3]) - c(m[1]) + 1 : 1]; };
    return this._api ||= loose({
      getName: () => s.name, getSheetId: () => 1, getMaxRows: () => 1000,
      getLastRow: () => { for (let i = s.rows.length; i > 0; i--) if ((s.rows[i - 1] || []).some(v => v !== '' && v != null)) return i; return 0; },
      getLastColumn: () => Math.max(1, ...s.rows.map(r => (r || []).length)),
      appendRow: r => { s.rows.push([...r]); },
      getDataRange: () => s.range(1, 1, Math.max(1, s.rows.length), Math.max(1, ...s.rows.map(r => (r || []).length))),
      getRange: (...a) => s.range(...(typeof a[0] === 'string' ? a1(a[0]) : [a[0], a[1], a[2] || 1, a[3] || 1])),
    });
  }
  range(r, c, h, w) {
    const s = this, get = f => Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => f((s.rows[r - 1 + i] || [])[c - 1 + j])));
    const set = (i, j, v) => { while (s.rows.length < r + i) s.rows.push([]); s.rows[r - 1 + i][c - 1 + j] = v; };
    const api = loose({
      getValues: () => get(v => v ?? ''), getValue: () => get(v => v ?? '')[0][0], getDisplayValues: () => get(display),
      setValues: vals => { if (vals.length !== h || vals.some(x => x.length !== w)) throw new Error('range size mismatch'); vals.forEach((row, i) => row.forEach((v, j) => set(i, j, v))); return api; },
      setValue: v => { set(0, 0, v); return api; }, getRow: () => r, getColumn: () => c,
    });
    return api;
  }
}

function createApp({ sheets = {}, messages = [], now } = {}) {
  const book = new Map(Object.entries(sheets).map(([n, rows]) => [n, new Sheet(n, rows)]));
  const files = [], mails = [];
  const makeSs = m => ({ getSheetByName: n => m.get(n)?.api() || null, getSheets: () => [...m.values()].map(s => s.api()),
    insertSheet: n => { m.set(n, new Sheet(n)); return m.get(n).api(); }, deleteSheet: a => m.delete(a.getName()),
    getId: () => 'demo-sheet', getUrl: () => 'https://example.com/sheet', setSpreadsheetTimeZone() {}, toast() {} });
  const ss = makeSs(book);
  const list = a => { let i = 0; return { hasNext: () => i < a.length, next: () => a[i++] }; };
  const folder = loose({ getFoldersByName: () => list([folder0()]), getFilesByName: () => list([]), getParents: () => list([folder0()]),
    createFile: b => { files.push(b); return { getUrl: () => 'https://example.com/' + encodeURIComponent(b.name) }; }, getUrl: () => 'https://example.com/folder' });
  function folder0() { return folder; }
  const blob = (content, name) => ({ content, name, setName(n) { this.name = n; return this; }, getName() { return this.name; }, getAs() { return this; }, getBlob() { return this; } });
  let temp;
  const RealDate = Date;
  const FakeDate = now ? class extends RealDate { constructor(...a) { a.length ? super(...a) : super(now); } static now() { return +new RealDate(now); } } : Date;
  const ctx = {
    console, Date: FakeDate,
    Utilities: { formatDate, newBlob: (c, t, n) => blob(c, n), base64Encode: b => Buffer.from(b).toString('base64') },
    MimeType: { HTML: 'text/html', PDF: 'application/pdf' },
    LockService: { getScriptLock: () => ({ tryLock: () => true, waitLock() {}, releaseLock() {} }) },
    SpreadsheetApp: { getActive: () => ss, flush() {}, getUi: () => { throw new Error('no UI in tests'); },
      create: n => { temp = new Map([['Sheet1', new Sheet('Sheet1')]]); return makeSs(temp); },
      newDataValidation: () => loose({}), newConditionalFormatRule: () => loose({}) },
    UrlFetchApp: { fetch: () => blob(temp && temp.get('Sheet1').rows, 'export') },
    DriveApp: { getFileById: () => folder },
    ScriptApp: { getOAuthToken: () => 'test-token', getProjectTriggers: () => [], newTrigger: () => loose({}) },
    MailApp: { sendEmail: (...a) => mails.push(a) },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'owner@example.org' }) },
    GmailApp: { getUserLabelByName: () => ({}), createLabel: () => ({}),
      getMessageById: id => { const m = messages.find(x => x.id === id); return { getBody: () => `<pre>${m.body}</pre>`, getAttachments: () => [] }; },
      search: () => messages.map(m => ({ addLabel() {}, getMessages: () => [{ getFrom: () => m.from, getId: () => m.id, getPlainBody: () => m.body, getSubject: () => m.subject, getDate: () => new RealDate(m.date) }] })) },
  };
  vm.createContext(ctx);
  const dir = path.join(__dirname, '..', 'src');
  fs.readdirSync(dir).filter(f => f.endsWith('.gs')).sort().forEach(f => vm.runInContext(fs.readFileSync(path.join(dir, f), 'utf8'), ctx, { filename: f }));
  // Date objects must share the realm of the source under test, which checks `instanceof Date`.
  return { ctx, files, mails, rows: n => book.get(n)?.rows || [], hasSheet: n => book.has(n) };
}
module.exports = { createApp };
