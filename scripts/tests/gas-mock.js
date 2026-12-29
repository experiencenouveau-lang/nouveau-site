// Minimal Google Apps Script mock to test the Nouveau sign-up script's League flow locally.
const fs = require('fs'), crypto = require('crypto'), vm = require('vm');
const src = fs.readFileSync(process.argv[2], 'utf8');

function Sheet(name) {
  this.name = name; this.data = [];
}
const disp = (v) => (v instanceof Date ? v.toISOString().slice(0, 10) : v == null ? '' : String(v));
Sheet.prototype = {
  getLastRow() { let n = this.data.length; while (n && this.data[n - 1].every((v) => v === '' || v == null)) n--; return n; },
  getLastColumn() { return Math.max(0, ...this.data.map((r) => r.length)); },
  getMaxColumns() { return this._maxC || 26; }, insertColumnsAfter(a, n) { this._maxC = (this._maxC || 26) + n; }, setFrozenRows() {}, setFontWeight() { return this; },
  appendRow(r) { this.data.splice(this.getLastRow(), 0, r.slice()); },
  deleteRow(i) { this.data.splice(i - 1, 1); },
  setFrozenRows() {},
  getRange(a, b, nr = 1, nc = 1) {
    if (typeof a === 'string') return { setDataValidation() {} };
    const sh = this;
    const cell = (r, c) => { while (sh.data.length < r) sh.data.push([]); const row = sh.data[r - 1]; return row[c - 1] == null ? '' : row[c - 1]; };
    const put = (r, c, v) => { while (sh.data.length < r) sh.data.push([]); sh.data[r - 1][c - 1] = v; };
    const grid = (f) => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => f(cell(a + i, b + j))));
    const rng = {
      getValues: () => grid((v) => v), getDisplayValues: () => grid(disp),
      getValue: () => cell(a, b), setValue: (v) => put(a, b, v),
      setValues: (vs) => { vs.forEach((row, i) => row.forEach((v, j) => put(a + i, b + j, v))); return rng; },
      setFontWeight() { return rng; }, setDataValidation() {}, setNumberFormat() { return rng; },
    };
    return rng;
  },
};
const sheets = { 'Sign-ups': new Sheet('Sign-ups'), Settings: new Sheet('Settings') };
const order = ['Sign-ups', 'Settings'];
const book = {
  getSheets: () => order.map((n) => sheets[n]),
  getSheetByName: (n) => sheets[n] || null,
  insertSheet: (n) => { sheets[n] = new Sheet(n); order.push(n); return sheets[n]; },
};
const mail = [];
const cache = {};
const ctx = {
  console, Date, JSON, Math, String, Number, Object, Array, RegExp,
  SpreadsheetApp: { openById: () => book, newDataValidation: () => ({ requireValueInList() { return { build() {} }; } }) },
  MailApp: { sendEmail: (o) => mail.push(o), getRemainingDailyQuota: () => 100 },
  PropertiesService: { getScriptProperties: () => ({ getProperty: () => null, setProperty() {} }) },
  UrlFetchApp: { fetch: () => ({ getContentText: () => '{"success":true}', getResponseCode: () => 200 }) },
  ScriptApp: { getService: () => ({ getUrl: () => 'https://script.google.com/x/exec' }) },
  Session: { getEffectiveUser: () => ({ getEmail: () => 'experiencenouveau@gmail.com' }) },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  CacheService: { getScriptCache: () => ({ get: (k) => cache[k], put: (k, v) => (cache[k] = v), remove: (k) => delete cache[k], removeAll: (ks) => ks.forEach((k) => delete cache[k]) }) },
  ContentService: { MimeType: { JSON: 'json' }, createTextOutput: (t) => ({ t, setMimeType() { return this; } }) },
  Utilities: {
    getUuid: () => crypto.randomUUID(),
    DigestAlgorithm: { SHA_256: 'sha256' },
    computeDigest: (alg, s) => Array.from(crypto.createHash('sha256').update(s).digest()).map((b) => (b > 127 ? b - 256 : b)),
    base64EncodeWebSafe: (b) => Buffer.from(b.map((x) => (x + 256) % 256)).toString('base64url'),
    formatDate: (d, tz, f) => d.toISOString().slice(0, 13).replace(/\D/g, ''),
  },
};
vm.createContext(ctx);
vm.runInContext(src, ctx);
const get = (params) => JSON.parse(ctx.doGet({ parameter: params }).t);
const post = (body) => JSON.parse(ctx.doPost({ parameter: {}, postData: { type: 'text/plain', contents: JSON.stringify(body) } }).t);
const form = (params) => ctx.doPost({ parameter: params });
module.exports = { ctx, sheets, mail, get, post, form };
