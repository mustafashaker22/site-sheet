// EgyMix QC — Cloudflare Worker (اتبنى 2026-12-01T05:19Z)
// ============================================================================
//  طبقة بديلة لخدمات جوجل (SpreadsheetApp / Properties / Cache / Lock / UrlFetch / Utilities …)
//  فوق ذاكرة بتتحمّل من D1 وبتتحفظ فيها صف بصف — علشان Code.gs يشتغل زي ما هو على Cloudflare.
// ============================================================================

// حالة محمّلة في الذاكرة (بتفضل بين الطلبات في نفس الـ isolate)
var __S = { ready: false, seq: -1, sheets: {}, order: [], props: {} };
// معاملة الطلب الحالي
var __T = null;
var __ENV = { BASE_URL: '', TZ: 'Africa/Cairo', secret: {} };

function __newTx() {
  return { dirty: new Map(), added: [], deleted: [], props: {}, out: [], qn: 0, files: [], resolved: (__T && __T.resolved) || {} };
}
function __tx() { return __T || (__T = __newTx()); }

/** «محتاج حاجة async» (طلب HTTP أو ملف): بنوقف التشغيل، نجيبها، ونعيد التشغيل من الأول */
function __Need(kind, key, req) { this.kind = kind; this.key = key; this.req = req; this.message = 'need ' + kind + ' ' + key; var t = __tx(); if (!t.need) t.need = this; }
__Need.prototype = Object.create(Error.prototype);

function __norm(x) {
  if (x === undefined || x === null) return '';
  if (typeof x === 'string' && x.charAt(0) === "'") return x.slice(1);
  if (typeof x === 'number' && !isFinite(x)) return '';
  return x;
}

// ----------------------------------------------------------------------------
//  الشيتات
// ----------------------------------------------------------------------------
function __sheetObj(name) {
  var st = __S.sheets[name];
  if (!st) return null;
  return st.api || (st.api = new __Sheet(name));
}
function __Sheet(name) { this._n = name; }
__Sheet.prototype._rows = function () { return __S.sheets[this._n].rows; };
__Sheet.prototype._touch = function (row) {
  var t = __tx();
  if (row.id === null || row.id === undefined) { if (t.added.indexOf(row) < 0) t.added.push(row); }
  else t.dirty.set(row, this._n);
};
__Sheet.prototype._ensure = function (n) {
  var rows = this._rows();
  while (rows.length < n) { var r = { id: null, sheet: this._n, v: [] }; rows.push(r); this._touch(r); }
};
__Sheet.prototype.getName = function () { return this._n; };
__Sheet.prototype.getLastRow = function () {
  var rows = this._rows(), i = rows.length;
  while (i > 0 && rows[i - 1].v.every(function (x) { return x === '' || x === null || x === undefined; })) i--;
  return i;
};
__Sheet.prototype.getLastColumn = function () { var m = 0; this._rows().forEach(function (r) { if (r.v.length > m) m = r.v.length; }); return m; };
__Sheet.prototype.getMaxRows = function () { return Math.max(1000, this._rows().length); };
__Sheet.prototype.getMaxColumns = function () { return Math.max(26, this.getLastColumn()); };
__Sheet.prototype.getRange = function (r, c, nr, nc) {
  if (typeof r === 'string') {   // 'A:A' بس
    var col = r.charCodeAt(0) - 64;
    return new __Range(this, 1, col, Math.max(this._rows().length, 1), 1);
  }
  return new __Range(this, r, c || 1, nr || 1, nc || 1);
};
__Sheet.prototype.getDataRange = function () { return new __Range(this, 1, 1, Math.max(this.getLastRow(), 1), Math.max(this.getLastColumn(), 1)); };
__Sheet.prototype.appendRow = function (a) {
  var rows = this._rows(), last = this.getLastRow();
  // صفوف فاضية في الآخر (من setValues) بنكتب فيها الأول زي جوجل
  var row;
  if (last < rows.length) { row = rows[last]; row.v = a.map(__norm); this._touch(row); }
  else { row = { id: null, sheet: this._n, v: a.map(__norm) }; rows.push(row); this._touch(row); }
  return this;
};
__Sheet.prototype.deleteRow = function (r) { return this.deleteRows(r, 1); };
__Sheet.prototype.deleteRows = function (r, n) {
  var rows = this._rows(), gone = rows.splice(r - 1, n || 1), t = __tx();
  gone.forEach(function (row) {
    if (row.id !== null && row.id !== undefined) { t.deleted.push({ sheet: row.sheet, id: row.id }); t.dirty.delete(row); delete __S.sheets[row.sheet].byId[row.id]; }
    else { var k = t.added.indexOf(row); if (k >= 0) t.added.splice(k, 1); }
  });
  return this;
};
['insertRowsAfter', 'insertRowsBefore', 'insertColumnsAfter', 'setColumnWidth', 'setColumnWidths', 'setFrozenRows', 'setFrozenColumns', 'setRightToLeft',
  'hideColumns', 'showColumns', 'hideSheet', 'autoResizeColumns', 'setTabColor', 'activate', 'clearFormats'].forEach(function (m) {
  __Sheet.prototype[m] = function () { return this; };
});
__Sheet.prototype.setName = function () { return this; };
__Sheet.prototype.getSheetId = function () { return 0; };
__Sheet.prototype.getParent = function () { return __SS; };

function __Range(sh, r, c, nr, nc) { this.sh = sh; this.r = r; this.c = c; this.nr = nr; this.nc = nc; }
__Range.prototype.getValues = function () {
  var rows = this.sh._rows(), o = [];
  for (var i = 0; i < this.nr; i++) {
    var src = (rows[this.r - 1 + i] || { v: [] }).v, row = [];
    for (var j = 0; j < this.nc; j++) { var x = src[this.c - 1 + j]; row.push(x === undefined || x === null ? '' : x); }
    o.push(row);
  }
  return o;
};
__Range.prototype.getDisplayValues = function () { return this.getValues().map(function (r) { return r.map(function (x) { return x instanceof Date ? x.toISOString() : String(x); }); }); };
__Range.prototype.getValue = function () { return this.getValues()[0][0]; };
__Range.prototype.setValues = function (vals) {
  this.sh._ensure(this.r - 1 + vals.length);
  var rows = this.sh._rows(), self = this;
  vals.forEach(function (rv, i) {
    var row = rows[self.r - 1 + i];
    rv.forEach(function (x, j) { var k = self.c - 1 + j; while (row.v.length < k) row.v.push(''); row.v[k] = __norm(x); });
    self.sh._touch(row);
  });
  return this;
};
__Range.prototype.setValue = function (x) { return this.setValues([[x]]); };
__Range.prototype.clearContent = function () {
  var blank = []; for (var i = 0; i < this.nr; i++) { var r = []; for (var j = 0; j < this.nc; j++) r.push(''); blank.push(r); }
  return this.setValues(blank);
};
__Range.prototype.getRow = function () { return this.r; };
__Range.prototype.getColumn = function () { return this.c; };
__Range.prototype.getNumRows = function () { return this.nr; };
__Range.prototype.getNumColumns = function () { return this.nc; };
__Range.prototype.getSheet = function () { return this.sh; };
__Range.prototype.createTextFinder = function (t) {
  var self = this;
  return { matchEntireCell: function () { return this; }, matchCase: function () { return this; },
    findNext: function () {
      var rows = self.sh._rows();
      for (var i = self.r - 1; i < Math.min(rows.length, self.r - 1 + self.nr); i++) if (String(rows[i].v[self.c - 1]) === String(t)) return new __Range(self.sh, i + 1, self.c, 1, 1);
      return null;
    } };
};
['setBackground', 'setBackgrounds', 'setFontWeight', 'setFontWeights', 'setFontColor', 'setFontColors', 'setWrap', 'setWraps', 'setNumberFormat', 'setNumberFormats',
  'setHorizontalAlignment', 'setHorizontalAlignments', 'setVerticalAlignment', 'setFontSize', 'setFontFamily', 'setBorder', 'merge', 'setDataValidation', 'clearFormat',
  'setNote', 'protect', 'activate'].forEach(function (m) { if (!__Range.prototype[m]) __Range.prototype[m] = function () { return this; }; });

var __SS = {
  getSheetByName: function (n) { return __sheetObj(n); },
  insertSheet: function (n) {
    if (!__S.sheets[n]) { __S.sheets[n] = { rows: [], byId: {} }; __S.order.push(n); }
    return __sheetObj(n);
  },
  getSheets: function () { return __S.order.map(__sheetObj); },
  deleteSheet: function () {},
  getId: function () { return 'd1'; },
  getUrl: function () { return __ENV.BASE_URL; },
  getName: function () { return 'متابعة الجودة'; },
  getSpreadsheetTimeZone: function () { return __ENV.TZ; },
  toast: function () {}
};

// ----------------------------------------------------------------------------
//  كتاب مؤقت (للتصدير Excel) — مش بيتحفظ
// ----------------------------------------------------------------------------
var __XB = {}, __xid = 0;
function __mkTmpRange(sh, r, c, nr, nc) {
  function each(v, fn) { v.forEach(function (row, i) { row.forEach(function (x, j) { fn(r + i, c + j, x); }); }); }
  return {
    setValues: function (v) { each(v, function (a, b, x) { sh.v[a + ',' + b] = x; }); sh.R = Math.max(sh.R, r + nr - 1); sh.C = Math.max(sh.C, c + nc - 1); return this; },
    setNumberFormats: function (v) { each(v, function (a, b, x) { sh.f[a + ',' + b] = x; }); return this; },
    setFontWeights: function (v) { each(v, function (a, b, x) { if (x === 'bold') sh.b[a + ',' + b] = 1; }); return this; },
    setBackgrounds: function (v) { each(v, function (a, b, x) { if (x) sh.bg[a + ',' + b] = x; }); return this; },
    merge: function () { sh.m.push([r, c, nr, nc]); return this; },
    setBorder: function () { sh.t.push([r, c, nr, nc]); return this; },
    setHorizontalAlignment: function () { return this; }, setVerticalAlignment: function () { return this; }, setWrap: function () { return this; },
    setFontFamily: function () { return this; }, setFontSize: function () { return this; }, setValue: function (x) { return this.setValues([[x]]); }
  };
}
function __mkTmpSheet(n) {
  var sh = { n: n, v: {}, f: {}, b: {}, bg: {}, m: [], t: [], R: 1, C: 1, mr: 1000, mc: 26 };
  sh.api = {
    setName: function (x) { sh.n = x; return this; }, getName: function () { return sh.n; },
    getMaxColumns: function () { return sh.mc; }, getMaxRows: function () { return sh.mr; },
    insertColumnsAfter: function (a, k) { sh.mc += k; }, insertRowsAfter: function (a, k) { sh.mr += k; },
    getRange: function (r, c, nr, nc) { return __mkTmpRange(sh, r, c, nr || 1, nc || 1); },
    setRightToLeft: function () { return this; }, setColumnWidth: function () { return this; }, setFrozenRows: function () { return this; }
  };
  return sh;
}

var SpreadsheetApp = {
  getActiveSpreadsheet: function () { return __SS; },
  openById: function (id) { if (__XB[id]) return __XB[id].api; return __SS; },
  flush: function () {},
  getUi: function () { throw new Error('الأمر ده من قايمة الشيت — مش متاح على Cloudflare'); },
  create: function (name) {
    var id = 'x' + (++__xid), book = { sheets: [__mkTmpSheet('Sheet1')] };
    book.api = {
      getId: function () { return id; }, getSheets: function () { return book.sheets.map(function (s) { return s.api; }); },
      insertSheet: function (nm) { var s = __mkTmpSheet(nm); book.sheets.push(s); return s.api; }, deleteSheet: function () {}
    };
    __XB[id] = book; return book.api;
  },
  BorderStyle: { SOLID: 'SOLID', SOLID_MEDIUM: 'SOLID_MEDIUM' },
  WrapStrategy: { WRAP: 'WRAP', CLIP: 'CLIP' }
};

// ----------------------------------------------------------------------------
//  Properties / Cache / Lock
// ----------------------------------------------------------------------------
var PropertiesService = {
  getScriptProperties: function () {
    return {
      getProperty: function (k) { if (__ENV.secret && __ENV.secret[k]) return __ENV.secret[k]; if (k === 'WEBAPP_URL' && __ENV.BASE_URL) return __ENV.BASE_URL; var v = __S.props[k]; return v === undefined ? null : v; },
      setProperty: function (k, v) { v = String(v); __S.props[k] = v; __tx().props[k] = v; return this; },
      deleteProperty: function (k) { delete __S.props[k]; __tx().props[k] = null; return this; },
      getProperties: function () { var o = {}; Object.keys(__S.props).forEach(function (k) { if (k.indexOf('__c:') !== 0) o[k] = __S.props[k]; }); return o; },
      setProperties: function (o) { var self = this; Object.keys(o).forEach(function (k) { self.setProperty(k, o[k]); }); return this; }
    };
  }
};
var CacheService = {
  getScriptCache: function () {
    // متخزن مع الـ properties بمفتاح __c: وتاريخ انتهاء
    return {
      get: function (k) {
        var raw = __S.props['__c:' + k]; if (raw === undefined || raw === null) return null;
        try { var o = JSON.parse(raw); if (o.e && o.e < Date.now()) return null; return o.v; } catch (e) { return null; }
      },
      put: function (k, v, sec) { var s = JSON.stringify({ v: String(v), e: Date.now() + 1000 * (sec || 600) }); __S.props['__c:' + k] = s; __tx().props['__c:' + k] = s; },
      remove: function (k) { delete __S.props['__c:' + k]; __tx().props['__c:' + k] = null; }
    };
  }
};
var LockService = {
  getScriptLock: function () { return { tryLock: function () { return true; }, waitLock: function () {}, releaseLock: function () {}, hasLock: function () { return true; } }; },
  getUserLock: function () { return LockService.getScriptLock(); }
};

// ----------------------------------------------------------------------------
//  Utilities
// ----------------------------------------------------------------------------
var __B64 = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/';
function __toBytes(x) {
  if (x === null || x === undefined) return [];
  if (typeof x === 'string') { return Array.prototype.slice.call(new TextEncoder().encode(x)); }
  if (x instanceof Uint8Array) return Array.prototype.slice.call(x);
  if (x instanceof ArrayBuffer) return Array.prototype.slice.call(new Uint8Array(x));
  return x;
}
function __b64enc(bytes) {
  bytes = __toBytes(bytes); var out = '', i;
  for (i = 0; i + 2 < bytes.length; i += 3) { var n = ((bytes[i] & 255) << 16) | ((bytes[i + 1] & 255) << 8) | (bytes[i + 2] & 255); out += __B64[n >> 18 & 63] + __B64[n >> 12 & 63] + __B64[n >> 6 & 63] + __B64[n & 63]; }
  var rem = bytes.length - i;
  if (rem === 1) { var a = (bytes[i] & 255) << 16; out += __B64[a >> 18 & 63] + __B64[a >> 12 & 63] + '=='; }
  else if (rem === 2) { var b = ((bytes[i] & 255) << 16) | ((bytes[i + 1] & 255) << 8); out += __B64[b >> 18 & 63] + __B64[b >> 12 & 63] + __B64[b >> 6 & 63] + '='; }
  return out;
}
function __b64dec(s) {
  s = String(s).replace(/[^A-Za-z0-9+/]/g, ''); var out = [], buf = 0, bits = 0;
  for (var i = 0; i < s.length; i++) { buf = (buf << 6) | __B64.indexOf(s[i]); bits += 6; if (bits >= 8) { bits -= 8; out.push((buf >> bits) & 255); } }
  return out;
}
function __blob(bytes, type, name) {
  var b = { _b: __toBytes(bytes), _t: type || 'application/octet-stream', _n: name || '' };
  b.getBytes = function () { return b._b; };
  b.getContentType = function () { return b._t; };
  b.setContentType = function (t) { b._t = t; return b; };
  b.getName = function () { return b._n; };
  b.setName = function (n) { b._n = n; return b; };
  b.copyBlob = function () { return __blob(b._b.slice(), b._t, b._n); };
  b.getDataAsString = function () { return new TextDecoder().decode(new Uint8Array(b._b)); };
  b.getAs = function () { return b; };
  return b;
}
function __fmtDate(d, tz, pat) {
  d = d instanceof Date ? d : new Date(d);
  var p = {}; new Intl.DateTimeFormat('en-GB', { timeZone: tz || __ENV.TZ, year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hourCycle: 'h23', weekday: 'short' })
    .formatToParts(d).forEach(function (x) { p[x.type] = x.value; });
  var H = p.hour === '24' ? '00' : p.hour;
  return String(pat).replace(/yyyy|yy|MM|M|dd|d|HH|H|mm|ss|EEE|'[^']*'/g, function (t) {
    switch (t) {
      case 'yyyy': return p.year; case 'yy': return p.year.slice(2); case 'MM': return p.month; case 'M': return String(+p.month);
      case 'dd': return p.day; case 'd': return String(+p.day); case 'HH': return H; case 'H': return String(+H);
      case 'mm': return p.minute; case 'ss': return p.second; case 'EEE': return p.weekday;
      default: return t.slice(1, -1);
    }
  });
}
var Utilities = {
  formatDate: __fmtDate,
  base64Encode: __b64enc, base64EncodeWebSafe: function (b) { return __b64enc(b).replace(/\+/g, '-').replace(/\//g, '_'); },
  base64Decode: __b64dec, base64DecodeWebSafe: function (s) { return __b64dec(String(s).replace(/-/g, '+').replace(/_/g, '/')); },
  newBlob: function (b, t, n) { return __blob(b, t, n); },
  getUuid: function () { return crypto.randomUUID(); },
  sleep: function () {},
  Charset: { UTF_8: 'UTF-8' }
};

// ----------------------------------------------------------------------------
//  UrlFetchApp — تليجرام (إرسال) بيتأجل لبعد الحفظ؛ أي طلب محتاج رد → إعادة تشغيل
// ----------------------------------------------------------------------------
var __TG_FIRE = { sendMessage: 1, editMessageText: 1, deleteMessage: 1, answerCallbackQuery: 1, editMessageReplyMarkup: 1, sendPhoto: 1, sendDocument: 1, sendChatAction: 1 };
function __resp(code, bytes, type) {
  var b = __toBytes(bytes);
  return { getResponseCode: function () { return code; }, getContentText: function () { return new TextDecoder().decode(new Uint8Array(b)); },
    getContent: function () { return b; }, getBlob: function () { return __blob(b, type || 'application/octet-stream'); }, getHeaders: function () { return { 'Content-Type': type || '' }; } };
}
var UrlFetchApp = {
  fetch: function (url, o) {
    o = o || {};
    var m = /api\.telegram\.org\/bot[^/]+\/([A-Za-z]+)$/.exec(url);
    if (m && __TG_FIRE[m[1]]) {
      var t = __tx(), q = '__Q' + (++t.qn);
      t.out.push({ q: q, url: url, method: m[1], payload: o.payload || '{}' });
      return __resp(200, JSON.stringify({ ok: true, result: { message_id: q, queued: true } }), 'application/json');
    }
    var xm = /docs\.google\.com\/spreadsheets\/d\/([^/]+)\/export\?format=xlsx/.exec(url);
    if (xm) return __resp(200, __xlsx(__XB[xm[1]]), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet');
    var key = (o.method || 'get') + ' ' + url + ' ' + (typeof o.payload === 'string' ? o.payload : JSON.stringify(o.payload || ''));
    var got = __tx().resolved[key];
    if (got) return __resp(got.code, __b64dec(got.b64), got.type);
    throw new __Need('fetch', key, { url: url, method: o.method || 'get', headers: o.headers || {}, contentType: o.contentType, payload: o.payload });
  },
  fetchAll: function (reqs) { return reqs.map(function (r) { return UrlFetchApp.fetch(r.url, r); }); }
};

// ----------------------------------------------------------------------------
//  Html / Content / Script / Drive / Session
// ----------------------------------------------------------------------------
var HtmlService = {
  createHtmlOutput: function (h) {
    var o = { h: String(h || ''), title: '' };
    o.getContent = function () { return o.h; }; o.setTitle = function (t) { o.title = t; return o; }; o.addMetaTag = function () { return o; };
    o.setXFrameOptionsMode = function () { return o; }; o.append = function (x) { o.h += x; return o; }; o.setWidth = function () { return o; }; o.setHeight = function () { return o; };
    o.setSandboxMode = function () { return o; }; o.setFaviconUrl = function () { return o; };
    return o;
  },
  XFrameOptionsMode: { ALLOWALL: 'ALLOWALL' }, SandboxMode: { IFRAME: 'IFRAME' }
};
var ContentService = {
  MimeType: { JSON: 'application/json', TEXT: 'text/plain' },
  createTextOutput: function (t) { var o = { t: String(t), type: 'text/plain' }; o.setMimeType = function (m) { o.type = m; return o; }; o.getContent = function () { return o.t; }; return o; }
};
var ScriptApp = {
  getService: function () { return { getUrl: function () { return __ENV.BASE_URL; } }; },
  getOAuthToken: function () { return ''; },
  getProjectTriggers: function () { return []; }, deleteTrigger: function () {},
  newTrigger: function () { var b = { timeBased: function () { return b; }, everyMinutes: function () { return b; }, atHour: function () { return b; }, everyDays: function () { return b; }, inTimezone: function () { return b; }, create: function () { return b; } }; return b; }
};
var __files = {};   // ملفات اتجابت في الطلب ده (من D1)
var DriveApp = {
  getFolderById: function () { return __folder; }, createFolder: function () { return __folder; },
  getFileById: function (id) {
    if (__XB[id]) return { setTrashed: function () {}, getId: function () { return id; } };
    var f = __files[id] || (__tx().resolved['file ' + id]);
    if (!f) throw new __Need('file', 'file ' + id, { id: id });
    return { getId: function () { return id; }, getBlob: function () { return __blob(__b64dec(f.data), f.type, f.name); }, setTrashed: function () {}, getUrl: function () { return __ENV.BASE_URL + '?file=' + id; }, getName: function () { return f.name; } };
  }
};
var __folder = {
  getId: function () { return 'F'; },
  createFile: function (blob) {
    var id = 'f' + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
    var f = { id: id, name: blob.getName ? blob.getName() : '', type: blob.getContentType ? blob.getContentType() : '', data: __b64enc(blob.getBytes()) };
    __files[id] = f; __tx().files.push(f);
    return { getId: function () { return id; }, getUrl: function () { return __ENV.BASE_URL + '?file=' + id; }, setSharing: function () { return this; }, getName: function () { return f.name; } };
  },
  getFilesByName: function () { return { hasNext: function () { return false; } }; }
};
var Session = { getScriptTimeZone: function () { return __ENV.TZ; }, getActiveUser: function () { return { getEmail: function () { return ''; } }; } };
var MailApp = { sendEmail: function () {} };
// ============================================================================
//  كاتب Excel (.xlsx) بسيط بدل «تصدير جوجل شيت» — قيم + Bold + لون خلفية + حدود + دمج + RTL
// ============================================================================
var __CRC = (function () { var t = [], c; for (var n = 0; n < 256; n++) { c = n; for (var k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c >>> 0; } return t; })();
function __crc32(b) { var c = 0xFFFFFFFF; for (var i = 0; i < b.length; i++) c = __CRC[(c ^ b[i]) & 255] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
function __zip(files) {   // [{name, data:Uint8Array}] — من غير ضغط (store)
  var enc = new TextEncoder(), parts = [], central = [], off = 0;
  function u16(v) { return [v & 255, (v >>> 8) & 255]; }
  function u32(v) { return [v & 255, (v >>> 8) & 255, (v >>> 16) & 255, (v >>> 24) & 255]; }
  files.forEach(function (f) {
    var nm = enc.encode(f.name), d = f.data, crc = __crc32(d);
    var loc = [].concat([0x50, 0x4b, 3, 4], u16(20), u16(0x0800), u16(0), u16(0), u16(0), u32(crc), u32(d.length), u32(d.length), u16(nm.length), u16(0));
    parts.push(new Uint8Array(loc), nm, d);
    central.push({ nm: nm, crc: crc, len: d.length, off: off });
    off += loc.length + nm.length + d.length;
  });
  var cstart = off;
  central.forEach(function (c) {
    var h = [].concat([0x50, 0x4b, 1, 2], u16(20), u16(20), u16(0x0800), u16(0), u16(0), u16(0), u32(c.crc), u32(c.len), u32(c.len), u16(c.nm.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(c.off));
    parts.push(new Uint8Array(h), c.nm); off += h.length + c.nm.length;
  });
  parts.push(new Uint8Array([].concat([0x50, 0x4b, 5, 6], u16(0), u16(0), u16(central.length), u16(central.length), u32(off - cstart), u32(cstart), u16(0))));
  var total = parts.reduce(function (a, p) { return a + p.length; }, 0), out = new Uint8Array(total), o = 0;
  parts.forEach(function (p) { out.set(p, o); o += p.length; });
  return out;
}
function __xesc(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, ''); }
function __col(c) { var s = ''; while (c > 0) { var m = (c - 1) % 26; s = String.fromCharCode(65 + m) + s; c = Math.floor((c - 1) / 26); } return s; }
function __xlsx(book) {
  var enc = new TextEncoder(), sheets = (book && book.sheets) || [];
  // الستايلات: كل (bold, لون, حدود) = xf
  var fills = ['none', 'gray125'], fillIx = {}, xfs = [], xfIx = {};
  function xf(bold, bg, border) {
    var fi = 0; if (bg) { var c = bg.replace('#', '').toUpperCase(); if (c.length === 3) c = c.split('').map(function (x) { return x + x; }).join(''); if (fillIx[c] === undefined) { fillIx[c] = fills.length; fills.push(c); } fi = fillIx[c]; }
    var k = (bold ? 1 : 0) + '|' + fi + '|' + (border ? 1 : 0);
    if (xfIx[k] === undefined) { xfIx[k] = xfs.length; xfs.push({ f: bold ? 1 : 0, fill: fi, b: border ? 1 : 0 }); }
    return xfIx[k];
  }
  xf(0, null, 0);
  var sheetXml = sheets.map(function (s) {
    var brd = {}; (s.t || []).forEach(function (t) { for (var r = t[0]; r < t[0] + t[2]; r++) for (var c = t[1]; c < t[1] + t[3]; c++) brd[r + ',' + c] = 1; });
    var cells = {}; Object.keys(s.v || {}).concat(Object.keys(brd)).forEach(function (k) { cells[k] = 1; });
    var byRow = {}; Object.keys(cells).forEach(function (k) { var p = k.split(','), r = +p[0], c = +p[1]; (byRow[r] = byRow[r] || []).push(c); });
    var maxC = s.C || 1, rowsXml = Object.keys(byRow).map(Number).sort(function (a, b) { return a - b; }).map(function (r) {
      return '<row r="' + r + '">' + byRow[r].sort(function (a, b) { return a - b; }).map(function (c) {
        if (c > maxC) maxC = c;
        var k = r + ',' + c, v = s.v[k], st = xf(s.b && s.b[k], s.bg && s.bg[k], brd[k]), ref = __col(c) + r;
        if (v === undefined || v === null || v === '') return '<c r="' + ref + '" s="' + st + '"/>';
        if (typeof v === 'number' && isFinite(v)) return '<c r="' + ref + '" s="' + st + '"><v>' + v + '</v></c>';
        if (v instanceof Date) v = __fmtDate(v, __ENV.TZ, 'yyyy-MM-dd HH:mm');
        return '<c r="' + ref + '" s="' + st + '" t="inlineStr"><is><t xml:space="preserve">' + __xesc(v) + '</t></is></c>';
      }).join('') + '</row>';
    }).join('');
    var cols = '<cols><col min="1" max="' + Math.max(maxC, 1) + '" width="11" customWidth="1"/></cols>';
    var merges = (s.m || []).length ? '<mergeCells count="' + s.m.length + '">' + s.m.map(function (m) { return '<mergeCell ref="' + __col(m[1]) + m[0] + ':' + __col(m[1] + m[3] - 1) + (m[0] + m[2] - 1) + '"/>'; }).join('') + '</mergeCells>' : '';
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetViews><sheetView rightToLeft="1" workbookViewId="0"/></sheetViews>' + cols + '<sheetData>' + rowsXml + '</sheetData>' + merges + '</worksheet>';
  });
  var styles = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    '<fonts count="2"><font><sz val="10"/><name val="Arial"/></font><font><b/><sz val="10"/><name val="Arial"/></font></fonts>' +
    '<fills count="' + fills.length + '">' + fills.map(function (f) { return f === 'none' || f === 'gray125' ? '<fill><patternFill patternType="' + f + '"/></fill>' : '<fill><patternFill patternType="solid"><fgColor rgb="FF' + f + '"/></patternFill></fill>'; }).join('') + '</fills>' +
    '<borders count="2"><border/><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border></borders>' +
    '<cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="' + xfs.length + '">' + xfs.map(function (x) {
      return '<xf fontId="' + x.f + '" fillId="' + x.fill + '" borderId="' + x.b + '" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>';
    }).join('') + '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
  var names = sheets.map(function (s, i) { return String(s.n || ('Sheet' + (i + 1))).replace(/[\\/?*\[\]:]/g, ' ').slice(0, 31); });
  var files = [
    { name: '[Content_Types].xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' + sheets.map(function (s, i) { return '<Override PartName="/xl/worksheets/sheet' + (i + 1) + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'; }).join('') + '</Types>' },
    { name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>' },
    { name: 'xl/workbook.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><bookViews><workbookView/></bookViews><sheets>' + names.map(function (n, i) { return '<sheet name="' + __xesc(n) + '" sheetId="' + (i + 1) + '" r:id="rId' + (i + 1) + '"/>'; }).join('') + '</sheets></workbook>' },
    { name: 'xl/_rels/workbook.xml.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + sheets.map(function (s, i) { return '<Relationship Id="rId' + (i + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (i + 1) + '.xml"/>'; }).join('') + '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>' },
    { name: 'xl/styles.xml', data: styles }
  ].concat(sheetXml.map(function (x, i) { return { name: 'xl/worksheets/sheet' + (i + 1) + '.xml', data: x }; }));
  return __zip(files.map(function (f) { return { name: f.name, data: enc.encode(f.data) }; }));
}

// ===== Code.gs =====
/**
 * بوت تقارير الجودة — نسخة Google Sheets (Apps Script)
 * ---------------------------------------------------
 * الفني يبعت صورة السايت شيت أو صفحة أجندة التكسير للبوت على تليجرام،
 * Claude يقرأها، الفني يأكد، والبيانات + التنبيهات تنزل في الشيت ده.
 * كل حاجة شغالة على سيرفرات جوجل — مفيش جهاز لازم يفضل مفتوح.
 *
 * الإعداد: من قائمة «🤖 البوت» في الشيت ← «1) الإعداد».
 */

// ======================= الإعدادات الافتراضية =======================
var DEFAULTS = {
  MODEL: 'claude-sonnet-5-5',
  DIGEST_HOUR: 8,
  // السايت شيت (دقايق)
  TOTAL_YELLOW_MIN: 120, TOTAL_RED_MIN: 180, TRAVEL_SLOW_MIN: 60, TRAVEL_SUSPICIOUS_MIN: 10,
  SITE_WAIT_MIN: 30, SLOW_POUR_MIN_PER_M3: 5, STOP_YELLOW_MIN: 60, STOP_RED_MIN: 120,
  MAX_SITE_ADDITIVE_L: '', SLUMP_MIN: '', SLUMP_MAX: '',
  // التكسير
  CUBE_SIDE_CM: 15, SEVEN_DAY_MIN_RATIO: 0.65, INDIVIDUAL_MIN_RATIO: 0.80,
  SPREAD_MAX: 0.15, OVERDESIGN_RATIO: 1.40,
  SLUMP_GAIN_MAX: 2, SLUMP_LOSS_MAX: 5, WATER_MAX_DELTA: 10, SILO_WARN_TONS: 5, COUNT_DIFF_PCT: 3
};
var LIMIT_LABELS = {
  MODEL: 'الموديل: claude-opus-5-5 / claude-sonnet-5-5 / أو موديل Gemini زي gemini-3.8-flash',
  DIGEST_HOUR: 'ساعة الملخص اليومي (0-23)',
  TOTAL_YELLOW_MIN: 'من الخروج لنهاية الصب - أصفر (دقيقة)',
  TOTAL_RED_MIN: 'من الخروج لنهاية الصب - أحمر (دقيقة)',
  TRAVEL_SLOW_MIN: 'سفر بطيء أكتر من (دقيقة)',
  TRAVEL_SUSPICIOUS_MIN: 'سفر مشكوك فيه أقل من (دقيقة)',
  SITE_WAIT_MIN: 'انتظار في الموقع قبل الصب (دقيقة)',
  SLOW_POUR_MIN_PER_M3: 'تفريغ بطيء (دقيقة لكل م³)',
  STOP_YELLOW_MIN: 'وقفة بين عربيتين - أصفر (دقيقة)',
  STOP_RED_MIN: 'وقفة بين عربيتين - أحمر / فاصل صب بارد (دقيقة)',
  MAX_SITE_ADDITIVE_L: 'أقصى إضافات في الموقع للعربية (لتر) - فاضي = مفيش',
  SLUMP_MIN: 'أقل هبوط مسموح - فاضي = مفيش', SLUMP_MAX: 'أعلى هبوط مسموح - فاضي = مفيش',
  CUBE_SIDE_CM: 'مقاس المكعب (سم)',
  SEVEN_DAY_MIN_RATIO: 'أقل نسبة لمتوسط 7 أيام من الإجهاد',
  INDIVIDUAL_MIN_RATIO: 'أقل نسبة لمكعب 28 يوم من الإجهاد (راجعها مع الكود)',
  SPREAD_MAX: 'أقصى تشتت بين المكعبات',
  OVERDESIGN_RATIO: 'متوسط 28 يوم أعلى من كده = ملاحظة أسمنت زيادة',
  SLUMP_GAIN_MAX: 'الهبوط زاد في الموقع عن الخروج أكتر من كده (من غير إضافات) = احتمال مية',
  SLUMP_LOSS_MAX: 'الهبوط قل في الموقع عن الخروج أكتر من كده = تنبيه',
  WATER_MAX_DELTA: 'المية زادت عن الخلطة الثابتة أكتر من كده (لتر/م³) = تنبيه',
  COUNT_DIFF_PCT: 'فرق الجرد اليومي بين الدفتري والفعلي أكتر من النسبة دي (%) = علامة حمرا في التقرير',
  SILO_WARN_TONS: 'لما الباقي من الأسمنت الحالي في السايلو يقل عن كده (طن) وبعده نوع/مصنع تاني = تنبيه'
};

var SH = {
  LIMITS: 'الحدود', CLIENTS: 'العملاء', USERS: 'الفنيين', SUBS: 'التقارير',
  POURS: 'الصب', EVENTS: 'الأحداث', CUBES: 'التكسير', ALERTS: 'التنبيهات', APPUSERS: 'أكواد التطبيق', DISPATCH: 'خروج العربيات', MIXES: 'الخلطات', PROD: 'مراقبة الإنتاج', SILO: 'السايلوهات', LISTS: 'القوايم', ADMT: 'الإضافات', ADM: 'حركة الإضافات', ACT: 'سجل النشاط', BAK: 'نسخ الصبات'
};
var HEADERS = {};
var PROD_COLS_HDR = ['id', 'التاريخ', 'الوقت', 'العميل', 'الموقع', 'كود الخلطة', 'الإجهاد', 'نوع الأسمنت', 'الخزان', 'المصدر', 'الأسمنت', 'الرمل', 'سن 1', 'سن 2', 'المياه', 'نوع الإضافة', 'كمية الإضافة', 'فني الموقع', 'عينات محطة', 'عينات موقع', 'ملاحظات', 'رقم التعديل', 'المشرف', 'مرجع', 'اتسجل'];
HEADERS[SH.CLIENTS] = ['العملاء (كل عميل في سطر)', 'المواقع (كل موقع في سطر)'];
HEADERS[SH.USERS] = ['رقم تليجرام', 'الاسم', 'اليوزر', 'الحالة', 'الدور', 'تاريخ التسجيل'];
HEADERS[SH.APPUSERS] = ['الاسم', 'الكود (أرقام يختارها المدير)', 'الحالة (فعال / موقوف)', 'الدور (فني / مشرف)'];
HEADERS['الخلطات'] = ['كود الخلطة (زي 300/400)', 'الإجهاد', 'الأسمنت كجم', 'الرمل', 'سن 1', 'سن 2', 'المياه لتر', 'نوع الإضافة', 'الإضافة كجم', 'نوع الأسمنت'];
HEADERS['مراقبة الإنتاج'] = PROD_COLS_HDR;
HEADERS['الإضافات'] = ['نوع الإضافة', 'الكثافة (كجم/لتر)', 'ملاحظات'];
HEADERS['حركة الإضافات'] = ['id', 'التاريخ', 'الوقت', 'نوع الإضافة', 'الحركة (توريد / جرد)', 'الكمية', 'الوحدة (كجم / لتر)', 'المشرف', 'ملاحظات', 'اتسجل'];
HEADERS['نسخ الصبات'] = ['الوقت', 'رقم الصبة', 'مين', 'السبب', 'البيانات القديمة (JSON)'];
HEADERS['سجل النشاط'] = ['الوقت', 'التاريخ', 'الساعة', 'مين', 'الدور', 'العملية', 'التفاصيل', 'مرجع'];
HEADERS['القوايم'] = ['رقم العربية', 'السائق', 'المضخات', 'المشغلين', 'الإجهاد (زيادة على الخلطات)', 'الأسمنت (زيادة على الخلطات)'];
HEADERS['السايلوهات'] = ['id', 'التاريخ', 'الوقت', 'السايلو', 'الحركة (استلام / جرد)', 'نوع الأسمنت', 'المصنع', 'الكمية طن', 'رقم البوليصة', 'المشرف', 'ملاحظات', 'اتسجل'];
HEADERS['خروج العربيات'] = ['id', 'التاريخ', 'وقت الخروج', 'العميل', 'الموقع', 'العربية', 'السائق', 'الكمية م³', 'الرتبة', 'رقم البون', 'المشرف', 'الحالة', 'رقم التقرير', 'وقت الوصول', 'اتسجل', 'ملاحظة', 'هبوط الخروج', 'الحرارة', 'العينات', 'فني الموقع', 'ملاحظات المشرف', 'السايلو', 'كجم أسمنت/م³', 'الأسمنت (محسوب)', 'إضافة المحطة (نوع)', 'إضافة المحطة كجم/م³', 'إضافة للموقع (نوع)', 'إضافة للموقع لتر', 'الصب (بفني / بدون فني)', 'طريقة الصب', 'المضخة'];
HEADERS[SH.SUBS] = ['رقم', 'التاريخ', 'الفني', 'النوع', 'العميل', 'الحالة', 'الصورة', 'رقم الشات', 'file_id', 'البيانات'];
HEADERS[SH.POURS] = ['رقم التقرير', 'تاريخ الصب', 'العميل', 'الموقع', 'الإجهاد', 'الأسمنت', 'العنصر', 'الفني', 'م',
  'العربية', 'السائق', 'الكمية م³', 'خروج', 'وصول', 'بداية', 'نهاية', 'سفر (د)', 'انتظار (د)', 'تفريغ (د)',
  'إجمالي (د)', 'الهبوط', 'إضافات لتر', 'اتحولت', 'هبوط الخروج'];
HEADERS[SH.EVENTS] = ['رقم التقرير', 'التاريخ', 'العميل', 'الحدث', 'من', 'إلى', 'المدة (د)', 'السبب', 'النص'];
HEADERS[SH.CUBES] = ['رقم التقرير', 'تاريخ التكسير', 'الموقع', 'الإجهاد', 'الأسمنت', 'نوع الأسمنت', 'الإضافة',
  'تاريخ الصب', 'العمر', 'أخد العينة', 'الأحمال kN', 'المقاومات كجم/سم²', 'المتوسط', '% من الإجهاد', 'التشتت %'];
HEADERS[SH.ALERTS] = ['رقم التقرير', 'التاريخ', 'العميل', 'النوع', 'المستوى', 'المسؤولية', 'التنبيه'];

var LEVEL_ICON = { red: '🔴', yellow: '🟡', info: 'ℹ️' };
var LEVEL_AR = { red: 'أحمر', yellow: 'أصفر', info: 'معلومة' };
var KGF = 9.80665;
var MAX_MSG = 3900;

// ======================= قراءة الحدود =======================
var _cfg = null;
function CFG() {
  if (_cfg) return _cfg;
  _cfg = {};
  for (var k in DEFAULTS) _cfg[k] = DEFAULTS[k];
  if (typeof SpreadsheetApp !== 'undefined') {
    var sh = ss_().getSheetByName(SH.LIMITS);
    if (sh && sh.getLastRow() > 1) {
      sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) {
        if (r[0] in DEFAULTS) _cfg[r[0]] = r[2] instanceof Date ? cellNum_(r[2]) : r[2];
      });
    }
  }
  for (var k2 in _cfg) {
    if (k2 === 'MODEL') continue;
    _cfg[k2] = (_cfg[k2] === '' || _cfg[k2] === null) ? null : Number(_cfg[k2]);
  }
  return _cfg;
}

// ======================= أدوات الوقت =======================
function toMin(t) {
  if (t === null || t === undefined || t === '') return null;
  t = String(t).trim().replace(/[.٫]/g, ':');
  var m = t.match(/^(\d{1,2}):(\d{1,2})/);
  if (!m) return null;
  var h = +m[1], mi = +m[2];
  if (h > 24 || mi > 59) return null;
  return (h % 24) * 60 + mi;
}

/** يختار أقرب وقت بعد ref. الأوقات 0:00-12:59 ممكن تبقى صبح أو ليل فنزود 12 ساعة لحد ما تيجي بعد ref. */
function unwrap(t, ref, slack) {
  if (t === null) return null;
  if (ref === null || ref === undefined) return t;
  var step = t < 13 * 60 ? 720 : 1440, k = 0;
  while (t + k * step < ref - slack) k++;
  return t + k * step;
}

function fmt(m) {
  if (m === null || m === undefined) return '؟';
  m = ((Math.round(m) % 1440) + 1440) % 1440;
  return pad2(Math.floor(m / 60)) + ':' + pad2(m % 60);
}
function pad2(n) { return (n < 10 ? '0' : '') + n; }
function nz(v) { return v !== null && v !== undefined && v !== ''; }

// ======================= قواعد السايت شيت =======================
function normalizeRows(rows) {
  // اليوم بيتحسب من الوصول (العربيات مترتبة بالوصول) مش من الخروج:
  // عربية بالليل اتكتبت متأخر بخروج 01:37 كانت بتزق كل اللي بعدها ليوم تاني (وقفة 1580 دقيقة)
  var out = [], prevRef = null;
  (rows || []).forEach(function (r) {
    var exR = toMin(r.exit), ar = unwrap(toMin(r.arrival), prevRef, 90), ex;
    if (ar !== null && exR !== null) {
      var df = (((ar - exR) % 1440) + 1440) % 1440;
      ex = df > 1380 ? ar + (1440 - df) : ar - df;   // خروج بعد الوصول بشوية = غلط كتابة، يفضل نفس اليوم
    } else ex = unwrap(exR, prevRef, 150);
    var st = unwrap(toMin(r.start), ar !== null ? ar : ex, 30);
    var en = unwrap(toMin(r.end), st !== null ? st : ar, 5);
    var ref = ar !== null ? ar : (st !== null ? st : ex);
    if (ref !== null) prevRef = ref;
    var d = JSON.parse(JSON.stringify(r));
    d._exit = ex; d._arr = ar; d._start = st; d._end = en;
    d.travel = (ar !== null && ex !== null) ? ar - ex : null;
    d.wait = (st !== null && ar !== null) ? st - ar : null;
    d.pour = (en !== null && st !== null) ? en - st : null;
    d.total = (en !== null && ex !== null) ? en - ex : null;
    out.push(d);
  });
  return out;
}

/** قراءة الصورة ساعات بتطلع السنة غلط (2023 بدل 2026): نختار السنة اللي تخلي التاريخ أقرب للنهارده */
function fixYear_(ds) {
  var m = String(ds).match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (!m) return ds;
  var now = new Date(), y = now.getFullYear(), best = null;
  [y - 1, y, y + 1].forEach(function (yy) {
    var t = new Date(yy, +m[2] - 1, +m[3]), d = Math.abs(t - now);
    if (best === null || d < best.d) best = { d: d, y: yy };
  });
  return Math.abs(+m[1] - best.y) >= 1 ? best.y + '-' + pad2(+m[2]) + '-' + pad2(+m[3]) : ds;
}

function who_(r) { return 'عربية ' + (r.truck || '؟') + (r.driver ? ' (' + r.driver + ')' : ''); }

function siteSheetAlerts(data) {
  var C = CFG(), A = [];
  function add(level, owner, text) { A.push({ level: level, owner: owner, text: text }); }
  var rows = normalizeRows(data.rows);
  var poured = rows.filter(function (r) { return r._start !== null && r._end !== null && !r.diverted; });

  rows.forEach(function (r) {
    var w = who_(r);
    if (r.arrAt && r.arrival) {   // الوصول اتكتب بالإيد متأخر
      var at = toMin(Utilities.formatDate(new Date(+r.arrAt), 'Africa/Cairo', 'HH:mm')), am = toMin(r.arrival);
      if (at !== null && am !== null) { var lt = (at - am + 1440) % 1440; if (lt > 45) add('yellow', 'تسجيل', w + ': وصولها ' + r.arrival + ' بس اتكتب في التطبيق ' + fmt(at) + ' (متأخر ' + lt + ' دقيقة) — مش متسجلة أول بأول.'); }
    }
    if (r.diverted) { add('yellow', 'موقع', w + ' اتحولت/رجعت ومتصبتش (' + (r.qty_m3 || '؟') + ' م³).'); return; }
    // وقت خروج بعد الوصول (غالباً «الآن» اتداس على الخروج بالغلط) = غلط بيانات مش تأخير محطة
    if ((r.travel !== null && r.travel > 600) || (r.total !== null && r.total > 720)) {
      add('info', 'بيانات', w + ': الأوقات مش منطقية (خروج ' + fmt(r._exit) + ' والوصول ' + fmt(r._arr) + ') — غالباً وقت الخروج غلط، راجعه.');
      r.total = r.travel = null;
    }
    if (r.total !== null) {
      if (r.total > C.TOTAL_RED_MIN) add('red', 'محطة', w + ': ' + r.total + ' دقيقة من الخروج لنهاية الصب (الحد ' + C.TOTAL_RED_MIN + ').');
      else if (r.total > C.TOTAL_YELLOW_MIN) add('yellow', 'محطة', w + ': ' + r.total + ' دقيقة من الخروج لنهاية الصب.');
    }
    if (r.travel !== null) {
      if (r.travel < C.TRAVEL_SUSPICIOUS_MIN) add('yellow', 'بيانات', w + ': السفر ' + r.travel + ' دقيقة بس (' + fmt(r._exit) + ' ← ' + fmt(r._arr) + ') — غالباً رقم غلط.');
      else if (r.travel > C.TRAVEL_SLOW_MIN) add(r.breakdown ? 'info' : 'yellow', 'محطة', w + ': السفر خد ' + r.travel + ' دقيقة' + (r.breakdown ? ' (عطلت/غرزت في الطريق: ' + r.breakdown + ')' : '') + '.');
    }
    var q = Number(r.qty_m3);
    if (q > 12) add('red', 'بيانات', w + ': الكمية ' + q + ' م³ لعربية واحدة — غالباً اتكتب الإجمالي التراكمي بدل كمية العربية (9 مثلاً). صححها.');
    if (r.wait !== null && r.wait < -5) add('yellow', 'بيانات', w + ': بداية الصب ' + fmt(r._start) + ' قبل الوصول ' + fmt(r._arr) + ' — واحد من الوقتين غلط.');
    if (r.wait !== null && r.wait >= C.SITE_WAIT_MIN)
      add('yellow', 'موقع', w + ': استنت في الموقع ' + r.wait + ' دقيقة قبل الصب (' + fmt(r._arr) + ' ← ' + fmt(r._start) + ').');
    if (r.pour !== null && r.qty_m3 && r.pour > C.SLOW_POUR_MIN_PER_M3 * Number(r.qty_m3))
      add('yellow', 'بيانات', w + ': التفريغ خد ' + r.pour + ' دقيقة لـ' + r.qty_m3 + ' م³ (بطيء — اسأل السبب).');
    var es = Number(r.exit_slump), ss = Number(r.slump);
    if (nz(r.exit_slump) && nz(r.slump) && !isNaN(es) && !isNaN(ss)) {
      if (ss - es > C.SLUMP_GAIN_MAX && !r.additive_l)
        add('red', 'موقع', w + ': الهبوط زاد من ' + es + ' (خروج) لـ ' + ss + ' (موقع) من غير إضافات متسجلة — احتمال مية اتضافت.');
      else if (es - ss > C.SLUMP_LOSS_MAX)
        add('yellow', 'محطة', w + ': الهبوط قل من ' + es + ' (خروج) لـ ' + ss + ' (موقع).');
    }
    if (nz(r.slump) && ((C.SLUMP_MIN !== null && r.slump < C.SLUMP_MIN) || (C.SLUMP_MAX !== null && r.slump > C.SLUMP_MAX)))
      add('yellow', 'محطة', w + ': الهبوط ' + r.slump + ' برة المسموح.');
    if (r.additive_l && C.MAX_SITE_ADDITIVE_L !== null && r.additive_l > C.MAX_SITE_ADDITIVE_L)
      add('red', 'محطة', w + ': اتضاف ' + r.additive_l + ' لتر في الموقع (الحد ' + C.MAX_SITE_ADDITIVE_L + ').');
  });

  var addRows = rows.filter(function (r) { return r.additive_l; });
  if (addRows.length) {
    var tot = addRows.reduce(function (s, r) { return s + Number(r.additive_l); }, 0);
    add('info', 'محطة', 'إضافات في الموقع: ' + addRows.length + ' عربية من ' + rows.length + ' (إجمالي ' + tot + ' لتر).');
  }

  // الوقفات
  var sorted = poured.slice().sort(function (a, b) { return a._start - b._start; });
  var stops = 0, lastEnd = null, lastIdx = -1;
  var moves = (data.events || []).filter(function (e) { return e.type === 'element_move' || (e.type === 'pump_move' && e.element); });
  sorted.forEach(function (r) {
    var idx = rows.indexOf(r) + 1;
    if (lastEnd !== null) {
      var gap = r._start - lastEnd;
      var moved = moves.some(function (m) { return +m.after_row >= lastIdx && +m.after_row < idx; });
      if (gap >= C.STOP_YELLOW_MIN) {
        stops++;
        if (moved) add('yellow', 'موقع', 'وقفة ' + gap + ' دقيقة (' + fmt(lastEnd) + ' ← ' + fmt(r._start) + ') — قبلها نقل لعنصر تاني، اتأكد إن الصب رجع لنفس العنصر ولا لأ.');
        else if (gap >= C.STOP_RED_MIN) add('red', 'موقع', 'وقفة ' + gap + ' دقيقة في الصب (' + fmt(lastEnd) + ' ← ' + fmt(r._start) + '). لو نفس العنصر: احتمال فاصل صب بارد — بلّغ المهندس دلوقتي.');
        else add('yellow', 'موقع', 'وقفة ' + gap + ' دقيقة (' + fmt(lastEnd) + ' ← ' + fmt(r._start) + ').');
      }
    }
    if (lastEnd === null || r._end > lastEnd) { lastEnd = r._end; lastIdx = idx; }
  });
  var spl = splitPour(data), ek = Object.keys(spl.totals);
  if (ek.length > 1 || spl.out) add('info', 'موقع', 'التوزيع: ' + ek.map(function (k) { return k + ' ' + spl.totals[k] + ' م³'; }).join('، ') + (spl.out ? '، وراح لعميل تاني ' + spl.out + ' م³' : '') + '.');

  // الأحداث
  var events = data.events || [];
  events.forEach(function (e) {
    var f = toMin(e.from), t = toMin(e.to), ref = null, idx = e.after_row;
    if (idx && idx >= 1 && idx <= rows.length) {
      var rr = rows[idx - 1];
      ref = rr._end !== null ? rr._end : (rr._start !== null ? rr._start : rr._exit);
    }
    if (ref === null && sorted.length) ref = sorted[0]._start;
    f = unwrap(f, ref, 120);
    t = unwrap(t, f !== null ? f : ref, 5);
    if (f !== null && t !== null) {
      e._dur = t - f;
      // نقل المضخة وفيه «الباقي اتنقل على …»: العربية بتكمّل صب في العنصر الجديد بعد النقل، فالتداخل طبيعي
      var withRest = e.type === 'pump_move' && events.some(function (x) {
        if (x === e || x.type !== 'element_move') return false;
        var xf = toMin(x.from);
        return (+x.after_row || 0) === (+e.after_row || 0) || (xf !== null && f !== null && Math.min(Math.abs(xf - f), 1440 - Math.abs(xf - f)) <= 20);
      });
      for (var i = 0; i < sorted.length && !withRest; i++) {
        var r = sorted[i], ov = Math.min(t, r._end) - Math.max(f, r._start);
        if (ov > 5) {
          add('yellow', 'بيانات', (e.type_ar || 'حدث') + ' (' + fmt(f) + ' ← ' + fmt(t) + ') متداخل مع صب ' + who_(r) +
            ' (' + fmt(r._start) + ' ← ' + fmt(r._end) + ') — واحد من الوقتين غلط.');
          break;
        }
      }
    }
  });

  var ft = data.footer || {};
  if (ft.vibrator === 'poor' || ft.vibrator === 'not_done')
    add('red', 'موقع', 'الهزاز: ' + (ft.vibrator === 'poor' ? 'مستخدمش بصورة جيدة' : 'مستخدمش') + '.');
  var diverted = rows.some(function (r) { return r.diverted; });
  if ((events.length || stops || diverted) && ft.problems_reported === false)
    add('red', 'بيانات', 'الشيت مكتوب فيه «مفيش مشاكل» رغم إن فيه وقفات/أحداث — ده يضعف موقفنا لو حصل خلاف. لازم الفني يكتب المشكلة وسببها.');
  if (diverted && !ft.returned_concrete) add('yellow', 'بيانات', 'فيه عربية اتحولت بس خانة «خرسانة تم ارتجاعها» فاضية.');
  if (ft.qc_engineer_signed === false) add('info', 'جودة', 'خانة مهندس الجودة مش متوقعة.');
  if (rows.length > 1 && rows.slice(1).every(function (r) { return !nz(r.temp) || r.temp === '-'; }))
    add('info', 'بيانات', 'الحرارة مش متسجلة كرقم.');
  return { alerts: A, rows: rows };
}

// ======================= قواعد التكسير =======================
function knToKg(kn) { var s = CFG().CUBE_SIDE_CM; return Number(kn) * 1000 / KGF / (s * s); }

function parseDate_(s) {
  if (!s) return null;
  var m = String(s).match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
  if (m) return Date.UTC(+m[1], +m[2] - 1, +m[3]);
  m = String(s).match(/^(\d{1,2})[\/-](\d{1,2})[\/-](\d{4})/);
  if (m) return Date.UTC(+m[3], +m[2] - 1, +m[1]);
  return null;
}

function cubeCalc(e) {
  var loads = (e.loads_kn || []).filter(function (x) { return typeof x === 'number' && x > 0; });
  var st = loads.map(knToKg);
  var avg = st.length ? st.reduce(function (a, b) { return a + b; }, 0) / st.length : null;
  var g = e.grade_strength;
  return {
    strengths: st.map(Math.round),
    avg: avg ? Math.round(avg) : null,
    pct: avg && g ? Math.round(100 * avg / g) : null,
    spread: st.length >= 2 && avg ? (Math.max.apply(null, st) - Math.min.apply(null, st)) / avg : null,
    min: st.length ? Math.min.apply(null, st) : null
  };
}

function cubeAlerts(data) {
  var C = CFG(), A = [], out = [];
  function add(level, owner, text) { A.push({ level: level, owner: owner, text: text }); }
  var testDay = parseDate_(data.test_date);
  (data.entries || []).forEach(function (e) {
    var c = cubeCalc(e), x = {};
    for (var k in e) x[k] = e[k];
    for (var k2 in c) x[k2] = c[k2];
    out.push(x);
    var g = e.grade_strength, age = e.age_days;
    var name = (e.site || '؟') + ' ' + (g || '؟') + '/' + (e.cement_content || '؟') + ' (' + (age || '؟') + ' يوم)';
    if (c.avg === null || !g) { add('yellow', 'بيانات', name + ': مقدرتش أحسب (أحمال أو رتبة ناقصة).'); return; }
    if (age && age >= 28) {
      if (c.avg < g) add('red', 'جودة', name + ': المتوسط ' + c.avg + ' أقل من ' + g + ' — واقع.');
      if (c.min < C.INDIVIDUAL_MIN_RATIO * g) add('red', 'جودة', name + ': مكعب ' + Math.round(c.min) + ' أقل من ' + Math.round(C.INDIVIDUAL_MIN_RATIO * 100) + '% من الإجهاد.');
      if (c.avg > C.OVERDESIGN_RATIO * g) add('info', 'جودة', name + ': المتوسط ' + c.avg + ' = ' + c.pct + '% من المطلوب (ممكن أسمنت زيادة).');
    } else if (age && age <= 7) {
      if (c.avg < C.SEVEN_DAY_MIN_RATIO * g) add('yellow', 'جودة', name + ': 7 أيام ' + c.avg + ' = ' + c.pct + '% بس — مؤشر إن الـ28 ممكن تقع.');
    }
    if (c.spread !== null && c.spread > C.SPREAD_MAX)
      add('yellow', 'جودة', name + ': تشتت ' + Math.round(c.spread * 100) + '% بين المكعبات (' + c.strengths.join(' - ') + ').');
    if (!e.admixture) add('yellow', 'بيانات', name + ': نوع الإضافة مش مكتوب.');
    var cd = parseDate_(e.cast_date);
    if (cd !== null && testDay !== null && age) {
      var real = Math.round((testDay - cd) / 86400000);
      if (Math.abs(real - age) > 1) add('yellow', 'بيانات', name + ': من الصب للتكسير ' + real + ' يوم مش ' + age + '.');
    }
  });
  return { alerts: A, entries: out };
}

/** توزيع كل عربية على العناصر.
 *  «نقل لعنصر تاني» بعد عربية i بكمية q: آخر q م³ من العربية دي راحت للعنصر الجديد، والعربيات اللي بعدها بتصب فيه.
 *  «الباقي لعميل تاني»: آخر q م³ من العربية راحت برة الصبة (مش بتتحسب على أي عنصر). */
function splitPour(d) {
  var h = d.header || {}, rows = d.rows || [], ev = d.events || [], curEl = h.element || '؟', per = [], tot = {}, out = 0;
  rows.forEach(function (r, i) {
    var parts = [], q = Number(r.qty_m3) || 0, mine = ev.filter(function (e) { return +e.after_row === i + 1 && (e.type === 'element_move' || e.type === 'leftover'); });
    if (r.diverted) { per.push({ parts: [], out: 0 }); return; }
    var leftover = 0, moved = [];
    mine.forEach(function (e) { var m = Math.min(Number(e.qty_m3) || 0, q); if (e.type === 'leftover') leftover += m; else moved.push({ el: e.element, q: m }); });
    var rest = q - leftover - moved.reduce(function (s, x) { return s + x.q; }, 0);
    if (rest < 0) rest = 0;
    parts.push({ el: curEl, q: rest });
    moved.forEach(function (x) { parts.push({ el: x.el, q: x.q }); });
    mine.forEach(function (e) { if (e.type === 'element_move' && e.element) curEl = e.element; });
    ev.forEach(function (e) { if (e.type === 'pump_move' && e.element && +e.after_row === i + 1) curEl = e.element; });
    if (r.end) { parts.forEach(function (p) { if (p.q) tot[p.el] = (tot[p.el] || 0) + p.q; }); out += leftover; }
    per.push({ parts: parts, out: leftover });
  });
  return { per: per, totals: tot, out: out };
}

function formatAlerts(alerts) {
  if (!alerts.length) return '✅ مفيش ملاحظات.';
  var order = { red: 0, yellow: 1, info: 2 };
  return alerts.slice().sort(function (a, b) { return order[a.level] - order[b.level]; })
    .map(function (a) { return LEVEL_ICON[a.level] + ' [' + a.owner + '] ' + a.text; }).join('\n');
}

// ======================= تعليمات Claude =======================
var COMMON_PROMPT = [
  'أنت بتقرأ أوراق جودة مكتوبة بخط اليد من محطة خرسانة جاهزة في مصر (إيجي مكس).',
  'قواعد صارمة:',
  '- اكتب اللي مكتوب بس. ممنوع التخمين. أي رقم مش واضح: حط أحسن قراية ليك وضيفه في uncertain مع السبب، ولو مش مقروء خالص حطه null.',
  '- الأرقام المشطوب عليها: خد الرقم الأخير المكتوب فوقها وضيفها في uncertain.',
  '- الأوقات بصيغة HH:MM زي ما هي مكتوبة (ممكن 1:05 تبقى بعد نص الليل، سيبها 1:05).',
  '- لو اسم موقع/عميل قريب من اسم في القائمة المعروفة، استخدم الاسم اللي في القائمة بالظبط.'
].join('\n');

var SITE_PROMPT = COMMON_PROMPT + '\n\n' + [
  'دي ورقة «متابعة الصب بالموقع - Site Sheet».',
  'فوق: اسم العميل، عنوان الموقع، الإجهاد المطلوب (مكتوب زي 300/400: الرقم الأصغر = الإجهاد كجم/سم²، الأكبر = محتوى الأسمنت كجم/م³)، الكمية المطلوبة، العنصر المصبوب، طريقة الصب (مضخة/مزراب ورقمها)، المشغل، التاريخ.',
  'الجدول من اليمين للشمال: الكمية (م³) | وقت الخروج | ميعاد الوصول | بداية الصب | نهاية الصب | معدل الهبوط | الحرارة | إضافات باللتر | العربية | السائق | ملاحظات.',
  '- T12 / T118 = رقم العربية.',
  '- الأرقام ممكن تبقى مكتوبة بالهندي (٠١٢٣٤٥٦٧٨٩) أو بالإنجليزي. خلي بالك: ٩ (تسعة) بتتكتب شبه 9 أو q، و٣ (تلاتة) ليها سنّتين فوق، و٤ (أربعة) شبه 4 مقلوبة. متخلطش بين ٩ و٣.',
  '- الكمية في العربية غالباً من 3 لـ12 م³، والأشهر 9. لو قريت رقم غريب ارجع بص تاني.',
  '- في كل سطر الأوقات لازم تبقى بالترتيب: خروج ≤ وصول ≤ بداية ≤ نهاية (إلا لو عدّى نص الليل). السفر عادةً 15-60 دقيقة، والتفريغ 10-40 دقيقة. لو قرايتك مخالفة للترتيب ده، بص على الرقم تاني؛ ولو لسه مش متأكد حط أحسن قراية وضيفه في uncertain.',
  '- اقرأ كل سطر لوحده من أوله لآخره (من اليمين للشمال) ومتنقلش رقم من سطر للي تحته أو فوقه.',
  '- «4-L» أو «4 L» = 4 لتر إضافات اتضافت في الموقع. «-» أو «~» = مفيش.',
  '- الحرارة غالباً «مقبولة» أو فاضية؛ حط الرقم لو مكتوب، وإلا حط النص.',
  '- سطور مكتوبة بعرض الجدول = أحداث (events) مش عربيات: نقل المضخة (غالباً مكتوب «من .. إلى ..»)، غسيل المضخة، وقفة، تحويل عربية لموقع تاني. after_row = رقم آخر عربية قبل الحدث (ترقيم rows من 1).',
  '- عربية متصبتش (اتحولت/رجعت/أوقات الصب فاضية مع ملاحظة تحويل): diverted=true.',
  'تحت: استخدام الهزاز (تم/لم يتم/ليس بصورة جيدة/أخرى - شوف العلامة ✓ فين)، خرسانة تم ارتجاعها، الكمية التقديرية للهالك، أي مشاكل حدثت بالموقع (عليها ✗ أو فاضية = problems_reported false)، توقيع مهندس الجودة، اسم الفني.'
].join('\n');

var CUBE_PROMPT = COMMON_PROMPT + '\n\n' + [
  'دي صفحة من أجندة نتايج تكسير المكعبات. تاريخ الصفحة مطبوع فوق (ده تاريخ التكسير).',
  'كل بلوك:',
  '- سطر أول: اسم الموقع/العميل، الرتبة مكتوبة كسر زي 200/300 (فوق = الإجهاد كجم/سم²، تحت = محتوى الأسمنت)، نوع الأسمنت (OPC أو غيره)، نوع الإضافة (رقم زي 1064)، تاريخ الصب (زي 18/10 أو 11-10 = يوم 10 شهر 11)، العمر (7 أيام / 28 يوم)، واسم الفني اللي أخد العينة (كلمة بعد العمر، زي «مبروك»).',
  '- الأرقام ممكن تبقى بالهندي (٠١٢٣٤٥٦٧٨٩) أو بالإنجليزي؛ متخلطش بين ٩ و٣ و٤.',
  '- سطر تاني (أو أكتر): أحمال الكسر بالكيلونيوتن، 3 أرقام لكل عينة مفصولة بشرطة. لو فيه 6 أرقام اعملهم entry منفصل لكل 3.',
  '- لو الإضافة مش مكتوبة في السطر: admixture=null (متنقلهاش من السطر اللي فوقه).',
  '- التاريخ: اكتبه YYYY-MM-DD واستنتج السنة من تاريخ الصفحة.'
].join('\n');

var CORRECTION_PROMPT = 'عندك بيانات اتقرت من ورقة (JSON) وفني الجودة بعت تصحيح بالعربي. طبّق التصحيح بالظبط، وشيل من uncertain أي حاجة اتصححت أو اتأكدت. متغيرش أي حاجة تانية. رجّع البيانات كاملة بعد التعديل.';

var S_ = { type: ['string', 'null'] }, N_ = { type: ['number', 'null'] };
var UNC = { type: 'array', description: 'كل حاجة مش متأكد منها', items: { type: 'object', properties: {
  where: { type: 'string', description: 'مثلاً: عربية 7 - وقت الخروج' }, read_as: { type: 'string' }, reason: { type: 'string' },
  row: { type: ['integer', 'null'], description: 'رقم العربية/العينة (من 1) لو الشك في سطر معين' },
  field: { type: ['string', 'null'], description: 'اسم الخانة بالإنجليزي زي exit, arrival, start, end, qty_m3, slump, additive_l, truck, loads_kn, cast_date' } },
  required: ['where', 'reason'] } };

var SITE_TOOL = { name: 'save_site_sheet', description: 'يحفظ بيانات السايت شيت.', input_schema: {
  type: 'object', required: ['header', 'rows', 'events', 'footer', 'uncertain'], properties: {
    header: { type: 'object', properties: { client: S_, site: S_, grade_strength: N_, cement_content: N_, qty_required_m3: N_,
      element: S_, pour_method: S_, pump_id: S_, operator: S_, date: { type: ['string', 'null'], description: 'YYYY-MM-DD أول تاريخ مكتوب' }, technician: S_ } },
    rows: { type: 'array', items: { type: 'object', properties: { qty_m3: N_, exit: S_, arrival: S_, start: S_, end: S_, slump: N_,
      temp: S_, additive_l: N_, truck: S_, driver: S_, note: S_, diverted: { type: 'boolean' } } } },
    events: { type: 'array', items: { type: 'object', required: ['type', 'text'], properties: {
      type: { type: 'string', enum: ['pump_move', 'pump_wash', 'stop', 'diverted', 'other'] },
      type_ar: { type: 'string', description: 'وصف قصير بالعربي: نقل المضخة / غسيل المضخة ...' },
      text: { type: 'string' }, from: S_, to: S_, after_row: { type: ['integer', 'null'] }, cause: S_ } } },
    footer: { type: 'object', properties: { vibrator: { type: ['string', 'null'], enum: ['done', 'not_done', 'poor', 'other', null] },
      returned_concrete: S_, waste_estimate: S_, problems_reported: { type: ['boolean', 'null'] }, problems_text: S_,
      qc_engineer_signed: { type: ['boolean', 'null'] } } },
    uncertain: UNC } } };

var CUBE_TOOL = { name: 'save_cube_page', description: 'يحفظ نتايج التكسير من صفحة الأجندة.', input_schema: {
  type: 'object', required: ['test_date', 'entries', 'uncertain'], properties: {
    test_date: { type: ['string', 'null'], description: 'تاريخ الصفحة YYYY-MM-DD' },
    entries: { type: 'array', items: { type: 'object', properties: { site: S_, grade_strength: N_, cement_content: N_,
      cement_type: S_, admixture: S_, cast_date: S_, age_days: { type: ['integer', 'null'] }, sampled_by: S_,
      loads_kn: { type: 'array', items: { type: 'number' } } } } },
    uncertain: UNC } } };

function kindSpec_(kind) { return kind === 'site' ? { prompt: SITE_PROMPT, tool: SITE_TOOL } : { prompt: CUBE_PROMPT, tool: CUBE_TOOL }; }

function callClaude_(system, tool, content) { return callClaudeTools_(system, [tool], { type: 'tool', name: tool.name }, content).input; }

function isGemini_() { return /^gemini/i.test(String(CFG().MODEL || DEFAULTS.MODEL)); }

function callClaudeTools_(system, tools, choice, content) {
  if (isGemini_()) return callGemini_(system, tools, content);
  var key = prop_('ANTHROPIC_API_KEY');
  var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': key, 'anthropic-version': '2023-06-01' },
    payload: JSON.stringify({ model: CFG().MODEL || DEFAULTS.MODEL, max_tokens: 8000, system: system + '\n\nمهم: لازم ترد باستدعاء أداة واحدة بس من الأدوات المتاحة، ومن غير أي كلام تاني.', tools: tools,
      tool_choice: { type: 'auto' }, messages: [{ role: 'user', content: content }] })
  });
  var code = res.getResponseCode(), body = JSON.parse(res.getContentText());
  if (code !== 200) throw new Error('Claude ' + code + ': ' + (body.error && body.error.message || res.getContentText()).slice(0, 300));
  for (var i = 0; i < body.content.length; i++) if (body.content[i].type === 'tool_use') return { name: body.content[i].name, input: body.content[i].input };
  // احتياطي: لو رجع JSON كنص بدل الأداة
  var txt = body.content.filter(function (c) { return c.type === 'text'; }).map(function (c) { return c.text; }).join('\n');
  var a = txt.indexOf('{'), b = txt.lastIndexOf('}');
  if (a >= 0 && b > a) {
    try {
      var obj = JSON.parse(txt.slice(a, b + 1));
      return { name: obj.entries ? 'save_cube_page' : (obj.rows ? 'save_site_sheet' : tools[0].name), input: obj };
    } catch (e) {}
  }
  throw new Error('Claude مرجعش بيانات: ' + txt.slice(0, 200));
}

/** نفس فكرة Claude بس بـ Gemini: بنطلب JSON فيه اسم الأداة والبيانات. */
function callGemini_(system, tools, content) {
  var key = prop_('GEMINI_API_KEY');
  if (!key) throw new Error('مفيش مفتاح Gemini — من قائمة 🤖 البوت اختار «مفتاح Gemini»');
  var parts = [];
  (typeof content === 'string' ? [{ type: 'text', text: content }] : content).forEach(function (c) {
    if (c.type === 'image') parts.push({ inline_data: { mime_type: c.source.media_type, data: c.source.data } });
    else parts.push({ text: c.text });
  });
  var spec = tools.map(function (t) { return '• الأداة «' + t.name + '»: ' + t.description + '\nشكل input:\n' + JSON.stringify(t.input_schema); }).join('\n\n');
  var sys = system + '\n\n=== شكل الرد ===\nرجّع JSON بس (من غير أي كلام تاني) بالشكل ده:\n{"tool": "<اسم الأداة>", "input": { ... }}\nالأدوات المتاحة:\n' + spec;
  var model = String(CFG().MODEL).trim();
  var res = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { 'x-goog-api-key': key },
    payload: JSON.stringify({ systemInstruction: { parts: [{ text: sys }] }, contents: [{ role: 'user', parts: parts }],
      generationConfig: { responseMimeType: 'application/json', temperature: 0, maxOutputTokens: 32768 } })
  });
  var code = res.getResponseCode(), raw = res.getContentText(), body;
  try { body = JSON.parse(raw); } catch (e) { throw new Error('Gemini ' + code + ': ' + raw.slice(0, 200)); }
  if (code !== 200) throw new Error('Gemini ' + code + ': ' + ((body.error && body.error.message) || raw).slice(0, 300));
  var cand = (body.candidates || [])[0];
  if (!cand || !cand.content) throw new Error('Gemini مرجعش رد' + (cand && cand.finishReason ? ' (' + cand.finishReason + ')' : ''));
  var txt = cand.content.parts.filter(function (p) { return p.text && !p.thought; }).map(function (p) { return p.text; }).join('');
  var a = txt.indexOf('{'), b = txt.lastIndexOf('}'), obj;
  try { obj = JSON.parse(txt.slice(a, b + 1)); } catch (e) { throw new Error('Gemini رجع رد مش مفهوم: ' + txt.slice(0, 200)); }
  var names = tools.map(function (t) { return t.name; });
  if (obj.tool && obj.input && names.indexOf(obj.tool) >= 0) return { name: obj.tool, input: obj.input };
  var inp = obj.input || obj;
  return { name: inp.entries ? 'save_cube_page' : (inp.rows ? 'save_site_sheet' : names[0]), input: inp };
}

function extract_(kind, blob) {
  var sp = kindSpec_(kind), names = clients_();
  var mime = blob.getContentType();
  if (['image/jpeg', 'image/png', 'image/webp', 'image/gif'].indexOf(mime) < 0) mime = 'image/jpeg';
  return callClaude_(sp.prompt + '\nالعملاء/المواقع المعروفة: ' + (names.length ? names.join('، ') : '(لسه مفيش)'), sp.tool, [
    { type: 'image', source: { type: 'base64', media_type: mime, data: Utilities.base64Encode(blob.getBytes()) } },
    { type: 'text', text: 'اقرأ الورقة دي واحفظ بياناتها.' }]);
}

/** يقرأ الصورة ويحدد لوحده هي سايت شيت ولا أجندة تكسير. */
function extractAuto_(blob) {
  var names = clients_(), mime = blob.getContentType();
  if (['image/jpeg', 'image/png', 'image/webp', 'image/gif'].indexOf(mime) < 0) mime = 'image/jpeg';
  var sys = 'أول حاجة حدد نوع الورقة:\n' +
    '• ورقة مطبوعة عنوانها «متابعة الصب بالموقع - Site Sheet» فيها جدول عربيات وأوقات ← استخدم save_site_sheet.\n' +
    '• صفحة أجندة/نوتة مكتوب فيها أسماء مواقع ورتب زي 300/400 وتحتها أرقام أحمال كسر ← استخدم save_cube_page.\n\n' +
    '===== لو سايت شيت =====\n' + SITE_PROMPT + '\n\n===== لو أجندة تكسير =====\n' + CUBE_PROMPT +
    '\n\nالعملاء/المواقع المعروفة: ' + (names.length ? names.join('، ') : '(لسه مفيش)');
  var r = callClaudeTools_(sys, [SITE_TOOL, CUBE_TOOL], { type: 'any' }, [
    { type: 'image', source: { type: 'base64', media_type: mime, data: Utilities.base64Encode(blob.getBytes()) } },
    { type: 'text', text: 'اقرأ الورقة دي واحفظ بياناتها بالأداة المناسبة لنوعها.' }]);
  return { kind: r.name === 'save_cube_page' ? 'cube' : 'site', data: r.input };
}

function correct_(kind, data, text) {
  return callClaude_(CORRECTION_PROMPT, kindSpec_(kind).tool,
    'البيانات:\n```json\n' + JSON.stringify(data) + '\n```\n\nالتصحيح من الفني:\n' + text);
}

// ======================= تليجرام =======================
function tg_(method, payload) {
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + prop_('TELEGRAM_BOT_TOKEN') + '/' + method, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(payload || {}), muteHttpExceptions: true });
  var body = JSON.parse(res.getContentText());
  if (!body.ok) console.warn(method + ' failed: ' + res.getContentText());
  return body.result;
}
function send_(chatId, text, kb) {
  var p = { chat_id: chatId, text: String(text).slice(0, MAX_MSG) };
  if (kb) p.reply_markup = { inline_keyboard: kb };
  return tg_('sendMessage', p);
}
function edit_(chatId, msgId, text, kb) {
  var p = { chat_id: chatId, message_id: msgId, text: String(text).slice(0, MAX_MSG) };
  if (kb) p.reply_markup = { inline_keyboard: kb };
  return tg_('editMessageText', p);
}
function btn_(text, data) { return { text: text, callback_data: data }; }

function downloadFile_(fileId) {
  var f = tg_('getFile', { file_id: fileId });
  if (!f || !f.file_path) throw new Error('مقدرتش أنزل الصورة من تليجرام (لو بعتها كملف ممكن تكون كبيرة — ابعتها كصورة).');
  return UrlFetchApp.fetch('https://api.telegram.org/file/bot' + prop_('TELEGRAM_BOT_TOKEN') + '/' + f.file_path).getBlob();
}

// ======================= التخزين في الشيت =======================
function ss_() { return SpreadsheetApp.getActiveSpreadsheet() || SpreadsheetApp.openById(prop_('SHEET_ID')); }
function sheet_(name) { return ss_().getSheetByName(name); }
function prop_(k) { return PropertiesService.getScriptProperties().getProperty(k); }
function setProp_(k, v) { PropertiesService.getScriptProperties().setProperty(k, v); }
function now_() { return new Date(); }

function clients_() {
  var sh = sheet_(SH.CLIENTS), seen = {}, out = [];
  if (!sh || sh.getLastRow() < 2) return [];
  sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) {
    var x = String(r[0]).trim(); if (x && !seen[x]) { seen[x] = 1; out.push(x); }
  });
  return out;
}
/** المواقع: قائمة واحدة لكل العملاء (عمود B) */
function allSites_() {
  var sh = sheet_(SH.CLIENTS), out = [];
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 2, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { var x = String(r[0] || '').trim(); if (x && out.indexOf(x) < 0) out.push(x); });
  return out;
}
function clientSites_() { return { '*': allSites_() }; }

function users_() {
  var sh = sheet_(SH.USERS), out = [];
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(function (r, i) {
    if (r[0]) out.push({ id: String(r[0]), name: r[1], username: r[2], status: r[3], role: r[4], row: i + 2 });
  });
  return out;
}
function user_(id) { id = String(id); return users_().filter(function (u) { return u.id === id; })[0] || null; }
function admins_() { return users_().filter(function (u) { return u.role === 'مدير' && u.status !== 'موقوف'; }).map(function (u) { return u.id; }); }
function isAdmin_(id) { return admins_().indexOf(String(id)) >= 0; }
function isApproved_(id) { var u = user_(id); return !!u && (u.status === 'موافق' || u.role === 'مدير'); }
function addUser_(from, status, role) {
  sheet_(SH.USERS).appendRow(["'" + from.id, nameOf_(from), from.username || '', status, role, now_()]);
}
function setUserStatus_(id, status) { var u = user_(id); if (u) sheet_(SH.USERS).getRange(u.row, 4).setValue(status); }
function nameOf_(f) { return ((f.first_name || '') + ' ' + (f.last_name || '')).trim() || f.username || String(f.id); }

function newSub_(uid, chatId, fileId, uname) {
  var sh = sheet_(SH.SUBS), id = +(prop_('SUB_SEQ') || 0) + 1; // رقم متزايد
  setProp_('SUB_SEQ', String(id));
  sh.appendRow([id, now_(), uname, '', '', 'جديد', '', "'" + chatId, fileId, '']);
  return id;
}
function subRow_(id) {
  var sh = sheet_(SH.SUBS);
  var f = sh.getRange('A:A').createTextFinder(String(id)).matchEntireCell(true).findNext();
  return f ? f.getRow() : null;
}
function getSub_(id) {
  var row = subRow_(id); if (!row) return null;
  var v = sheet_(SH.SUBS).getRange(row, 1, 1, 10).getValues()[0];
  return { id: v[0], date: v[1], user: v[2], kind: v[3] === 'سايت شيت' ? 'site' : (v[3] === 'تكسير' ? 'cube' : ''),
    client: v[4], status: v[5], image: v[6], chatId: String(v[7]), fileId: v[8], data: v[9] ? JSON.parse(v[9]) : null, row: row };
}
function updSub_(id, o) {
  var row = subRow_(id), sh = sheet_(SH.SUBS);
  if ('kind' in o) sh.getRange(row, 4).setValue(o.kind === 'site' ? 'سايت شيت' : 'تكسير');
  if ('client' in o) sh.getRange(row, 5).setValue(o.client || '');
  if ('status' in o) sh.getRange(row, 6).setValue(o.status);
  if ('image' in o) sh.getRange(row, 7).setValue(o.image);
  if ('data' in o) sh.getRange(row, 10).setValue(JSON.stringify(o.data));
}

function imageFolder_() {
  var id = prop_('FOLDER_ID');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  var f = DriveApp.createFolder('صور تقارير الجودة');
  setProp_('FOLDER_ID', f.getId());
  return f;
}

// ======================= معالجة الرسايل =======================
var HELP_TECH = 'أهلاً 👋\nابعت صورة السايت شيت أو صفحة أجندة التكسير، وأنا هقراها.\n\n' +
  'نصايح علشان القراية تطلع صح:\n• حط الورقة على ترابيزة وصوّر من فوق مباشرة (مش مايل).\n' +
  '• إضاءة كويسة ومن غير ظل.\n• صفحة واحدة في كل صورة.\n• اكتب نوع الإضافة في كل سطر في الأجندة.';
var HELP_ADMIN = '\n\nللمدير:\n• العملاء والحدود بتتعدل من الشيت نفسه.\n/today — تنبيهات آخر 24 ساعة\n/users — الفنيين';

function handleUpdate_(u) {
  if (u.callback_query) return onButton_(u.callback_query);
  var m = u.message; if (!m || !m.from) return;
  var from = m.from, chat = m.chat.id, text = (m.text || '').trim();

  if (text.indexOf('/start') === 0) return onStart_(from, chat);
  if (text === '/myid') return send_(chat, 'رقمك: ' + from.id);
  if (!isApproved_(from.id)) return send_(chat, 'لازم المدير يوافق عليك الأول. ابعت /start');

  if (text === '/today' && isAdmin_(from.id)) return send_(chat, digestText_(24));
  if (text === '/users' && isAdmin_(from.id))
    return send_(chat, users_().map(function (x) { return x.status + ' — ' + x.name + ' — ' + x.id + (x.role === 'مدير' ? ' (مدير)' : ''); }).join('\n') || 'مفيش');

  var fileId = null;
  if (m.photo && m.photo.length) fileId = m.photo[m.photo.length - 1].file_id;
  else if (m.document && /^image\//.test(m.document.mime_type || '')) fileId = m.document.file_id;
  if (fileId) {
    var sid = newSub_(from.id, chat, fileId, nameOf_(from));
    return readSub_(sid, chat);
  }

  if (text) {
    var cache = CacheService.getScriptCache(), fixing = cache.get('fix_' + from.id);
    if (fixing) { cache.remove('fix_' + from.id); return applyFix_(+fixing, chat, text); }
    return send_(chat, 'ابعت صورة الورقة 📷');
  }
}

function onStart_(from, chat) {
  if (!admins_().length) {
    var ex = user_(from.id);
    if (ex) sheet_(SH.USERS).getRange(ex.row, 4, 1, 2).setValues([['موافق', 'مدير']]);
    else addUser_(from, 'موافق', 'مدير');
    return send_(chat, '✅ اتسجلت كمدير للبوت.\n\n' + HELP_TECH + HELP_ADMIN);
  }
  if (isApproved_(from.id)) return send_(chat, HELP_TECH + (isAdmin_(from.id) ? HELP_ADMIN : ''));
  var u = user_(from.id);
  if (u && u.status === 'موقوف') return send_(chat, 'حسابك متوقف. كلم المدير.');
  if (!u) addUser_(from, 'مستني', 'فني');
  send_(chat, 'طلبك اتبعت للمدير. أول ما يوافق هبعتلك.');
  admins_().forEach(function (a) {
    send_(a, '👤 فني جديد عايز يدخل: ' + nameOf_(from) + ' (@' + (from.username || '-') + ') — ' + from.id,
      [[btn_('✅ قبول', 'ap:' + from.id), btn_('❌ رفض', 'rj:' + from.id)]]);
  });
}

function onButton_(q) {
  tg_('answerCallbackQuery', { callback_query_id: q.id });
  var uid = String(q.from.id), chat = q.message.chat.id, mid = q.message.message_id;
  var p = q.data.split(':'), act = p[0];

  if (act === 'ap' || act === 'rj') {
    if (!isAdmin_(uid)) return;
    setUserStatus_(p[1], act === 'ap' ? 'موافق' : 'موقوف');
    edit_(chat, mid, q.message.text + (act === 'ap' ? '\n✅ اتقبل' : '\n❌ اترفض'));
    if (act === 'ap') send_(p[1], '✅ المدير وافق.\n\n' + HELP_TECH);
    return;
  }
  if (act === 'qa') {
    if (!isAdmin_(uid)) return;
    var qs = getSub_(+p[1]); if (!qs) return;
    var qd = qs.data || {};
    if (qd.qa) return send_(chat, 'التقرير #' + qs.id + ' متراجع قبل كده بواسطة ' + qd.qa.name + ' (' + qd.qa.time + ').');
    var who = user_(uid), t = Utilities.formatDate(new Date(), 'Africa/Cairo', 'yyyy-MM-dd HH:mm');
    qd.qa = { name: (who && who.name) || nameOf_(q.from), time: t };
    updSub_(qs.id, { data: qd });
    tg_('editMessageReplyMarkup', { chat_id: chat, message_id: mid, reply_markup: { inline_keyboard: [[{ text: '🖨 فتح السايت شيت للطباعة', url: printUrl_(qs.id) }]] } });
    return send_(chat, '✅ اتعتمد التقرير #' + qs.id + ' بواسطة ' + qd.qa.name + ' — ' + t);
  }
  var sid = +p[p.length - 1], s = getSub_(sid);
  if (!s) return;
  if (s.chatId !== String(chat) && !isAdmin_(uid)) return;

  if (act === 'x') { updSub_(sid, { status: 'ملغي' }); return edit_(chat, mid, 'اتلغى.'); }

  if (act === 'k') {
    updSub_(sid, { kind: p[1] });
    var names = clients_();
    if (p[1] === 'site' && names.length) {
      var kb = names.slice(0, 40).map(function (n, i) { return [btn_(n, 'c:' + i + ':' + sid)]; });
      kb.push([btn_('✍️ مش في القائمة', 'c:-1:' + sid)]);
      return edit_(chat, mid, 'العميل/الموقع؟', kb);
    }
    edit_(chat, mid, 'تمام 👍');
    return readSub_(sid, chat);
  }
  if (act === 'c') {
    var nm = clients_(), i = +p[1], client = (i >= 0 && i < nm.length) ? nm[i] : '';
    updSub_(sid, { client: client });
    edit_(chat, mid, 'العميل: ' + (client || 'هقراه من الورقة'));
    return readSub_(sid, chat);
  }
  if (act === 'sw') {
    updSub_(sid, { kind: s.kind === 'site' ? 'cube' : 'site' });
    edit_(chat, mid, 'تمام، هقراها تاني على إنها ' + (s.kind === 'site' ? 'أجندة تكسير' : 'سايت شيت') + '.');
    return readSub_(sid, chat);
  }
  if (act === 'fx') {
    CacheService.getScriptCache().put('fix_' + uid, String(sid), 6 * 3600);
    return edit_(chat, mid, 'اكتب التصحيح في رسالة واحدة (ممكن أكتر من حاجة):');
  }
  if (act === 'ok') {
    if (s.status !== 'مراجعة') return;
    edit_(chat, mid, '✅ اتسجل. شكراً.');
    return finalize_(s);
  }
}

function readSub_(sid, chat) {
  var s = getSub_(sid);
  updSub_(sid, { status: 'بيتقري' });
  var w = send_(chat, '📥 استلمت الصورة — ⏳ بقرأها… (حوالي دقيقة)');
  try {
    var blob = downloadFile_(s.fileId);
    try {
      var file = imageFolder_().createFile(blob.copyBlob().setName('تقرير_' + sid + '.jpg'));
      updSub_(sid, { image: file.getUrl() });
    } catch (e) { console.warn('drive: ' + e); }
    var kind = s.kind, data;
    if (kind) data = extract_(kind, blob);
    else { var r = extractAuto_(blob); kind = r.kind; data = r.data; }
    updSub_(sid, { kind: kind, data: data, status: 'مراجعة' });
  } catch (e) {
    console.error(e);
    updSub_(sid, { status: 'فشل' });
    return edit_(chat, w.message_id, '❌ حصلت مشكلة في القراية: ' + e.message + '\nجرّب تبعت الصورة تاني.');
  }
  tg_('deleteMessage', { chat_id: chat, message_id: w.message_id });
  sendReview_(sid, chat);
}

function applyFix_(sid, chat, text) {
  var s = getSub_(sid), w = send_(chat, '⏳ بعدّل…');
  try {
    var data = correct_(s.kind, s.data, text);
    updSub_(sid, { data: data, status: 'مراجعة' });
  } catch (e) { return edit_(chat, w.message_id, '❌ مقدرتش أعدّل: ' + e.message); }
  tg_('deleteMessage', { chat_id: chat, message_id: w.message_id });
  sendReview_(sid, chat);
}

function summary_(kind, d, client) {
  var L = [];
  function v(x) { return nz(x) ? x : '؟'; }
  if (kind === 'site') {
    var h = d.header || {};
    L.push('📋 سايت شيت — ' + (client || h.client || '؟'));
    L.push('الموقع: ' + v(h.site) + ' | الرتبة: ' + v(h.grade_strength) + '/' + v(h.cement_content) + ' | العنصر: ' + v(h.element) + ' | التاريخ: ' + v(h.date));
    (d.rows || []).forEach(function (r, i) {
      var head = 'عربية ' + (i + 1) + ' — ' + v(r.truck) + ' — ' + v(r.qty_m3) + ' م³' + (r.driver ? ' — ' + r.driver : '');
      if (r.diverted) { L.push(head + ' — اتحولت ⛔'); return; }
      L.push(head + '\n      خروج ' + v(r.exit) + ' · وصول ' + v(r.arrival) + ' · بداية ' + v(r.start) + ' · نهاية ' + v(r.end) +
        ' · هبوط ' + v(r.slump) + (r.additive_l ? ' · إضافة ' + r.additive_l + ' لتر' : ''));
    });
    (d.events || []).forEach(function (e) {
      L.push('★ ' + (e.type_ar || e.type) + ((e.from || e.to) ? ' (' + v(e.from) + ' ← ' + v(e.to) + ')' : '') + (e.text ? ': ' + e.text : ''));
    });
    var f = d.footer || {};
    var vib = { done: 'تم', not_done: 'لم يتم', poor: 'ليس بصورة جيدة', other: 'أخرى' }[f.vibrator] || '؟';
    var prob = f.problems_reported === true ? 'فيه' : f.problems_reported === false ? 'مفيش' : '؟';
    L.push('الهزاز: ' + vib + ' | مشاكل: ' + prob + ' | خرسانة راجعة: ' + (f.returned_concrete || '-'));
  } else {
    L.push('🧪 أجندة تكسير — ' + v(d.test_date));
    (d.entries || []).forEach(function (e, i) {
      L.push((i + 1) + ') ' + v(e.site) + ' ' + v(e.grade_strength) + '/' + v(e.cement_content) + ' | ' + (e.cement_type || '-') +
        ' | إضافة ' + (e.admixture || '❗مش مكتوبة') + ' | صب ' + v(e.cast_date) + ' | ' + v(e.age_days) + ' يوم | ' + (e.sampled_by || '-') +
        '\n      الأحمال: ' + (e.loads_kn || []).join(' ، '));
    });
  }
  var unc = d.uncertain || [];
  if (unc.length) {
    L.push('\n❓ مش متأكد من دول — راجعهم على الورقة:');
    unc.forEach(function (x) { L.push('• ' + x.where + ': قريتها «' + (x.read_as || '؟') + '» — ' + x.reason); });
  }
  return L.join('\n');
}

function sendReview_(sid, chat) {
  var s = getSub_(sid);
  send_(chat, summary_(s.kind, s.data, s.client));
  var url = editUrl_(sid), kb = [[btn_('✅ كله صح', 'ok:' + sid)]];
  if (url) kb.push([{ text: '✏️ عدّل الأرقام بإيدك', url: url }]);
  kb.push([btn_('💬 صحّح بالكلام', 'fx:' + sid)]);
  send_(chat, 'راجع الأرقام واسم العميل على الورقة.' + (url ? '\nلو فيه رقم غلط دوس «✏️ عدّل الأرقام بإيدك» وامسحه واكتب الصح، الخانات الصفرا هي اللي البوت مش متأكد منها.' :
    '\nلو فيه غلط دوس «تصحيح» واكتبه، مثلاً: «عربية 7 الخروج 18:20» أو «العميل الحسينات».'),
    kb.concat([
     [btn_(s.kind === 'site' ? '🔄 دي أجندة تكسير مش سايت شيت' : '🔄 دي سايت شيت مش أجندة', 'sw:' + sid), btn_('إلغاء', 'x:' + sid)]]));
}

function finalize_(s, opt) {
  opt = opt || {};
  var d = s.data;
  if (s.kind === 'site' && d.header && d.header.date) d.header.date = fixYear_(d.header.date);
  var r = s.kind === 'site' ? siteSheetAlerts(d) : cubeAlerts(d), alerts = r.alerts.concat(opt.extraAlerts || []);
  if (s.kind === 'site') try { alerts = alerts.concat(dupOtherPours_(s.id, d, s.client || (d.header && d.header.client))); } catch (e) {}
  updSub_(s.id, { status: 'مأكد', data: d });
  var client = s.client || (d.header && d.header.client) || '';
  var kindAr = s.kind === 'site' ? 'سايت شيت' : 'تكسير';

  if (s.kind === 'site') {
    var h = d.header || {};
    var sp = splitPour(d);
    var rows = r.rows.map(function (x, i) {
      return [s.id, h.date || '', client, h.site || '', h.grade_strength || '', h.cement_content || '',
        (sp.per[i] && sp.per[i].parts.length ? sp.per[i].parts.filter(function (p) { return p.q; }).map(function (p) { return p.el + (sp.per[i].parts.length > 1 ? ' ' + p.q : ''); }).join(' + ') + (sp.per[i].out ? ' + ' + sp.per[i].out + ' لعميل تاني' : '') : h.element || ''), s.user, i + 1,
        x.truck || '', x.driver || '', nz(x.qty_m3) ? x.qty_m3 : '', x._exit !== null ? fmt(x._exit) : '', x._arr !== null ? fmt(x._arr) : '',
        x._start !== null ? fmt(x._start) : '', x._end !== null ? fmt(x._end) : '', nn_(x.travel), nn_(x.wait), nn_(x.pour), nn_(x.total),
        nz(x.slump) ? x.slump : '', x.additive_l || '', x.diverted ? 'نعم' : '', nz(x.exit_slump) ? x.exit_slump : ''];
    });
    appendRows_(SH.POURS, rows);
    appendRows_(SH.EVENTS, (d.events || []).map(function (e) {
      return [s.id, h.date || '', client, (e.type_ar || e.type) + (e.type === 'pump_move' && e.element ? ' ← ' + e.element : ''), e.from || '', e.to || '', nn_(e._dur), e.cause || '', e.text || ''];
    }));
  } else {
    appendRows_(SH.CUBES, r.entries.map(function (e) {
      return [s.id, d.test_date || '', e.site || '', e.grade_strength || '', e.cement_content || '', e.cement_type || '', e.admixture || '',
        e.cast_date || '', e.age_days || '', e.sampled_by || '', (e.loads_kn || []).join(' - '), e.strengths.join(' - '),
        nn_(e.avg), nn_(e.pct), e.spread !== null ? Math.round(e.spread * 100) : ''];
    }));
  }
  appendRows_(SH.ALERTS, alerts.map(function (a) { return [s.id, now_(), client, kindAr, LEVEL_AR[a.level], a.owner, a.text]; }));
  colorAlerts_();

  var dataAlerts = alerts.filter(function (a) { return a.owner === 'بيانات'; });
  if (dataAlerts.length && !opt.noTechMsg) send_(s.chatId, 'ملاحظات على الورقة (خد بالك المرة الجاية):\n' + formatAlerts(dataAlerts));

  var reds = alerts.filter(function (a) { return a.level === 'red'; }).length;
  var yel = alerts.filter(function (a) { return a.level === 'yellow'; }).length;
  var title = s.kind === 'site' ? '📋 سايت شيت #' + s.id + ' — ' + (client || '؟') + ' — ' + ((d.header || {}).date || '')
    : '🧪 أجندة تكسير #' + s.id + ' — ' + (d.test_date || '');
  var msg = (reds ? '🚨 ' : '') + (opt.printUrl ? '✅ خلصت الصبة — ' : '') + title + '\nمن: ' + s.user + ' | 🔴 ' + reds + ' | 🟡 ' + yel + '\n\n' + formatAlerts(alerts);
  if (opt.printUrl) updSub_(s.id, { image: opt.printUrl });
  admins_().forEach(function (a) {
    send_(a, msg, opt.printUrl ? [[{ text: '🖨 فتح السايت شيت للطباعة', url: opt.printUrl }], [btn_('✅ اعتماد مدير الجودة', 'qa:' + s.id)]] : null);
    if (reds && s.fileId) tg_('sendPhoto', { chat_id: a, photo: s.fileId, caption: 'صورة التقرير #' + s.id });
  });
}
function nn_(x) { return x === null || x === undefined ? '' : x; }

function appendRows_(name, rows) {
  if (!rows.length) return;
  var sh = sheet_(name);
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, rows[0].length).setValues(rows);
}

function colorAlerts_() {
  var sh = sheet_(SH.ALERTS), n = sh.getLastRow();
  if (n < 2) return;
  var lv = sh.getRange(2, 5, n - 1, 1).getValues();
  var colors = lv.map(function (r) { var c = r[0] === 'أحمر' ? '#f8cbad' : r[0] === 'أصفر' ? '#ffe699' : null; return [c, c, c, c, c, c, c]; });
  sh.getRange(2, 1, n - 1, 7).setBackgrounds(colors);
}

function digestText_(hours) {
  var sh = sheet_(SH.ALERTS), n = sh.getLastRow();
  if (n < 2) return '✅ مفيش تنبيهات في آخر ' + hours + ' ساعة.';
  var since = Date.now() - hours * 3600000;
  var rows = sh.getRange(2, 1, n - 1, 7).getValues().filter(function (r) {
    return r[1] instanceof Date && r[1].getTime() >= since && (r[4] === 'أحمر' || r[4] === 'أصفر');
  });
  if (!rows.length) return '✅ مفيش تنبيهات في آخر ' + hours + ' ساعة.';
  rows.sort(function (a, b) { return a[0] - b[0] || (a[4] === 'أحمر' ? -1 : 1) - (b[4] === 'أحمر' ? -1 : 1); });
  var reds = rows.filter(function (r) { return r[4] === 'أحمر'; }).length;
  var out = ['ملخص آخر ' + hours + ' ساعة — 🔴 ' + reds + ' | 🟡 ' + (rows.length - reds)], cur = null;
  rows.forEach(function (r) {
    if (r[0] !== cur) { cur = r[0]; out.push('\n#' + cur + ' ' + (r[2] || r[3])); }
    out.push((r[4] === 'أحمر' ? '🔴' : '🟡') + ' [' + r[5] + '] ' + r[6]);
  });
  return out.join('\n');
}

// ======================= صفحة التعديل (يفتحها الفني من تليجرام) =======================
var FIELD_AR = { qty_m3: 'الكمية م³', exit: 'خروج', arrival: 'وصول', start: 'بداية', end: 'نهاية', slump: 'هبوط',
  additive_l: 'إضافة لتر', truck: 'العربية', driver: 'السائق', temp: 'الحرارة' };

function editUrl_(sid) {
  var base = prop_('WEBAPP_URL');
  if (!base) { try { base = ScriptApp.getService().getUrl(); } catch (e) { base = null; } }
  if (!base || /\/dev$/.test(base)) return null;
  var t = prop_('tok_' + sid);
  if (!t) { t = Utilities.getUuid().replace(/-/g, ''); setProp_('tok_' + sid, t); }
  return base + '?sid=' + sid + '&t=' + t;
}

function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.prod) {
    if (!p.t || prop_('plant_tok') !== p.t) return HtmlService.createHtmlOutput('<h3 dir="rtl">❌ اللينك مش صالح.</h3>');
    return prodPage_(String(p.prod));
  }
  if (p.prodrep) {
    if (!p.t || prop_('plant_tok') !== p.t) return HtmlService.createHtmlOutput('<h3 dir="rtl">❌ اللينك مش صالح.</h3>');
    return prodRepPage_(String(p.prodrep));
  }
  if (p.plant) {
    if (!p.t || prop_('plant_tok') !== p.t) return HtmlService.createHtmlOutput('<h3 dir="rtl">❌ اللينك مش صالح.</h3>');
    return plantPage_(String(p.plant));
  }
  if (p.print) {
    var ps = getSub_(+p.print);
    if (!ps || !p.t || prop_('tok_' + ps.id) !== p.t) return HtmlService.createHtmlOutput('<h3 dir="rtl">❌ اللينك مش صالح.</h3>');
    return printPage_(ps);
  }
  var sid = +p.sid, s = sid ? getSub_(sid) : null;
  function msg(t) { return HtmlService.createHtmlOutput('<div dir="rtl" style="font-family:Tahoma;font-size:20px;padding:30px;text-align:center">' + t + '</div>')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1'); }
  if (!s || !p.t || prop_('tok_' + sid) !== p.t) return msg('❌ اللينك ده مش صالح.');
  if (s.status === 'مأكد') return msg('✅ التقرير ده اتأكد خلاص ومينفعش يتعدل.');
  if (s.status === 'ملغي') return msg('التقرير ده اتلغى.');
  var payload = { sid: sid, t: p.t, kind: s.kind, data: s.data, clients: clients_(), labels: FIELD_AR };
  return HtmlService.createHtmlOutput(EDIT_HTML.replace('__DATA__', JSON.stringify(payload).replace(/</g, '\\u003c')))
    .setTitle('تعديل التقرير #' + sid).addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** بتتنادى من صفحة التعديل لما الفني يدوس حفظ. */
function saveEdit(sid, t, data) {
  sid = +sid;
  if (!t || prop_('tok_' + sid) !== t) throw new Error('اللينك مش صالح');
  var s = getSub_(sid);
  if (!s || s.status === 'مأكد' || s.status === 'ملغي') throw new Error('التقرير ده اتقفل خلاص');
  data.uncertain = [];
  updSub_(sid, { data: data, status: 'مراجعة' });
  send_(s.chatId, '✏️ اتعدل من صفحة التعديل. راجع تاني:');
  sendReview_(sid, s.chatId);
  return true;
}

var EDIT_HTML = '<!DOCTYPE html><html dir="rtl"><head><meta charset="utf-8"><style>' +
'body{font-family:Tahoma,Arial,sans-serif;margin:0;background:#eef1f4;color:#222;font-size:15px}' +
'h2{margin:12px;font-size:18px}.card{background:#fff;margin:8px;padding:10px;border-radius:10px;box-shadow:0 1px 3px #0002}' +
'.card h3{margin:0 0 8px;font-size:15px;display:flex;justify-content:space-between;align-items:center}' +
'.g{display:grid;grid-template-columns:repeat(4,1fr);gap:6px}.g2{display:grid;grid-template-columns:repeat(2,1fr);gap:6px}' +
'label{font-size:11px;color:#666;display:block}input,select,textarea{width:100%;box-sizing:border-box;font-size:16px;padding:7px 5px;border:1px solid #bbb;border-radius:6px;background:#fff}' +
'input.u{background:#fff3b0;border:2px solid #e0a800}.note{background:#fff8d6;border-right:4px solid #e0a800;padding:8px;margin:8px;border-radius:6px;font-size:13px}' +
'.del{background:#fde2e2;border:0;color:#b00;border-radius:6px;padding:4px 10px;font-size:13px}.add{width:calc(100% - 16px);margin:8px;padding:10px;border:1px dashed #888;background:#fafafa;border-radius:8px;font-size:15px}' +
'.bar{position:sticky;bottom:0;background:#fff;padding:10px;box-shadow:0 -2px 6px #0002}.save{width:100%;padding:14px;font-size:18px;background:#1f7a3a;color:#fff;border:0;border-radius:10px}' +
'.ok{padding:40px;text-align:center;font-size:20px}.chk{display:flex;gap:6px;align-items:center;font-size:13px;margin-top:6px}.chk input{width:auto}' +
'</style></head><body><div id="app"></div><script>' +
'var P=__DATA__,D=P.data||{},L=P.labels,U={};' +
'(D.uncertain||[]).forEach(function(x){if(x.row&&x.field)U[x.row+"."+x.field]=1;});' +
'function esc(v){return v==null?"":String(v).replace(/&/g,"&amp;").replace(/"/g,"&quot;").replace(/</g,"&lt;");}' +
'function inp(path,val,lab,mode,u){return "<div><label>"+lab+"</label><input data-p=\\""+path+"\\" value=\\""+esc(val)+"\\""+(mode?" inputmode=\\""+mode+"\\"":"")+(u?" class=\\"u\\"":"")+"></div>";}' +
'function sel(path,val,lab,opts){var h="<div><label>"+lab+"</label><select data-p=\\""+path+"\\">";opts.forEach(function(o){h+="<option value=\\""+esc(o[0])+"\\""+(String(val)==String(o[0])?" selected":"")+">"+o[1]+"</option>";});return h+"</select></div>";}' +
'var NUM={qty_m3:1,slump:1,additive_l:1,grade_strength:1,cement_content:1,qty_required_m3:1,age_days:1};' +
'function collect(){document.querySelectorAll("[data-p]").forEach(function(el){var ps=el.getAttribute("data-p").split("."),o=D;for(var i=0;i<ps.length-1;i++){o=o[ps[i]];}' +
'var k=ps[ps.length-1],v=el.type=="checkbox"?el.checked:el.value.trim();' +
'if(k=="loads_kn"){v=v.split(/[^0-9.]+/).filter(function(x){return x;}).map(Number);}' +
'else if(el.type!="checkbox"){if(v==="")v=null;else if(NUM[k]){var n=Number(v.replace(",","."));v=isNaN(n)?v:n;}else if(v==="true")v=true;else if(v==="false")v=false;}o[k]=v;});}' +
'function render(){var h="<h2>"+(P.kind=="site"?"📋 سايت شيت":"🧪 أجندة تكسير")+" — تقرير #"+P.sid+"</h2>";' +
'if((D.uncertain||[]).length){h+="<div class=\\"note\\"><b>❓ البوت مش متأكد من دول — راجعهم على الورقة:</b><br>"+D.uncertain.map(function(x){return "• "+esc(x.where)+(x.read_as?" (قراها «"+esc(x.read_as)+"»)":"")+" — "+esc(x.reason);}).join("<br>")+"</div>";}' +
'if(P.kind=="site"){var H=D.header=D.header||{};D.rows=D.rows||[];D.events=D.events||[];D.footer=D.footer||{};' +
'h+="<div class=\\"card\\"><h3>البيانات العامة</h3><div class=\\"g2\\">";' +
'h+="<div><label>العميل</label><input data-p=\\"header.client\\" list=\\"cl\\" value=\\""+esc(H.client)+"\\"><datalist id=\\"cl\\">"+P.clients.map(function(c){return "<option value=\\""+esc(c)+"\\">";}).join("")+"</datalist></div>";' +
'h+=inp("header.site",H.site,"الموقع")+inp("header.grade_strength",H.grade_strength,"الإجهاد","numeric")+inp("header.cement_content",H.cement_content,"الأسمنت","numeric")+inp("header.element",H.element,"العنصر")+inp("header.date",H.date,"التاريخ (2026-11-18)")+"</div></div>";' +
'D.rows.forEach(function(r,i){var n=i+1,b="rows."+i+".";h+="<div class=\\"card\\"><h3>عربية "+n+"<button class=\\"del\\" onclick=\\"delRow("+i+")\\">حذف</button></h3>";' +
'h+="<div class=\\"g\\">"+["truck","qty_m3","driver","slump"].map(function(k){return inp(b+k,r[k],L[k],k=="qty_m3"||k=="slump"?"decimal":"",U[n+"."+k]);}).join("")+"</div>";' +
'h+="<div class=\\"g\\" style=\\"margin-top:6px\\">"+["exit","arrival","start","end"].map(function(k){return inp(b+k,r[k],L[k],"numeric",U[n+"."+k]);}).join("")+"</div>";' +
'h+="<div class=\\"g2\\" style=\\"margin-top:6px\\">"+inp(b+"additive_l",r.additive_l,L.additive_l,"decimal",U[n+".additive_l"])+inp(b+"temp",r.temp,L.temp)+"</div>";' +
'h+="<label class=\\"chk\\"><input type=\\"checkbox\\" data-p=\\""+b+"diverted\\""+(r.diverted?" checked":"")+"> العربية دي اتحولت / متصبتش</label></div>";});' +
'h+="<button class=\\"add\\" onclick=\\"addRow()\\">+ إضافة عربية</button>";' +
'D.events.forEach(function(e,i){var b="events."+i+".";h+="<div class=\\"card\\"><h3>★ حدث<button class=\\"del\\" onclick=\\"delEv("+i+")\\">حذف</button></h3><div class=\\"g2\\">"+' +
'inp(b+"type_ar",e.type_ar,"الحدث (نقل مضخة / غسيل / وقفة)")+inp(b+"after_row",e.after_row,"بعد عربية رقم","numeric")+inp(b+"from",e.from,"من","numeric")+inp(b+"to",e.to,"إلى","numeric")+"</div>"+inp(b+"text",e.text,"المكتوب")+"</div>";});' +
'h+="<button class=\\"add\\" onclick=\\"addEv()\\">+ إضافة حدث (نقل مضخة / وقفة)</button>";' +
'var F=D.footer;h+="<div class=\\"card\\"><h3>آخر الشيت</h3><div class=\\"g2\\">"+sel("footer.vibrator",F.vibrator,"الهزاز",[["","؟"],["done","تم"],["not_done","لم يتم"],["poor","ليس بصورة جيدة"],["other","أخرى"]])+' +
'sel("footer.problems_reported",F.problems_reported,"مشاكل في الموقع",[["","؟"],["true","فيه"],["false","مفيش"]])+inp("footer.returned_concrete",F.returned_concrete,"خرسانة راجعة")+inp("footer.problems_text",F.problems_text,"المشاكل")+"</div></div>";}' +
'else{D.entries=D.entries||[];h+="<div class=\\"card\\">"+inp("test_date",D.test_date,"تاريخ التكسير (2026-11-17)")+"</div>";' +
'D.entries.forEach(function(e,i){var b="entries."+i+".",n=i+1;h+="<div class=\\"card\\"><h3>عينة "+n+"<button class=\\"del\\" onclick=\\"delEn("+i+")\\">حذف</button></h3><div class=\\"g2\\">"+' +
'inp(b+"site",e.site,"الموقع",null,U[n+".site"])+inp(b+"grade_strength",e.grade_strength,"الإجهاد","numeric",U[n+".grade_strength"])+inp(b+"cement_content",e.cement_content,"الأسمنت","numeric")+inp(b+"admixture",e.admixture,"الإضافة",null,U[n+".admixture"])+' +
'inp(b+"cast_date",e.cast_date,"تاريخ الصب",null,U[n+".cast_date"])+inp(b+"age_days",e.age_days,"العمر (يوم)","numeric",U[n+".age_days"])+inp(b+"sampled_by",e.sampled_by,"أخد العينة")+inp(b+"cement_type",e.cement_type,"نوع الأسمنت")+"</div>"+' +
'inp(b+"loads_kn",(e.loads_kn||[]).join("  "),"الأحمال kN (افصل بمسافة)","decimal",U[n+".loads_kn"])+"</div>";});' +
'h+="<button class=\\"add\\" onclick=\\"addEn()\\">+ إضافة عينة</button>";}' +
'h+="<div style=\\"height:70px\\"></div><div class=\\"bar\\"><button class=\\"save\\" id=\\"sv\\" onclick=\\"save()\\">💾 حفظ ورجوع لتليجرام</button></div>";' +
'document.getElementById("app").innerHTML=h;}' +
'function delRow(i){collect();D.rows.splice(i,1);render();}function addRow(){collect();D.rows.push({});render();}' +
'function delEv(i){collect();D.events.splice(i,1);render();}function addEv(){collect();D.events.push({type:"other",type_ar:"",text:""});render();}' +
'function delEn(i){collect();D.entries.splice(i,1);render();}function addEn(){collect();D.entries.push({loads_kn:[]});render();}' +
'function save(){collect();var b=document.getElementById("sv");b.disabled=true;b.textContent="⏳ بيحفظ…";' +
'(D.events||[]).forEach(function(e){if(e.after_row!=null)e.after_row=parseInt(e.after_row)||null;});' +
'google.script.run.withSuccessHandler(function(){document.getElementById("app").innerHTML="<div class=\\"ok\\">✅ اتحفظ<br><br>ارجع لتليجرام وراجع التقرير ودوس «كله صح».</div>";})' +
'.withFailureHandler(function(e){b.disabled=false;b.textContent="💾 حفظ ورجوع لتليجرام";alert("حصلت مشكلة: "+e.message);}).saveEdit(P.sid,P.t,D);}' +
'render();</script></body></html>';

// ======================= تطبيق الموقع (التسجيل أول بأول + الطباعة) =======================
/** وقت القاهرة دلوقتي بالدقايق من نص الليل */
function nowMinCairo_() {
  var t = Utilities.formatDate(new Date(), 'Africa/Cairo', 'HH:mm').split(':');
  return (+t[0]) * 60 + (+t[1]);
}

/** تنبيهات لحظية والصب لسه شغال: عربية مستنية، عربية متأخرة، صب واقف. */
function liveAlerts_(data, nowMin, sid) {
  var C = CFG(), A = [], rows = normalizeRows(data.rows || []);
  if (pourStale_(data, sid)) return A;   // صبة من يوم فات ولسه مفتوحة: مفيش تنبيهات «لحظية» (الأوقات بتاعة امبارح)
  var ref = null;
  rows.forEach(function (r) { [r._exit, r._arr, r._start, r._end].forEach(function (x) { if (x !== null && (ref === null || x > ref)) ref = x; }); });
  if (ref === null) return A;
  var now = unwrap(nowMin, ref, 30);
  rows.forEach(function (r, i) {
    if (r.diverted) return;
    var w = who_(r);
    if (r._arr !== null && r._start === null && now - r._arr >= C.SITE_WAIT_MIN)
      A.push({ level: now - r._arr >= C.STOP_RED_MIN ? 'red' : 'yellow', owner: 'موقع', key: 'live-wait-' + i,
        text: '⏳ ' + w + ' مستنية في الموقع من ' + (now - r._arr) + ' دقيقة ولسه مبدأتش.' });
    if (r._exit !== null && r._arr === null && now - r._exit >= C.TRAVEL_SLOW_MIN)
      A.push({ level: 'yellow', owner: 'محطة', key: 'live-travel-' + i, text: '🚚 ' + w + ' خرجت من ' + (now - r._exit) + ' دقيقة ولسه موصلتش.' });
  });
  var pouring = rows.some(function (r) { return r._start !== null && r._end === null && !r.diverted; });
  var lastEnd = null;
  rows.forEach(function (r) { if (r._end !== null && (lastEnd === null || r._end > lastEnd)) lastEnd = r._end; });
  if (!pouring && lastEnd !== null && !(data.closed) && now - lastEnd >= C.STOP_YELLOW_MIN)
    A.push({ level: now - lastEnd >= C.STOP_RED_MIN ? 'red' : 'yellow', owner: 'موقع', key: 'live-stop-' + fmt(lastEnd),
      text: '⏸ الصب واقف من ' + (now - lastEnd) + ' دقيقة (آخر عربية خلصت ' + fmt(lastEnd) + ').' + (now - lastEnd >= C.STOP_RED_MIN ? ' احتمال فاصل صب بارد.' : '') });
  return A;
}

function appUser_(code) {
  var sh = sheet_(SH.APPUSERS);
  if (!sh || !code || sh.getLastRow() < 2) return null;
  var rows = sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues();
  for (var i = 0; i < rows.length; i++)
    if (String(rows[i][1]).trim() === String(code).trim() && String(rows[i][2]).trim() !== 'موقوف' && rows[i][0])
      return { name: String(rows[i][0]).trim(), role: /مشرف|مدير/.test(String(rows[i][3])) ? 'sup' : 'tech', mgr: /مدير/.test(String(rows[i][3])) };
  return null;
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/** الـ API بتاع التطبيق. التطبيق بيبعت JSON كنص عادي. */
function doPost(e) {
  var body;
  try { body = JSON.parse(e.postData.contents); } catch (x) { return json_({ ok: false, error: 'طلب مش مفهوم' }); }
  // بعد النقل لـ Cloudflare: السيرفر القديم بيقول للموبايل يروح للجديد (والموبايل بيعيد الطلب هناك لوحده)
  var mvTo = prop_('MOVED_TO'); if (mvTo) return json_({ ok: false, moved: mvTo, error: 'السيرفر اتنقل — ثواني ويتحول لوحده' });
  var u = appUser_(body.code);
  if (!u) return json_({ ok: false, error: 'الكود غلط أو موقوف', auth: false });
  try { if (u.role === 'tech') seen_(u.name, +body.pend || 0); } catch (x) {}
  if (body.action === 'shifts') {
    if (u.role !== 'sup') return json_({ ok: false, error: 'للمشرف بس' });
    if (body.set !== undefined) {   // تأكيد مواعيد وردية النهارده (صالح 24 ساعة)
      var shv = shiftTimes_(body.set); setProp_('SHIFTS', shv.join(','));
      setProp_('SHIFTC', JSON.stringify({ t: shv, at: Date.now(), by: u.name }));
      logAct_(u, '⏰ تأكيد مواعيد الوردية', shv.join('، ') || 'من غير مراجعة النهارده');
    }
    return json_(Object.assign({ ok: true }, shiftInfo_()));
  }
  if (body.action === 'login') return json_({ ok: true, shiftInfo: u.role === 'sup' ? shiftInfo_() : undefined, name: u.name, role: u.role, mgr: !!u.mgr, clients: clients_(), sites: clientSites_(), lists: lists_(), resetAt: +(prop_('RESET_AT') || 0),
    silos: u.role === 'sup' ? siloStatus_().silos : undefined, admix: u.role === 'sup' ? admixStatus_() : undefined, admTypes: u.role === 'sup' ? admTypes_() : undefined, mixes: u.role === 'sup' ? mixes_() : undefined, siloWarn: CFG().SILO_WARN_TONS });
  if (body.action === 'mgrpours') {
    if (!u.mgr) return json_({ ok: false, error: 'الكود ده مش مدير' });
    return json_({ ok: true, pours: poursOverview_(String(body.date || cairoDate_()), body.q) });
  }
  if (body.action === 'activity' || body.action === 'mgrsave' || body.action === 'mgrapprove' || body.action === 'mgrdisp') {
    if (!u.mgr) return json_({ ok: false, error: 'الكود ده مش مدير' });
    try {
      if (body.action === 'activity') return json_({ ok: true, items: activity_() });
      if (body.action === 'mgrdisp') { var dd = body.date || cairoDate_(); return json_({ ok: true, items: (dd >= cairoDate_(new Date(Date.now() - 30 * 3600000)) ? dispatchRecent_() : dispatchRows_()).filter(function (d) { return d.date === dd; }).map(dispFull_).reverse() }); }
      var lk6 = LockService.getScriptLock(); lk6.waitLock(20000);
      try {
        if (body.action === 'mgrsave') return json_({ ok: true, diff: mgrSave_(u, body.sid, body.data, body.base) });
        return json_({ ok: true, qa: mgrApprove_(u, body.sid) });
      } finally { lk6.releaseLock(); }
    } catch (x) { return json_({ ok: false, error: String(x.message || x) }); }
  }
  if (body.action === 'sadm') {
    if (u.role !== 'sup') return json_({ ok: false, error: 'الكود ده مش مشرف' });
    var lk7 = LockService.getScriptLock(); lk7.waitLock(20000);
    try { var dsa = String(body.date || cairoDate_()), nsa = saveSadm_(u, dsa, body.items); var R7 = prodReport_(dsa); return json_({ ok: true, n: nsa, rep: R7, url: prodRepUrl_(R7.date), admix: admixStatus_() }); }
    catch (x) { return json_({ ok: false, error: String(x.message || x) }); } finally { lk7.releaseLock(); }
  }
  if (body.action === 'admin') {
    if (!u.mgr) return json_({ ok: false, error: 'للمدير بس' });
    var lka = LockService.getScriptLock(); lka.waitLock(20000);
    try { return json_(admin_(u, body)); } catch (x) { return json_({ ok: false, error: String(x.message || x) }); } finally { lka.releaseLock(); }
  }
  if (body.action === 'mgrsplit') {
    if (!u.mgr) return json_({ ok: false, error: 'للمدير بس' });
    var lks = LockService.getScriptLock(); lks.waitLock(20000);
    try { return json_(mgrSplit_(u, body.sid, body.rows || [], body.client, body.site, body.element)); }
    catch (x) { return json_({ ok: false, error: String(x.message || x) }); } finally { lks.releaseLock(); }
  }
  if (body.action === 'mgrclose') {
    if (!u.mgr) return json_({ ok: false, error: 'للمدير بس' });
    try { mgrClose_(u, body.sid, body.why); return json_({ ok: true }); } catch (x) { return json_({ ok: false, error: String(x.message || x) }); }
  }
  if (body.action === 'xlsx') {
    try { return json_(exportXlsx_(u, body)); } catch (x) { return json_({ ok: false, error: String(x.message || x) }); }
  }
  if (body.action === 'prodrep') {
    if (u.role !== 'sup') return json_({ ok: false, error: 'الكود ده مش مشرف' });
    var R0 = prodReport_(body.date || cairoDate_());
    return json_({ ok: true, rep: R0, url: prodRepUrl_(R0.date) });
  }
  if (body.action === 'book') {
    if (u.role !== 'sup') return json_({ ok: false, error: 'للمشرف بس' });
    return json_({ ok: true, items: bookLedger_(), pct: Number(CFG().COUNT_DIFF_PCT) || 3 });
  }
  if (body.action === 'opening') {
    if (u.role !== 'sup') return json_({ ok: false, error: 'للمشرف بس' });
    var lko = LockService.getScriptLock(); lko.waitLock(20000);
    try { saveOpening_(u, body.count); return json_({ ok: true, items: bookLedger_(), silos: siloStatus_().silos, admix: admixStatus_() }); }
    catch (x) { return json_({ ok: false, error: String(x.message || x) }); } finally { lko.releaseLock(); }
  }
  if (body.action === 'admix' || body.action === 'count') {
    if (u.role !== 'sup') return json_({ ok: false, error: 'الكود ده مش مشرف' });
    var lk5 = LockService.getScriptLock(); lk5.waitLock(20000);
    try {
      var rep = body.action === 'count' ? saveCount_(u, body.count) : (saveAdm_(u, body.items), null);
      siloCheck_();
      return json_({ ok: true, report: rep, silos: siloStatus_().silos, admix: admixStatus_(), admTypes: admTypes_() });
    } catch (x) { return json_({ ok: false, error: String(x.message || x) }); } finally { lk5.releaseLock(); }
  }
  if (body.action === 'silo') {
    if (u.role !== 'sup') return json_({ ok: false, error: 'الكود ده مش مشرف' });
    var lk4 = LockService.getScriptLock(); lk4.waitLock(20000);
    try { saveSilo_(u, body.items); siloCheck_(); return json_({ ok: true, silos: siloStatus_().silos, admix: admixStatus_(), moves: siloMoves_().slice(-30).reverse().concat(admMoves_().slice(-30).reverse().map(function (m) { return { kind: m.kind, silo: '🧴 ' + m.type, tons: m.qty, unit: m.unit, date: m.date, time: m.time, by: m.by, note: m.note, adm: 1 }; })), siloWarn: CFG().SILO_WARN_TONS }); }
    catch (x) { return json_({ ok: false, error: String(x.message || x) }); } finally { lk4.releaseLock(); }
  }
  if (body.action === 'prod') {
    if (u.role !== 'sup') return json_({ ok: false, error: 'الكود ده مش مشرف' });
    var lk3 = LockService.getScriptLock(); lk3.waitLock(20000);
    try { var _pt = saveProd_(u, body.items); admWrite_(); return json_({ ok: true, today: _pt, mixes: mixes_(), silos: siloStatus_().silos, admix: admixStatus_(), admTypes: admTypes_(), clients: clients_(), sites: clientSites_(), lists: lists_(), techs: techNames_(), prodUrl: prodUrl_(), resetAt: +(prop_('RESET_AT') || 0) }); }
    catch (x) { return json_({ ok: false, error: String(x.message || x) }); } finally { lk3.releaseLock(); }
  }
  if (body.action === 'divok') {
    if (u.role !== 'sup') return json_({ ok: false, error: 'للمشرف أو المدير بس' });
    var lkd = LockService.getScriptLock(); lkd.waitLock(20000);
    try { var rd = divOk_(u, String(body.key || ''), !!body.ok, body.client, body.site, body.why); if (rd.ok) { rd.today = dispToday_(); rd.divq = divList_(); } return json_(rd); }
    catch (x) { return json_({ ok: false, error: String(x.message || x) }); } finally { lkd.releaseLock(); }
  }
  if (body.action === 'wcfix') {
    if (u.role !== 'sup') return json_({ ok: false, error: 'للمشرف أو المدير بس' });
    var lkw = LockService.getScriptLock(); lkw.waitLock(20000);
    try { var rw = wcFix_(u, String(body.id || ''), !!body.fix); if (rw.ok) rw.today = dispToday_(); return json_(rw); }
    catch (x) { return json_({ ok: false, error: String(x.message || x) }); } finally { lkw.releaseLock(); }
  }
  if (body.action === 'dispatch') {
    if (u.role !== 'sup') return json_({ ok: false, error: 'الكود ده مش مشرف' });
    var lk = LockService.getScriptLock(); lk.waitLock(20000);
    try { var tdy = saveDispatch_(u, body.items); return json_({ ok: true, today: tdy, dups: DUP_SKIPPED, nodisp: nodList_(), divq: divList_(), shiftInfo: shiftInfo_(), silos: siloStatus_().silos, admix: admixStatus_(), admTypes: admTypes_(), siloWarn: CFG().SILO_WARN_TONS, clients: clients_(), sites: clientSites_(), lists: lists_(), resetAt: +(prop_('RESET_AT') || 0), techs: techNames_(), plantUrl: plantUrl_() }); }
    catch (x) { return json_({ ok: false, error: String(x.message || x) }); } finally { lk.releaseLock(); }
  }
  if (body.action === 'open') return json_({ ok: true, open: openReports_() });
  if (body.action === 'incoming') return json_({ ok: true, incoming: incomingFor_(body.client, body.site, body.since) });
  if (body.action === 'pours') return json_({ ok: true, pours: poursOverview_() });
  if (body.action === 'pour') {
    var vs = getSub_(+body.sid || 0);
    if (!vs || vs.kind !== 'site') return json_({ ok: false, error: 'مش موجودة' });
    var va = siteSheetAlerts(vs.data || {}).alerts.concat(vs.status === 'مأكد' ? [] : liveAlerts_(vs.data || {}, nowMinCairo_(), vs.id));
    try { va = va.concat(dupOtherPours_(vs.id, vs.data || {}, ((vs.data || {}).header || {}).client, true)); } catch (x) {}
    return json_({ ok: true, sid: vs.id, status: vs.status, data: vs.data, owner: prop_('own_' + prop_('rid_' + vs.id)) || vs.user,
      alerts: va.filter(function (a) { return a.level !== 'info'; }).map(function (a) { return LEVEL_ICON[a.level] + ' ' + a.text; }),
      printUrl: vs.status === 'مأكد' ? printUrl_(vs.id) : null,
      ddates: u.mgr ? (function () { var m = {}, ids = {}; ((vs.data || {}).rows || []).forEach(function (r) { if (r.dispatch_id) ids[r.dispatch_id] = 1; }); dispatchRows_().forEach(function (d) { if (ids[d.id]) m[d.id] = d.date; }); return m; })() : undefined });
  }
  if (body.action === 'discard') {
    var dsid = +(prop_('app_' + String(body.repId || '')) || 0), ds = dsid ? getSub_(dsid) : null;
    if (ds && ds.status === 'جاري (تطبيق)' && !((ds.data || {}).rows || []).length && prop_('own_' + body.repId) === u.name) updSub_(dsid, { status: 'ملغي' });
    return json_({ ok: true });
  }
  if (body.action === 'takeover') {
    var lk2 = LockService.getScriptLock(); lk2.waitLock(20000);
    try { return json_(takeover_(u, String(body.repId || ''))); }
    catch (x) { return json_({ ok: false, error: String(x.message || x) }); } finally { lk2.releaseLock(); }
  }
  if (body.action === 'sync') {
    var lock = LockService.getScriptLock();
    lock.waitLock(20000);
    try { return json_(syncReport_(u, body.report || {}, body.signature)); }
    catch (x) { console.error(x.stack); return json_({ ok: false, error: String(x.message || x) }); }
    finally { lock.releaseLock(); }
  }
  return json_({ ok: false, error: 'action?' });
}

function syncReport_(u, rep, signature) {
  if (!rep.id) throw new Error('report id');
  var ra = +(prop_('RESET_AT') || 0);
  if (ra && (+rep.created || 0) < ra) return { ok: false, purged: true, resetAt: ra, error: 'صبة قديمة اتمسحت' };
  var key = 'app_' + rep.id, sid = +(prop_(key) || 0), s = sid ? getSub_(sid) : null;
  var data = rep.data || {};
  data.header = data.header || {};
  data.header.technician = data.header.technician || u.name;
  if (!s) {
    sid = newSub_('app', '', '', u.name);
    setProp_(key, String(sid)); setProp_('rid_' + sid, rep.id); setProp_('own_' + rep.id, u.name); setProp_('cr_' + rep.id, String(rep.created || Date.now()));
    updSub_(sid, { kind: 'site', client: data.header.client || '', status: 'جاري (تطبيق)' });
    s = getSub_(sid);
    logAct_(u, '🟢 فتح صبة', '#' + sid + ' ' + (data.header.client || '') + (data.header.site ? ' — ' + data.header.site : '') + ' · ' + (data.header.element || ''), sid);
    admins_().forEach(function (a) { send_(a, '🟢 بداية صبة — ' + (data.header.client || '؟') + ' — ' + (data.header.element || '') + '\nالفني: ' + u.name + ' (تقرير #' + sid + ')'); });
  }
  if (s.status === 'مأكد') return { ok: true, sid: sid, final: true }; // اتقفل خلاص
  var owner = prop_('own_' + rep.id);
  if (owner && owner !== u.name && normName_(owner) === normName_(u.name)) { setProp_('own_' + rep.id, u.name); owner = u.name; }
  if (owner && owner !== u.name) {
    // الفني القديم سجّل عربيات وهو من غير نت والصبة اتسلمت قبل ما توصل: منضيعهاش — نبلّغ المستلم والمدير
    var lost = [];
    try { lost = orphanRows_(sid, s.data || {}, data, u, owner); } catch (x) { console.warn('orph ' + x); }
    return { ok: false, handedOver: true, owner: owner, lost: lost.length, error: 'الصبة دي اتسلمت لـ ' + owner };
  }
  if (!owner) setProp_('own_' + rep.id, u.name);
  if (signature && rep.final) {
    try {
      var blob = Utilities.newBlob(Utilities.base64Decode(signature.split(',')[1]), 'image/png', 'إمضاء_' + sid + '.png');
      data.signature_file = imageFolder_().createFile(blob).getId();
    } catch (x) { console.warn('sig: ' + x); }
  }
  var sig = JSON.stringify((data.rows || []).map(function (r) { return [r.truck, r.exit, r.arrival, r.start, r.end]; })) + '|' + (data.events || []).length;
  if (prop_('sig_' + sid) !== sig) { setProp_('sig_' + sid, sig); if (prop_('sig0_' + sid)) setProp_('act_' + sid, cairoDate_()); setProp_('sig0_' + sid, '1'); }
  var dropped = null; try { dropped = mgrDrop_(sid, data); } catch (x) { console.warn('drop ' + x); }
  try { data = mgrMerge_(sid, data); } catch (x) { console.warn('merge ' + x); }   // اللي المدير ضافه وهي مفتوحة
  try { guardRows_(u, sid, s, data); } catch (x) { console.warn('guard ' + x); }
  updSub_(sid, { data: data, client: data.header.client || '' });
  try { markBreakdowns_(data.broken, u.name); markArrivals_(sid, data.rows, (data.header || {}).client, (data.header || {}).date, u.name); } catch (x) { console.warn('arrivals: ' + x); }
  try { nodCheck_(sid, data, u.name); } catch (x) { console.warn('nod: ' + x); }
  try { divCheck_(sid, data, u.name); } catch (x) { console.warn('div: ' + x); }

  // تنبيهات جديدة بس (كل تنبيه يتبعت مرة واحدة)
  var sentKey = 'sent_' + sid, sent = JSON.parse(prop_(sentKey) || '{}');
  var alerts = siteSheetAlerts(data).alerts.filter(function (a) { return a.level !== 'info'; });
  if (!rep.final) alerts = alerts.filter(function (a) { return a.owner !== 'بيانات'; }).concat(liveAlerts_(data, nowMinCairo_(), sid));
  try { alerts = alerts.concat(dupOtherPours_(sid, data, (data.header || {}).client, true)); } catch (x) {}   // نفس العربية متسجلة في صبتين
  var fresh = alerts.filter(function (a) { var k = (a.key || a.text) + '|' + a.level; if (sent[k]) return false; sent[k] = 1; return true; });
  setProp_(sentKey, JSON.stringify(sent));
  // العنصر الحالي (بعد آخر نقل) مش عنصر أول الصبة
  var elNow = data.header.element || ''; (data.events || []).forEach(function (e) { if ((e.type === 'element_move' || e.type === 'pump_move') && e.element && !/^المضخ/.test(e.element)) elNow = e.element; });
  var head = (data.header.client || '؟') + ' — ' + elNow + ' (#' + sid + ', ' + u.name + ')';
  if (fresh.length && !rep.final)
    admins_().forEach(function (a) { send_(a, (fresh.some(function (x) { return x.level === 'red'; }) ? '🚨 ' : '') + head + '\n' + formatAlerts(fresh)); });

  if (rep.final) {
    logAct_(u, '✍️ إنهاء صبة', '#' + sid + ' ' + (data.header.client || '') + ' · ' + (data.rows || []).length + ' عربية', sid);
    s = getSub_(sid);
    s.kind = 'site'; s.user = u.name;
    var url = printUrl_(sid);
    finalize_(s, { noTechMsg: true, printUrl: url, extraAlerts: unmatchedDispatch_(data.header.client, sid) });
  }
  var live = liveAlerts_(data, nowMinCairo_(), sid);
  if (!rep.final) try { live = live.concat(dupOtherPours_(sid, data, (data.header || {}).client, true)); } catch (x) {}
  return { ok: true, drop: dropped || undefined, sid: sid, final: !!rep.final, clients: clients_(), sites: clientSites_(), lists: lists_(), resetAt: +(prop_('RESET_AT') || 0), live: live.map(function (a) { return LEVEL_ICON[a.level] + ' ' + a.text; }),
    incoming: rep.final ? [] : incomingFor_(data.header.client, data.header.site, rep.created),
    ddates: (function () { var m = {}, ids = {}, n = 0; (data.rows || []).forEach(function (r) { if (r.dispatch_id && !r.arrDate) { ids[r.dispatch_id] = 1; n++; } }); if (n) dispatchRecent_().forEach(function (d) { if (ids[d.id]) m[d.id] = d.date; }); return m; })() };
}

/** ورقة جاية من البوت: عربياتها متسجلة قبل كده في صبة تانية لنفس العميل؟ (عشان متتحسبش مرتين) */
function dupOtherPours_(id, d, client, app) {
  var sh = sheet_(SH.SUBS), since = Date.now() - 3 * 86400000, hit = {}, tr = {}, mine = d.rows || [];
  function k(t) { return String(t || '').replace(/\D/g, ''); }
  if (sh.getLastRow() < 2 || !mine.length) return [];
  var md = inferDates_(mine, (d.header || {}).date);
  sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().forEach(function (v) {
    if (v[0] == id || v[3] !== 'سايت شيت' || (v[5] !== 'جاري (تطبيق)' && v[5] !== 'مأكد')) return;
    var t = v[1] instanceof Date ? v[1].getTime() : Date.parse(String(v[1] || ''));
    if (t && t < since) return;
    var o = v[9] ? JSON.parse(v[9]) : {};
    if (!sameClient_((o.header || {}).client, client)) return;
    // التاريخ لازم يبقى نفس اليوم (نفس العربية ممكن تطلع لنفس العميل في نفس الساعة امبارح والنهارده)
    var od = inferDates_(o.rows || [], (o.header || {}).date);
    mine.forEach(function (r, ri) {
      var a = toMin(r.exit); if (a === null || !k(r.truck)) return;
      var rd = md[ri] || '';
      var m = (o.rows || []).some(function (x, xi) {
        var b = toMin(x.exit); if (b === null || k(x.truck) !== k(r.truck)) return false;
        var xd = od[xi] || '';
        if (rd && xd) { var p1 = rd.split('-'), p2 = xd.split('-'), t1 = Date.UTC(+p1[0], +p1[1] - 1, +p1[2]) / 60000 + a, t2 = Date.UTC(+p2[0], +p2[1] - 1, +p2[2]) / 60000 + b; return Math.abs(t1 - t2) <= 15; }
        return Math.min(Math.abs(a - b), 1440 - Math.abs(a - b)) <= 15;
      });
      if (m) { hit[v[0]] = (hit[v[0]] || 0) + 1; (tr[v[0]] = tr[v[0]] || []).push((r.truck || '؟') + ' ' + (r.exit || '')); }
    });
  });
  return Object.keys(hit).map(function (sid) {
    if (app) return { level: 'red', owner: 'موقع', key: 'dup-' + sid + '-' + tr[sid].join(','),
      text: '⚠️ ' + tr[sid].join('، ') + ' متسجلة كمان في صبة #' + sid + ' (نفس العربية ووقت الخروج) — العربية اتصبت في مكان واحد بس، امسحها من الصبة التانية.' };
    return { level: 'yellow', owner: 'بيانات', text: hit[sid] + ' عربية من الورقة دي متسجلة قبل كده في صبة #' + sid + ' (نفس العميل والعربية ووقت الخروج) — غالباً نفس الصب، اتأكد إنها متتحسبش مرتين.' };
  });
}
function openReports_() {
  var sh = sheet_(SH.SUBS), out = [], since = Date.now() - 2 * 86400000;
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().forEach(function (v) {
    if (v[5] !== 'جاري (تطبيق)' || !(v[1] instanceof Date) || v[1].getTime() < since) return;
    var rid = prop_('rid_' + v[0]); if (!rid) return;
    var d = v[9] ? JSON.parse(v[9]) : {}, h = d.header || {}, rows = d.rows || [], last = rows[rows.length - 1] || {};
    // الجهد الحالي: لو المضخة اتنقلت وغيّر الجهد، آخر جهد هو اللي يتقارن بيه
    var gNow = { g: h.grade_strength || '', c: h.cement_content || '' };
    (d.events || []).forEach(function (e) { if (e.grade_strength) gNow = { g: e.grade_strength, c: e.cement_content || '' }; });
    out.push({ repId: rid, sid: v[0], client: h.client || '', site: h.site || '', element: h.element || '', date: h.date || '', owner: prop_('own_' + rid) || v[2],
      trucks: rows.length, last: last.end || last.start || last.arrival || last.exit || '', g: gNow.g, c: gNow.c });
  });
  return out.reverse();
}

/** للمشرفين: صبات النهارده وامبارح (الشغالة والمقفولة) */
function poursOverview_(onDate, q) {
  var sh = sheet_(SH.SUBS), out = [], since = Date.now() - 36 * 3600000, now = nowMinCairo_();
  q = normName_(q || '');
  if (sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().forEach(function (v) {
    if (v[3] !== 'سايت شيت') return;
    if (v[5] !== 'جاري (تطبيق)' && v[5] !== 'مأكد') return;
    // المفتوحة بتظهر مهما كان عمرها؛ الخلصانة آخر 36 ساعة بس
    var t = v[1] instanceof Date ? v[1].getTime() : Date.parse(String(v[1] || ''));
    if (!onDate && v[5] === 'مأكد' && (!t || t < since)) return;
    var d = v[9] ? JSON.parse(v[9]) : {}, h = d.header || {}, rows = d.rows || [];
    if (onDate) {   // أرشيف: صبات اليوم ده (بتاريخ الصبة أو يوم فتحها)
      var cd = t ? Utilities.formatDate(new Date(t), 'Africa/Cairo', 'yyyy-MM-dd') : '';
      if (String(h.date || '') !== onDate && cd !== onDate) return;
    }
    if (q && normName_((h.client || '') + ' ' + (h.site || '') + ' ' + (h.element || '')).indexOf(q) < 0) return;
    if (!rows.length) return;
    var live = v[5] === 'مأكد' ? [] : liveAlerts_(d, now, v[0]), al = siteSheetAlerts(d).alerts;
    var reds = al.concat(live).filter(function (a) { return a.level === 'red'; }).length, yel = al.concat(live).filter(function (a) { return a.level === 'yellow'; }).length;
    var qty = rows.reduce(function (s, r) { return s + (!r.diverted && r.end ? Number(r.qty_m3) || 0 : 0); }, 0);
    var cur = rows.filter(function (r) { return !r.diverted && r.arrival && !r.end; }).map(function (r) { return r.truck + (r.start ? ' بتصب' : ' مستنية'); });
    var rid = prop_('rid_' + v[0]);
    out.push({ sid: v[0], client: h.client || '', site: h.site || '', element: h.element || '', owner: (rid && prop_('own_' + rid)) || v[2],
      date: h.date || '', stale: v[5] !== 'مأكد' && pourStale_(d, v[0]), done: v[5] === 'مأكد', trucks: rows.length, qty: qty, required: h.qty_required_m3 || '', now: cur.join('، '), reds: reds, yellows: yel });
  });
  out.reverse();
  return out.filter(function (o) { return !o.done; }).concat(out.filter(function (o) { return o.done; }));
}

/** فني جديد بيستلم صبة شغالة */
function takeover_(u, repId) {
  var sid = +(prop_('app_' + repId) || 0), s = sid ? getSub_(sid) : null;
  if (!s) return { ok: false, error: 'الصبة مش موجودة' };
  if (s.status !== 'جاري (تطبيق)') return { ok: false, error: 'الصبة دي اتقفلت خلاص' };
  var from = prop_('own_' + repId) || s.user, d = s.data || {}, t = nowHM_();
  if (from === u.name || normName_(from) === normName_(u.name)) { setProp_('own_' + repId, u.name); return { ok: true, sid: sid, data: d, same: true, created: +(prop_('cr_' + repId) || Date.now()) }; }
  d.handovers = d.handovers || [];
  d.handovers.push({ from: from, to: u.name, time: t });
  logAct_(u, '🔁 استلام صبة', '#' + sid + ' من ' + from, sid);
  d.events = d.events || [];
  d.events.push({ type: 'handover', type_ar: 'تسليم وردية', from: t, to: null, after_row: (d.rows || []).length || null, text: 'استلم ' + u.name + ' من ' + from });
  updSub_(sid, { data: d });
  setProp_('own_' + repId, u.name);
  admins_().forEach(function (a) { send_(a, '🔁 ' + u.name + ' استلم صبة ' + ((d.header || {}).client || '؟') + ' — ' + ((d.header || {}).element || '') + ' من ' + from + ' الساعة ' + t + ' (#' + sid + ')'); });
  return { ok: true, sid: sid, data: d, created: +(prop_('cr_' + repId) || Date.now()) };
}
function nowHM_() { return Utilities.formatDate(new Date(), 'Africa/Cairo', 'HH:mm'); }

function printUrl_(sid) {
  var base = prop_('WEBAPP_URL');
  if (!base) { try { base = ScriptApp.getService().getUrl(); } catch (e) { base = null; } }
  if (!base) return null;
  var t = prop_('tok_' + sid);
  if (!t) { t = Utilities.getUuid().replace(/-/g, ''); setProp_('tok_' + sid, t); }
  return base + '?print=' + sid + '&t=' + t;
}

function printPage_(s) {
  var d = s.data || {}, h = d.header || {}, f = d.footer || {}, rows = d.rows || [], ev = d.events || [];
  function e(v) { return v === null || v === undefined ? '' : String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;'); }
  var sig = '';
  if (d.signature_file) {
    try { sig = '<img style="height:60px" src="data:image/png;base64,' + Utilities.base64Encode(DriveApp.getFileById(d.signature_file).getBlob().getBytes()) + '">'; } catch (x) {}
  }
  // نرتب الأحداث بعد العربية بتاعتها زي الورقة
  var lines = [];
  rows.forEach(function (r, i) {
    lines.push('<tr><td>' + (i + 1) + '</td><td>' + e(r.qty_m3) + '</td><td>' + e(r.exit) + '</td><td>' + e(r.arrival) + '</td><td>' + e(r.start) + '</td><td>' + e(r.end) +
      '</td><td>' + e(r.slump) + '</td><td>' + e(r.temp) + '</td><td>' + (r.additive_l ? e(r.additive_l) + ' L' : '') + '</td><td>' + e(r.truck) +
      '</td><td>' + e(r.driver) + '</td><td>' + (r.diverted ? 'اتحولت ' : '') + e(r.note) + '</td></tr>');
    ev.filter(function (x) { return +x.after_row === i + 1; }).forEach(function (x) {
      lines.push('<tr><td colspan="12" class="ev">★ ' + e(x.type_ar || '') + (x.type === 'pump_move' && x.element ? ' ← ' + e(x.element) : '') + (x.type !== 'element_move' && x.type !== 'leftover' && x.type !== 'handover' && x.type !== 'breakdown' && (x.from || x.to) ? ' من ' + e(x.from) + ' إلى ' + e(x.to) : (x.type === 'handover' ? ' ' + e(x.from) : '')) + (x.text ? ' — ' + e(x.text) : '') + '</td></tr>');
    });
  });
  ev.filter(function (x) { return !x.after_row; }).forEach(function (x) {
    lines.push('<tr><td colspan="12" class="ev">★ ' + e(x.type_ar || '') + (x.type === 'pump_move' && x.element ? ' ← ' + e(x.element) : '') + (x.type !== 'element_move' && x.type !== 'leftover' && x.type !== 'handover' && x.type !== 'breakdown' && (x.from || x.to) ? ' من ' + e(x.from) + ' إلى ' + e(x.to) : (x.type === 'handover' ? ' ' + e(x.from) : '')) + (x.text ? ' — ' + e(x.text) : '') + '</td></tr>');
  });
  while (lines.length < 25) lines.push('<tr>' + new Array(13).join('<td>&nbsp;</td>') + '</tr>');
  var vib = { done: 'تم', not_done: 'لم يتم', poor: 'ليس بصورة جيدة', other: 'أخرى' };
  function box(k) { return (f.vibrator === k ? '☑' : '☐') + ' ' + vib[k]; }
  var html = '<!DOCTYPE html><html dir="rtl"><head><meta charset="utf-8"><title>Site Sheet #' + s.id + '</title><style>' +
    '@page{size:A4;margin:10mm}body{font-family:Tahoma,Arial;font-size:11px;color:#000;margin:0}.top{display:flex;justify-content:space-between;align-items:flex-start}' +
    '.co{font-size:12px;line-height:1.6}.ttl{border:2px solid #000;padding:4px 30px;font-size:15px;font-weight:bold;margin:6px auto;display:inline-block}' +
    '.ref{text-align:left;font-size:9px}.hd{display:grid;grid-template-columns:1fr 1fr;gap:3px 20px;margin:6px 0}.hd div span{display:inline-block;min-width:120px;border-bottom:1px dotted #000;color:#0b3d91;font-weight:bold}' +
    'table{width:100%;border-collapse:collapse;margin-top:4px}th,td{border:1px solid #000;padding:2px 3px;text-align:center;height:16px}th{background:#eee;font-size:10px}' +
    'td{color:#0b3d91;font-weight:bold}.ev{text-align:right;background:#fafafa}.ft{margin-top:8px;line-height:2}.ft span{color:#0b3d91;font-weight:bold}' +
    '.sg{display:flex;justify-content:space-between;margin-top:10px}.no{margin:8px 0;text-align:center}@media print{.no{display:none}}' +
    '</style></head><body><div class="no"><button onclick="print()" style="font-size:18px;padding:8px 30px">🖨 طباعة</button></div>' +
    '<div class="top"><div class="co">شركة ايجي مكس للخرسانة الجاهزة<br>إدارة مراقبة الجودة<br>محطة: ' + e(h.station || 'رفح') + '</div>' +
    '<div style="text-align:center;flex:1"><div class="ttl">متابعة الصب بالموقع - Site Sheet</div></div><div class="co" style="font-weight:bold">EGY MIX</div></div>' +
    '<div class="ref">reference: P-EGIMIX-QC-P-01-09 · تقرير رقم ' + s.id + '</div>' +
    '<div class="hd"><div>اسم العميل: <span>' + e(h.client) + '</span></div><div>مسئول الموقع: <span>' + e(h.site_manager) + '</span></div>' +
    '<div>عنوان الموقع: <span>' + e(h.site) + '</span></div><div>المسافة: <span>' + e(h.distance_km) + '</span> كم</div>' +
    '<div>الإجهاد المطلوب: <span dir="ltr">' + e(h.grade_strength) + (h.cement_content ? ' / ' + e(h.cement_content) : '') + '</span></div><div>المشغل: <span>' + e(h.operator) + '</span></div>' +
    '<div>الكمية المطلوبة: <span>' + e(h.qty_required_m3) + '</span> م³</div><div>التاريخ: <span>' + e(h.date) + '</span></div>' +
    '<div>العنصر المصبوب: <span>' + e(h.element) + '</span></div><div>طريقة الصب: <span>' + e(h.pour_method) + ' ' + e(h.pump_id) + '</span></div></div>' +
    '<table><tr><th style="width:18px">م</th><th>الكمية</th><th>وقت الخروج</th><th>ميعاد الوصول</th><th>بداية الصب</th><th>نهاية الصب</th><th>معدل الهبوط</th><th>الحرارة</th><th>إضافات باللتر</th><th>العربية</th><th>السائق</th><th>الملاحظات</th></tr>' +
    lines.join('') + '</table>' +
    '<div class="ft">استخدام الهزاز: ' + box('done') + ' &nbsp; ' + box('not_done') + ' &nbsp; ' + box('poor') + ' &nbsp; ' + box('other') + '<br>' +
    'خرسانة تم ارتجاعها من الموقع: <span>' + e(f.returned_concrete) + '</span> &nbsp;&nbsp; الكمية التقديرية للهالك: <span>' + e(f.waste_estimate) + '</span><br>' +
    'أي مشاكل حدثت بالموقع أثناء الصب: <span>' + e(f.problems_text || (f.problems_reported === false ? 'لا يوجد' : '')) + '</span></div>' +
    '<div class="sg"><div>فني معمل<br>الاسم: <span style="color:#0b3d91;font-weight:bold">' + e(h.technician) +
      (d.handovers || []).map(function (x) { return ' ← ' + e(x.to) + ' (' + e(x.time) + ')'; }).join('') + '</span><br>' + (sig ? 'التوقيع: ' + sig : 'التوقيع: ....................') + '</div>' +
    '<div>مهندس مراقبة الجودة<br>الاسم: ' + (d.qa ? '<span style="color:#0b3d91;font-weight:bold">' + e(d.qa.name) + '</span><br>✅ تمت المراجعة ' + e(d.qa.time) : '....................<br>التوقيع: ....................') + '</div></div></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('Site Sheet #' + s.id);
}

// ======================= خروج العربيات من المحطة (المشرفين) =======================
var DISPATCH_COLS = ['id', 'التاريخ', 'وقت الخروج', 'العميل', 'الموقع', 'العربية', 'السائق', 'الكمية م³', 'الرتبة', 'رقم البون', 'المشرف', 'الحالة', 'رقم التقرير', 'وقت الوصول', 'اتسجل', 'ملاحظة', 'هبوط الخروج', 'الحرارة', 'العينات', 'فني الموقع', 'ملاحظات المشرف', 'السايلو', 'كجم أسمنت/م³', 'الأسمنت (محسوب)', 'إضافة المحطة (نوع)', 'إضافة المحطة كجم/م³', 'إضافة للموقع (نوع)', 'إضافة للموقع لتر', 'الصب (بفني / بدون فني)', 'طريقة الصب', 'المضخة'];
function cairoDate_(d) { return Utilities.formatDate(d || new Date(), 'Africa/Cairo', 'yyyy-MM-dd'); }
function normName_(s) { return String(s || '').replace(/[أإآ]/g, 'ا').replace(/ة/g, 'ه').replace(/ى/g, 'ي').replace(/\s+/g, ' ').trim(); }

function dispatchRows_(from, n) {
  var sh = sheet_(SH.DISPATCH);
  if (!sh || sh.getLastRow() < 2) return [];
  from = from || 2; n = n || (sh.getLastRow() - from + 1);
  var tz = ss_().getSpreadsheetTimeZone() || 'Africa/Cairo';
  function tm(v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'HH:mm') : String(v || ''); }
  function dt(v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v || ''); }
  return sh.getRange(from, 1, n, DISPATCH_COLS.length).getValues().map(function (r, i) {
    return { row: i + from, id: String(r[0]), date: dt(r[1]), exit: tm(r[2]), client: String(r[3]), site: String(r[4]),
      truck: String(r[5]), driver: String(r[6]), qty_m3: cellNum_(r[7]), grade: String(r[8]), ticket: String(r[9]), by: String(r[10]), status: String(r[11]),
      sid: r[12], arrival: tm(r[13]), sentAt: r[14], note: String(r[15] || ''), exit_slump: cellNum_(r[16]), temp: cellNum_(r[17]), samples: r[18], site_tech: r[19], sup_note: r[20], silo: String(r[21] || '').trim(), ckg: cellNum_(r[22]), cem: String(r[23] || ''),
      adm_t: String(r[24] || '').trim(), adm_kg: cellNum_(r[25]), sadm_t: String(r[26] || '').trim(), sadm_l: cellNum_(r[27]),
      notech: /بدون/.test(String(r[28] || '')), method: String(r[29] || ''), pump: String(r[30] || '').trim() };
  });
}

/** الخروجات الحديثة بس (آخر 36 ساعة على الأقل = امبارح + النهارده): للحاجات اللي بتشتغل كل دقيقة / كل مزامنة.
 *  الشيت بيتكتب بالترتيب، فبنقرا من تحت لفوق لحد ما نعدّي التاريخ ده. القديم فاضل في الشيت للأرشيف والتقارير. */
function dispatchRecent_(hours) {
  var sh = sheet_(SH.DISPATCH); if (!sh || sh.getLastRow() < 2) return [];
  var cut = cairoDate_(new Date(Date.now() - (hours || 36) * 3600000)), last = sh.getLastRow(), n = Math.min(last - 1, 250), out;
  while (true) {
    out = dispatchRows_(last - n + 1, n);
    // أقدم 20 سطر في اللي قريناه كلهم قبل التاريخ ده = كفاية (سطر متأخر من موبايل كان من غير نت ممكن ييجي تحت)
    if (n >= last - 1 || out.slice(0, 20).every(function (d) { return d.date && d.date < cut; })) break;
    n = Math.min(last - 1, n * 2);
  }
  return out.filter(function (d) { return !d.date || d.date >= cut; });
}

/** بعد تسجيل خروج: صبات نفس العميل (آخر 36 ساعة، مفتوحة أو مقفولة) نشغّل عليها الربط تاني */
function relinkLate_(items) {
  if (!items.length) return;
  var sh = sheet_(SH.SUBS); if (!sh || sh.getLastRow() < 2) return;
  var since = Date.now() - 36 * 3600000;
  sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().forEach(function (v) {
    if (v[3] !== 'سايت شيت' || !v[9] || (v[5] !== 'جاري (تطبيق)' && v[5] !== 'مأكد')) return;
    // الصبات المفتوحة كلها (ممكن تكون فاتحة من امبارح)، والمقفولة آخر 36 ساعة
    if (v[5] === 'مأكد' && (!(v[1] instanceof Date) || v[1].getTime() < since - 36 * 3600000)) return;
    var d = JSON.parse(v[9]), h = d.header || {};
    if (!items.some(function (it) { return sameClient_(it.client, h.client); })) return;
    if (!(d.rows || []).some(function (r) { return r.truck && !r.dispatch_id; })) return;
    markArrivals_(v[0], d.rows, h.client, h.date, h.technician);
  });
}

/** سطور عند الفني اللي سلّم ومش موجودة في نسخة السيرفر (نفس العربية ووقت الخروج أو الوصول) */
function orphanRows_(sid, srv, mine, u, owner) {
  function k(r) { return truckKey_(r.truck); }
  function near(a, b) { return a !== null && b !== null && Math.min(Math.abs(a - b), 1440 - Math.abs(a - b)) <= 15; }
  var have = srv.rows || [];
  var lost = (mine.rows || []).filter(function (r) {
    if (!r.truck && !r.exit && !r.arrival) return false;
    return !have.some(function (x) {
      if (r.truck && x.truck && k(x) !== k(r)) return false;
      return near(toMin(x.exit), toMin(r.exit)) || near(toMin(x.arrival), toMin(r.arrival));
    });
  });
  if (!lost.length) return lost;
  var txt = lost.map(function (r) { return (r.truck || '؟') + (r.exit ? ' خروج ' + r.exit : '') + (r.arrival ? ' وصول ' + r.arrival : '') + (r.start ? ' صب ' + r.start + (r.end ? '←' + r.end : '') : ''); });
  var key = 'orph_' + sid + '_' + normName_(u.name), sig = txt.join('|');
  if (prop_(key) === sig) return lost;   // اتبلّغ قبل كده بنفس الكلام
  setProp_(key, sig);
  logAct_(u, '⚠️ عربيات متعلقة', '#' + sid + ': ' + txt.join('، ') + ' — مسجلها ' + u.name + ' والصبة اتسلمت لـ ' + owner, sid);
  var msg = '⚠️ صبة #' + sid + ' (' + ((srv.header || {}).client || '') + '): ' + u.name + ' كان مسجل ' + lost.length + ' عربية وهو من غير نت، والصبة اتسلمت لـ ' + owner + ' قبل ما توصل:\n• ' + txt.join('\n• ') + '\n\n' + owner + ': ضيفهم في الصبة لو اتصبوا فعلاً.';
  admins_().forEach(function (a) { send_(a, msg); });
  try { (users_() || []).forEach(function (x) { if (x.status === 'موافق' && sameClient_(x.name, owner)) send_(x.id, msg); }); } catch (x) {}
  return lost;
}

/** المشرف بيبعت عربية أو أكتر (ممكن تكون متخزنة من غير نت) */
/** عربية خرجت قبل 12 بالليل والمشرف سجّلها بعد 12: التطبيق بيدّيها تاريخ النهارده (اليوم الجديد) — نرجّعها لليوم اللي خرجت فيه */
function dispDate_(it) {
  var d = it.date || cairoDate_(), e = toMin(it.exit); if (e === null || !it.ts) return d;
  var t = [cairoDate_(new Date(+it.ts)), Utilities.formatDate(new Date(+it.ts), 'Africa/Cairo', 'HH:mm')], em = toMin(t[1]);
  if (d === t[0] && em !== null && em < 360 && e - em > 180) return cairoDate_(new Date(+it.ts - 86400000));   // اتسجلت 00:10 وخروجها 23:29
  return d;
}
var DUP_SKIPPED = [];
function saveDispatch_(u, items) {
  DUP_SKIPPED = [];
  var ra0 = +(prop_('RESET_AT') || 0);
  items = (items || []).filter(function (it) { return !ra0 || (+it.ts || 0) >= ra0; });
  var sh = sheet_(SH.DISPATCH), all = dispatchRows_(), byId = {};
  all.forEach(function (d) { byId[d.id] = d; });
  (items || []).forEach(function (it) {
    if (!it || !it.id) return;
    var ex = byId[it.id];
    try { it.date = dispDate_(it); } catch (x) {}
    // نفس العربية اتسجلت قبل كده (نفس اليوم وفرق الخروج ≤ 15 دقيقة) = تكرار — مش بنضيفها
    if (!ex && !it.cancelled && it.truck) {
      var em0 = toMin(it.exit), tn = String(it.truck).replace(/\s/g, '').toUpperCase();
      var dup = all.filter(function (d) { return d.status !== 'ملغية' && d.date === it.date && String(d.truck || '').replace(/\s/g, '').toUpperCase() === tn && em0 !== null && toMin(d.exit) !== null && Math.abs(toMin(d.exit) - em0) <= 15; })[0];
      if (dup) { DUP_SKIPPED.push((it.truck || '') + ' ' + (it.exit || '') + ' (مسجلها ' + (dup.by || '') + ' ' + (dup.exit || '') + ')'); byId[it.id] = dup; return; }
    }
    var row = [it.id, "'" + (it.date || cairoDate_()), it.exit ? "'" + it.exit : '', it.client || '', it.site || '', it.truck || '', it.driver || '', num_(it.qty_m3), it.grade || '',
      it.ticket || '', (u.mgr && ex && ex.by ? ex.by : u.name), it.cancelled ? 'ملغية' : (it.notech ? 'بدون فني' : (ex && (ex.status === 'وصلت' || ex.status === 'اتحولت') ? ex.status : (it.breakdown ? 'عطلانة' : 'في الطريق'))), ex ? ex.sid : '', ex && ex.arrival ? "'" + ex.arrival : '', ex ? ex.sentAt : new Date(),
      it.breakdown || (ex ? ex.note : ''), num_(it.exit_slump), num_(it.temp), num_(it.samples), it.site_tech || '', it.sup_note || '', String(it.silo || '').trim(), cementKg_(it.grade) || '', ex ? ex.cem || '' : '',
      ex ? ex.adm_t || '' : '', ex ? ex.adm_kg || '' : '', String(it.sadm_t || '').trim(), num_(it.sadm_l),
      it.notech ? 'بدون فني' : 'بفني', it.notech ? (it.method || 'مزراب') : 'مضخة', it.notech && it.method === 'مضخة' ? String(it.pump || '').trim() : ''];
    if (it.breakdown && !(ex && ex.status === 'عطلانة')) notifyBreakdown_(it.truck, it.client, it.breakdown, u.name);
    logAct_(u, it.cancelled ? '🗑 إلغاء خروج' : ex ? '✏️ تعديل خروج' : '🚚 خروج عربية', (it.truck || '') + ' → ' + (it.client || '') + (it.site ? ' — ' + it.site : '') + ' · ' + (it.qty_m3 || '') + ' م³ · ' + (it.exit || ''), it.id);
    if (ex) sh.getRange(ex.row, 1, 1, row.length).setValues([row]);
    else { sh.appendRow(row); byId[it.id] = { row: sh.getLastRow() }; if (!it.cancelled && !it.notech) try { notifyTechDispatch_(it); } catch (x) { console.warn('techmsg ' + x); } }
  });
  siloCheck_(sh); try { admWrite_(); } catch (x) { console.warn('adm ' + x); }
  // عربية اتسجلت متأخر (بعد ما الفني كتبها بإيده وممكن يكون قفل الصبة): نربطها بسطرها في صبات العميل ده
  try { relinkLate_(items.filter(function (it) { return !it.cancelled && !it.notech; })); } catch (x) { console.warn('relink ' + x); }
  return dispToday_();
}
function dispToday_() {
  var today = cairoDate_(), wc = wcGet_();
  return dispatchRecent_().filter(function (d) { return d.date === today || wcOpen_(wc, d); }).map(function (d) {
    var w = wcOpen_(wc, d);
    return { wrong: w ? { client: w.client, sid: w.sid, tech: w.tech } : undefined, site: d.site, by: d.by, id: d.id, exit: d.exit, client: d.client, truck: d.truck, driver: d.driver, qty_m3: d.qty_m3, status: d.status, arrival: d.arrival, note: d.note, exit_slump: d.exit_slump, silo: d.silo, cem: d.cem, adm_t: d.adm_t, adm_kg: d.adm_kg, sadm_t: d.sadm_t, sadm_l: d.sadm_l, notech: d.notech, method: d.method, pump: d.pump };
  });
}

/** العربيات اللي في الطريق لعميل الصبة دي */
/** since = وقت فتح الصبة (ms): بنعرض بس العربيات اللي خرجت بعد (فتح الصبة − ساعة ونص) */
/** اسمين لنفس الشغلانة بس مش نفس اللي بيحاسب: «الهندسيه» و«ابناء سينا الشركه الهندسيه» */
function nearClient_(a, b) {
  function core(x) { var sc = splitClient_(x); return normName_(sc.sub || sc.client || x).replace(/الشرك[ةه]/g, '').replace(/\s/g, ''); }
  var x = core(a), y = core(b); if (x.length < 4 || y.length < 4) return false;
  return x.indexOf(y) >= 0 || y.indexOf(x) >= 0;
}
function incomingFor_(client, site, since) {
  var lim = Date.now() - 4 * 3600000;   // العربية مش بتفضل في الطريق أكتر من 4 ساعات
  since = since ? Math.max(+since - 90 * 60000, lim) + 90 * 60000 : lim + 90 * 60000;
  var fd = since ? new Date(+since - 90 * 60000) : null, from = fd ? Utilities.formatDate(fd, 'Africa/Cairo', 'yyyy-MM-dd') + ' ' + Utilities.formatDate(fd, 'Africa/Cairo', 'HH:mm') : '';
  var c = normName_(client), stn = normName_(site), today = cairoDate_(), y = cairoDate_(new Date(Date.now() - 86400000));
  if (!c) return [];
  var allD = dispatchRecent_();
  var wc = wcGet_();
  allD = allD.filter(function (d) { return !wcOpen_(wc, d); });   // سجّلها فني تاني وصلت عند عميل تاني
  var cand = allD.filter(function (d) {
    return (d.status === 'في الطريق' || d.status === 'عطلانة') && (d.date === today || d.date === y) && sameClient_(d.client, client) && (!from || (d.date + ' ' + (d.exit || '23:59')) >= from);
  });
  // نفس الموقع واسم قريب بس مش نفس اللي بيحاسب (مثلاً «الهندسيه» و«ابناء سينا الشركه الهندسيه»): تظهر للفني بتحذير
  allD.forEach(function (d) {
    if ((d.status !== 'في الطريق' && d.status !== 'عطلانة') || (d.date !== today && d.date !== y) || sameClient_(d.client, client)) return;
    if (!stn || !d.site || normName_(d.site) !== stn || !nearClient_(d.client, client)) return;
    if (from && (d.date + ' ' + (d.exit || '23:59')) < from) return;
    d._nameDiff = d.client; cand.push(d);
  });
  // عربيات اتكتبت بإيد الفني في أي صبة لنفس العميل (شغالة أو خلصت) = مش جاية
  if (cand.length) { var used = typedTaken_(client, cand.concat(allD.filter(function (d) { return (d.status === 'وصلت' || d.status === 'اتحولت') && (d.date === today || d.date === y) && sameClient_(d.client, client); }))); cand = cand.filter(function (d) { return !used[d.id]; }); }
  return cand.map(function (d) { return { id: d.id, date: d.date, exit: d.exit, truck: d.truck, driver: d.driver, qty_m3: d.qty_m3, grade: d.grade, ticket: d.ticket,
    broken: d.status === 'عطلانة' ? (d.note || 'عطلانة') : '', exit_slump: d.exit_slump,
    otherSite: stn && d.site && normName_(d.site) !== stn ? d.site : '', mix: mixLab_(d.grade), nameDiff: d._nameDiff || '' }; })
    .sort(function (a, b) { return (a.otherSite ? 1 : 0) - (b.otherSite ? 1 : 0); });
}

/** الفني سجّل وصول عربية جاية من المحطة */
function markArrivals_(sid, rows, client, hdate, tech) {
  var map = {}, all = dispatchRecent_(), today = cairoDate_(), y = cairoDate_(new Date(Date.now() - 86400000));
  var byId = {}; all.forEach(function (d) { byId[d.id] = d; });
  // «وصلت» على عربية والفني غيّر رقمها بعدين = الربط ده غلط، نعاملها كأنها مكتوبة بالإيد
  // وكمان لو غيّر وقت الخروج بأكتر من ربع ساعة (كتب على سطر الرحلة اللي فاتت بيانات الرحلة الجديدة لنفس العربية)
  function linked(r) {
    var d = r.dispatch_id && byId[r.dispatch_id];
    if (!d || (r.truck && truckKey_(d.truck) !== truckKey_(r.truck))) return false;
    var a = toMin(r.exit), b = toMin(d.exit);
    return a === null || b === null || Math.min(Math.abs(a - b), 1440 - Math.abs(a - b)) <= 15;
  }
  (rows || []).forEach(function (r) { if (linked(r)) map[r.dispatch_id] = r; });
  // الفني داس «وصلت» على عربية خارجة باسم عميل تاني (اسم قريب): نبلّغ مرة عشان يتحدد مين بيحاسب
  Object.keys(map).forEach(function (id) {
    var d = byId[id]; if (!d || sameClient_(d.client, client) || prop_('nd_' + id)) return;
    setProp_('nd_' + id, '1');
    var m = '⚠️ صبة #' + sid + ' متسجلة باسم «' + client + '»، والعربية ' + (d.truck || '') + ' (خروج ' + (d.exit || '') + ') خارجة من المحطة باسم «' + d.client + '».\nالبون بيطلع باسم اللي بيحاسب — صححوا اسم الصبة أو اسم الخروج.';
    try { admins_().forEach(function (a) { send_(a, m); }); } catch (x) {}
  });
  // عربية الفني كتب رقمها بإيده (من غير «وصلت» من الجاية): نربطها بخروج نفس العربية
  var gd = inferDates_(rows, hdate);
  (rows || []).forEach(function (r, ri) {
    if (linked(r) || !r.truck) return;
    var tk = truckKey_(r.truck), ex = toMin(r.exit), ar = toMin(r.arrival), best = null, bs = 1e9;
    if (all.some(function (d) { return map[d.id] === r; })) return;
    all.forEach(function (d) {
      if (map[d.id] || truckKey_(d.truck) !== tk || (d.date !== today && d.date !== y)) return;
      if (d.status === 'ملغية' || d.status === 'بدون فني' || ((d.status === 'وصلت' || d.status === 'اتحولت') && String(d.sid) !== String(sid))) return;
      if (!sameClient_(d.client, client)) return;          // عربية عميل تاني عمرها ما تتربط هنا
      var sc = typedScore_(r, d, gd[ri]); if (sc === null) return;
      if (sc < bs) { bs = sc; best = d; }
    });
    if (best) map[best.id] = r;
  });
  try { wrongClientCheck_(sid, rows, client, tech, all, map, linked, gd, today, y); } catch (x) { console.warn('wc ' + x); }
  var sh = sheet_(SH.DISPATCH);
  all.forEach(function (d) {
    var r = map[d.id];
    var stt = r && r.diverted ? 'اتحولت' : 'وصلت';
    // وقت الوصول في الخروج = اللي الفني كاتبه في السطر (لو صلّحه بعد ما داس «وصلت» يتعدل هنا كمان)
    if (r && (d.status !== stt || String(d.sid) !== String(sid) || String(d.arrival || '') !== String(r.arrival || ''))) sh.getRange(d.row, 12, 1, 3).setValues([[stt, sid, r.arrival ? "'" + r.arrival : '']]);
    // اتربطت هنا قبل كده بالغلط ومبقتش ماشية مع أي عربية في الصبة → ترجع «في الطريق»
    else if (!r && (d.status === 'وصلت' || d.status === 'اتحولت') && String(d.sid) === String(sid)) sh.getRange(d.row, 12, 1, 3).setValues([['في الطريق', '', '']]);
  });
}

function notifyBreakdown_(truck, client, note, who) {
  admins_().forEach(function (a) { send_(a, '🛠 عربية ' + truck + ' رايحة لـ ' + client + ' عطلت/غرزت في الطريق: ' + note + '\n(سجّلها: ' + who + ')'); });
}

/** الفني علّم إن عربية جاية عطلت أو غرزت */
function markBreakdowns_(list, who) {
  if (!list || !list.length) return;
  var sh = sheet_(SH.DISPATCH), byId = {};
  dispatchRecent_().forEach(function (d) { byId[d.id] = d; });
  list.forEach(function (b) {
    var d = byId[b.dispatch_id];
    if (!d || d.status === 'عطلانة' || d.status === 'وصلت' || d.status === 'اتحولت') return;
    sh.getRange(d.row, 12).setValue('عطلانة'); sh.getRange(d.row, 16).setValue(b.note || '');
    notifyBreakdown_(d.truck, d.client, b.note || '', who);
  });
}

/** بيشتغل كل دقيقة مع البوت: عربية خرجت ومتأخرة على الطريق */
function checkDispatchLate_() {
  var C = CFG(), now = nowMinCairo_(), today = cairoDate_(), sent = JSON.parse(prop_('late_sent') || '{}'), changed = false;
  dispatchRecent_().forEach(function (d) {
    if (d.status !== 'في الطريق' || d.date !== today || sent[d.id]) return;
    var ex = toMin(d.exit); if (ex === null) return;
    var mins = (now - ex + 1440) % 1440;
    if (mins >= C.TRAVEL_SLOW_MIN && mins < 600) {
      sent[d.id] = 1; changed = true;
      admins_().forEach(function (a) { send_(a, '🟡 🚚 عربية ' + d.truck + ' خرجت ' + d.exit + ' لـ ' + d.client + ' من ' + mins + ' دقيقة ولسه محدش سجّل وصولها.'); });
    }
  });
  if (changed) setProp_('late_sent', JSON.stringify(sent));
}

/** في آخر الصبة: عربيات خرجت للعميل ده النهارده ومتسجلتش */
function unmatchedDispatch_(client, sid) {
  var c = normName_(client), today = cairoDate_();
  return dispatchRecent_().filter(function (d) {
    return d.date === today && sameClient_(d.client, client) && (d.status === 'في الطريق' || d.status === 'عطلانة');
  }).map(function (d) { return d.status === 'عطلانة' ?
    { level: 'yellow', owner: 'محطة', text: 'عربية ' + d.truck + ' (خرجت ' + d.exit + ') عطلت/غرزت ومتصبتش في الصبة دي: ' + d.note + ' — اتأكد الخرسانة راحت فين.' } :
    { level: 'yellow', owner: 'بيانات', text: 'عربية ' + d.truck + ' خرجت من المحطة ' + d.exit + ' للعميل ده ومتسجلتش في السايت شيت.' }; });
}

// ======================= شيت متابعة الإنتاج بالمحطة (F-EGIMIX-QC-P-01-10) =======================
function plantUrl_(date) {
  var base = prop_('WEBAPP_URL');
  if (!base) { try { base = ScriptApp.getService().getUrl(); } catch (e) { base = null; } }
  if (!base) return null;
  var t = prop_('plant_tok');
  if (!t) { t = Utilities.getUuid().replace(/-/g, ''); setProp_('plant_tok', t); }
  return base + '?plant=' + (date || cairoDate_()) + '&t=' + t;
}

function techNames_() {
  var sh = sheet_(SH.APPUSERS);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues()
    .filter(function (r) { return r[0] && String(r[2]).trim() !== 'موقوف' && !/مشرف/.test(String(r[3])); })
    .map(function (r) { return String(r[0]).trim(); });
}

function plantPage_(date) {
  function e(v) { return v === null || v === undefined ? '' : String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;'); }
  var rows = dispatchRows_().filter(function (d) { return d.date === date && d.status !== 'ملغية'; })
    .sort(function (a, b) { return (toMin(a.exit) || 0) - (toMin(b.exit) || 0); });
  var sups = {}; rows.forEach(function (d) { if (d.by) sups[d.by] = 1; });
  var total = rows.reduce(function (s, d) { return s + (Number(d.qty_m3) || 0); }, 0);
  var totSamples = rows.reduce(function (s, d) { return s + (Number(d.samples) || 0); }, 0);
  var lines = rows.map(function (d, i) {
    var notes = [];
    if (d.status === 'عطلانة') notes.push('عطلت: ' + d.note);
    if (d.sup_note) notes.push(d.sup_note);
    if (d.exit) notes.push('خروج ' + d.exit);
    if (d.notech) notes.push('بدون فني — ' + (d.method || 'مزراب') + (d.pump ? ' ' + d.pump : ''));
    if (d.status === 'وصلت' && d.arrival) notes.push('وصلت ' + d.arrival);
    if (d.status === 'اتحولت') notes.push('اتحولت/متصبتش في الموقع');
    return '<tr><td>' + (i + 1) + '</td><td>' + e(d.client) + '</td><td>' + e(d.site) + '</td><td>' + e(d.qty_m3) + '</td><td>' + e(d.truck) + '</td><td>' +
      e(d.exit_slump) + '</td><td>' + e(d.temp) + '</td><td>' + e(d.samples) + '</td><td>' + e(d.site_tech) + '</td><td class="n">' + e(notes.join(' · ')) + '</td></tr>';
  });
  while (lines.length < 30) lines.push('<tr><td>' + (lines.length + 1) + '</td>' + new Array(10).join('<td>&nbsp;</td>') + '</tr>');
  var dd = date.split('-');
  var html = '<!DOCTYPE html><html dir="rtl"><head><meta charset="utf-8"><title>متابعة الإنتاج ' + date + '</title><style>' +
    '@page{size:A4;margin:10mm}body{font-family:Tahoma,Arial;font-size:11px;margin:0}.top{display:flex;justify-content:space-between;align-items:flex-start}' +
    '.ttl{border:2px solid #000;padding:4px 30px;font-size:15px;font-weight:bold;display:inline-block}.ref{text-align:left;font-size:9px}' +
    'table{width:100%;border-collapse:collapse;margin-top:6px}th,td{border:1px solid #000;padding:2px 3px;text-align:center;height:17px}th{background:#eee}' +
    'td{color:#0b3d91;font-weight:bold}td:first-child{color:#000;font-weight:normal}.n{text-align:right;font-size:10px}b.v{color:#0b3d91}' +
    '.sg{display:flex;justify-content:space-around;margin-top:14px;line-height:2}.no{text-align:center;margin:8px}@media print{.no{display:none}}' +
    '</style></head><body><div class="no"><button onclick="print()" style="font-size:18px;padding:8px 30px">🖨 طباعة</button></div>' +
    '<div class="top"><div style="line-height:1.7">شركة ايجى مكس للخرسانة الجاهزة<br>إدارة مراقبة الجودة<br>محطة: <b class="v">' + e(prop_('STATION') || 'رفح') + '</b><br>' +
    'التاريخ: <b class="v">' + dd[2] + ' / ' + dd[1] + ' / ' + dd[0] + '</b></div><div style="text-align:center;flex:1"><div class="ttl">متابعة الإنتاج بالمحطة</div>' +
    '<div style="margin-top:8px">مسئول الوردية المتابع: <b class="v">' + e(Object.keys(sups).join(' / ')) + '</b></div></div><div style="font-weight:bold">EGY MIX</div></div>' +
    '<div class="ref">reference: F-EGIMIX-QC-P-01-10</div>' +
    '<table><tr><th>م</th><th>العميل</th><th>الموقع</th><th>الكمية</th><th>رقم السيارة</th><th>معدل الهبوط</th><th>الحرارة</th><th>العينات</th><th>فنى الموقع</th><th>ملاحظات</th></tr>' +
    lines.join('') + '<tr><td colspan="3">الإجمالي</td><td>' + total + '</td><td colspan="3"></td><td>' + (totSamples || '') + '</td><td colspan="2"></td></tr></table>' +
    '<div class="sg"><div>مسئول الوردية<br>الاسم / <b class="v">' + e(Object.keys(sups).join(' / ')) + '</b><br>التوقيع / ..................</div>' +
    '<div>مسئول مراقبة الجودة<br>الاسم / ..................<br>التوقيع / ..................</div></div></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('متابعة الإنتاج ' + date);
}

function plantSheetLink() {
  var ui = SpreadsheetApp.getUi(), r = ui.prompt('شيت متابعة الإنتاج', 'التاريخ (سيبه فاضي للنهارده) زي 2026-11-21:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var url = plantUrl_(r.getResponseText().trim() || cairoDate_());
  if (!url) return ui.alert('❌ اعمل «3) ربط صفحة التعديل» الأول.');
  ui.showModalDialog(HtmlService.createHtmlOutput('<div dir="rtl" style="font-family:Tahoma"><a href="' + url + '" target="_blank" style="font-size:18px">🖨 افتح شيت المحطة للطباعة</a></div>').setWidth(400).setHeight(100), 'شيت المحطة');
}

// ======================= سجل مراقبة الإنتاج (QC-F-25) =======================
var PROD_COLS = ['id', 'التاريخ', 'الوقت', 'العميل', 'الموقع', 'كود الخلطة', 'الإجهاد', 'نوع الأسمنت', 'الخزان', 'المصدر', 'الأسمنت', 'الرمل', 'سن 1', 'سن 2',
  'المياه', 'نوع الإضافة', 'كمية الإضافة', 'فني الموقع', 'عينات محطة', 'عينات موقع', 'ملاحظات', 'رقم التعديل', 'المشرف', 'مرجع', 'اتسجل'];

/** الخلطات الثابتة من شيت «الخلطات» */
function mixes_() {
  var sh = sheet_(SH.MIXES), out = [];
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().forEach(function (r) {
    if (!String(r[0]).trim()) return;
    var c = cellNum_;
    out.push({ code: String(r[0] instanceof Date ? c(r[0]) : r[0]).trim(), grade: c(r[1]), cement: c(r[2]), sand: c(r[3]), agg1: c(r[4]), agg2: c(r[5]), water: c(r[6]), admix_type: String(r[7] || '').trim(), admix: c(r[8]), cement_type: String(r[9] || 'OPC') });
  });
  return out;
}

function prodRows_(date) {
  var sh = sheet_(SH.PROD);
  if (!sh || sh.getLastRow() < 2) return [];
  var tz = ss_().getSpreadsheetTimeZone() || 'Africa/Cairo';
  function dt(v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v || ''); }
  function tm(v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'HH:mm') : String(v || ''); }
  return sh.getRange(2, 1, sh.getLastRow() - 1, PROD_COLS.length).getValues().map(function (r, i) {
    var o = { row: i + 2 }; PROD_KEYS.forEach(function (k, j) { o[k] = r[j]; });
    o.id = String(o.id); o.date = dt(o.date); o.time = tm(o.time); o.parent = String(o.parent || ''); o.adj = +cellNum_(o.adj) || 0;
    PROD_NUM.forEach(function (k) { o[k] = cellNum_(o[k]); });
    return o;
  }).filter(function (o) { return !date || o.date === date; });
}
var PROD_NUM = ['grade', 'cement', 'sand', 'agg1', 'agg2', 'water', 'admix', 's_station', 's_site', 'adj'];
var PROD_KEYS = ['id', 'date', 'time', 'client', 'site', 'mix', 'grade', 'cement_type', 'silo', 'source', 'cement', 'sand', 'agg1', 'agg2',
  'water', 'admix_type', 'admix', 'site_tech', 's_station', 's_site', 'note', 'adj', 'by', 'parent', 'sentAt'];

function saveProd_(u, items) {
  var ra = +(prop_('RESET_AT') || 0), sh = sheet_(SH.PROD), byId = {}, C = CFG();
  prodRows_().forEach(function (o) { byId[o.id] = o; });
  var mixByCode = {}; mixes_().forEach(function (m) { mixByCode[m.code] = m; });
  (items || []).forEach(function (it) {
    if (!it || !it.id || (ra && (+it.ts || 0) < ra)) return;
    var row = PROD_KEYS.map(function (k) {
      if (k === 'date') return "'" + (it.date || cairoDate_());
      if (k === 'time') return it.time ? "'" + it.time : '';
      if (k === 'by') return u.name;
      if (k === 'sentAt') return new Date();
      var v = it[k]; if (v === undefined || v === null) return '';
      if (PROD_NUM.indexOf(k) >= 0) { var nv = num_(v); return nv === '' ? String(v) : nv; }
      return v;
    });
    var ex = byId[it.id];
    logAct_(u, +it.adj ? '🧪 تعديل خلطة' : '🧪 خلطة لعميل', (it.client || '') + ' · ' + (it.mix || '') + ' · مية ' + (it.water || '') + ' · إضافة ' + (it.admix || '') + (it.note ? ' · ' + it.note : ''), it.id);
    if (ex) sh.getRange(ex.row, 1, 1, row.length).setValues([row]);
    else {
      sh.appendRow(row);
      // تنبيه لو المية زادت عن الخلطة الثابتة
      var m = mixByCode[it.mix], w = Number(it.water), mw = m ? Number(m.water) : NaN;
      if (m && !isNaN(w) && !isNaN(mw) && w - mw > C.WATER_MAX_DELTA)
        admins_().forEach(function (a) { send_(a, '🟡 💧 ' + it.client + (it.adj ? ' (تعديل ' + it.adj + ')' : '') + ': المية ' + w + ' لتر/م³ والخلطة ' + it.mix + ' مية ' + mw + ' — زيادة ' + (w - mw) + ' لتر. (المشرف: ' + u.name + ')'); });
    }
  });
  return prodRows_(cairoDate_()).map(function (o) { delete o.row; return o; });
}

function prodPage_(date) {
  function e(v) { return v === null || v === undefined ? '' : String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;'); }
  var rows = prodRows_(date), mains = rows.filter(function (o) { return !o.adj; }), sups = {};
  rows.forEach(function (o) { if (o.by) sups[o.by] = 1; });
  function cells(o) {
    return '<td>' + e(o.mix) + '</td><td>' + e(o.grade) + '</td><td>' + e(o.cement_type) + '</td><td>' + e(o.silo) + '</td><td>' + e(o.source) + '</td><td>' + e(o.cement) +
      '</td><td>' + e(o.sand) + '</td><td>' + e(o.agg1) + '</td><td>' + e(o.agg2) + '</td><td class="b">' + e(o.water) + '</td><td>' + e(o.admix_type) + '</td><td class="b">' + e(o.admix) + '</td>';
  }
  var body = '';
  for (var n = 0; n < Math.max(5, mains.length); n++) {
    var m = mains[n] || {}, adjs = m.id ? rows.filter(function (o) { return o.parent === m.id; }).sort(function (a, b) { return a.adj - b.adj; }) : [];
    body += '<tr><td rowspan="4">' + (n + 1) + '</td><td rowspan="4" class="cl">' + e(m.client) + (m.site ? '<br><small>' + e(m.site) + '</small>' : '') + '</td><td class="t"></td>' + cells(m) +
      '<td rowspan="4">' + e(m.site_tech) + '</td><td rowspan="4">' + e(m.s_station) + '</td><td rowspan="4">' + e(m.s_site) + '</td><td rowspan="4" class="n">' + e(m.note) + (m.time ? '<br>' + e(m.time) : '') + '</td></tr>';
    for (var a = 1; a <= 3; a++) {
      var x = adjs.filter(function (o) { return o.adj === a; })[0] || {};
      body += '<tr><td class="t">تعديل ' + a + (x.time ? '<br><small>' + e(x.time) + '</small>' : '') + '</td>' + cells(x) + '</tr>';
    }
  }
  var dd = date.split('-');
  var html = '<!DOCTYPE html><html dir="rtl"><head><meta charset="utf-8"><title>سجل مراقبة الإنتاج ' + date + '</title><style>' +
    '@page{size:A4 landscape;margin:8mm}body{font-family:Tahoma,Arial;font-size:10px;margin:0}table{width:100%;border-collapse:collapse}th,td{border:1px solid #000;padding:2px;text-align:center;height:15px}' +
    'th{background:#eee;font-size:9px}td{color:#0b3d91;font-weight:bold}td.t{color:#000;font-weight:normal;font-size:9px;white-space:nowrap}td.cl{font-size:11px}td.b{background:#fff8d6}.n{font-size:9px}' +
    '.top{display:flex;justify-content:space-between;align-items:center;margin-bottom:6px}.ttl{font-size:16px;font-weight:bold;text-decoration:underline}.sg{display:flex;justify-content:space-around;margin-top:12px;line-height:2}' +
    '.no{text-align:center;margin:6px}@media print{.no{display:none}}</style></head><body><div class="no"><button onclick="print()" style="font-size:18px;padding:8px 30px">🖨 طباعة</button></div>' +
    '<div class="top"><div>Quality Control Department<br>التاريخ: <b style="color:#0b3d91">' + dd[2] + '-' + dd[1] + '-' + dd[0] + '</b></div><div class="ttl">سجل مراقبة الإنتاج</div><div><b>EGY MIX</b></div></div>' +
    '<table><tr><th rowspan="2">م</th><th rowspan="2">اسم العميل</th><th rowspan="2"></th><th rowspan="2">كود الخلطة</th><th rowspan="2">الجهد المطلوب</th><th colspan="3">الأسمنت</th>' +
    '<th colspan="7">كمية المواد المستخدمة في الخلطة (كجم/م³)</th><th rowspan="2">فني الموقع</th><th colspan="2">عدد العينات</th><th rowspan="2">ملاحظات</th></tr>' +
    '<tr><th>النوع</th><th>الخزان</th><th>المصدر</th><th>الأسمنت</th><th>الرمل</th><th>سن 1</th><th>سن 2</th><th>مياه</th><th colspan="2">مواد كيماوية (نوع / كمية)</th><th>محطة</th><th>موقع</th></tr>' +
    body + '</table><div style="font-size:8px;text-align:left">reference: QC-F-25-issue:1-Pages:1</div>' +
    '<div class="sg"><div>مشغل المحطة:<br>التوقيع: ..............</div><div>مراقب الجودة: <b style="color:#0b3d91">' + e(Object.keys(sups).join(' / ')) + '</b><br>التوقيع: ..............</div><div>مدير الجودة: ..............<br>التوقيع: ..............</div></div></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('سجل مراقبة الإنتاج ' + date);
}
function prodUrl_(date) { var u = plantUrl_(date); return u ? u.replace('?plant=', '?prod=') : null; }
function prodSheetLink() {
  var ui = SpreadsheetApp.getUi(), r = ui.prompt('سجل مراقبة الإنتاج', 'التاريخ (سيبه فاضي للنهارده) زي 2026-11-21:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var url = prodUrl_(r.getResponseText().trim() || cairoDate_());
  if (!url) return ui.alert('❌ اعمل «3) ربط صفحة التعديل» الأول.');
  ui.showModalDialog(HtmlService.createHtmlOutput('<div dir="rtl" style="font-family:Tahoma"><a href="' + url + '" target="_blank" style="font-size:18px">🖨 افتح سجل مراقبة الإنتاج للطباعة</a></div>').setWidth(400).setHeight(100), 'QC-F-25');
}

// ======================= التشغيل الدوري =======================
/** بيشتغل لوحده كل دقيقة: يجيب الرسايل الجديدة من تليجرام ويعالجها. */
function poll() {
  // مش بنستخدم قفل السكريبت هنا: التطبيق (مزامنة الفنيين وخروج العربيات) بيستنى نفس القفل،
  // فلما البوت كان بيقرا صورة أو مستني رسايل، الفنيين كانوا بيستنوا معاه لحد 20 ثانية.
  var cache = CacheService.getScriptCache(), started = Date.now();
  if (cache.get('poll_run')) return;   // لسه فيه تشغيل قبله
  cache.put('poll_run', '1', 120);
  var lock = { releaseLock: function () { cache.remove('poll_run'); } };
  try { checkDispatchLate_(); } catch (x) { console.warn('late: ' + x); }
  try { checkStalePours_(); } catch (x) { console.warn('stale: ' + x); }
  try { shiftCheck_(); } catch (x) { console.warn('shift: ' + x); }
  try {
    // من غير انتظار: الحساب المجاني ليه 90 دقيقة تشغيل تلقائي في اليوم، والتشغيل كل دقيقة.
    // الانتظار على رسايل تليجرام كان بيخلي التشغيلة 12-24 ثانية؛ دلوقتي ثانية أو اتنين، والرد بياخد لحد دقيقة.
    for (var k = 0; k < 3 && Date.now() - started < 40000; k++) if (!pollOnce_(cache, 0)) break;
  } finally { lock.releaseLock(); }
}

/** يجيب الرسايل الجديدة ويعالجها. timeout = ثواني الانتظار لو مفيش رسايل. يرجع عدد الرسايل. */
function pollOnce_(cache, timeout) {
  {
    var offset = +(prop_('OFFSET') || 0);
    var ups = tg_('getUpdates', { offset: offset, timeout: timeout, limit: 3, allowed_updates: ['message', 'callback_query'] }) || [];
    if (ups.length) {
      // نأكد لتليجرام فوراً إننا استلمنا الدفعة دي كلها، علشان متتبعتش تاني أبداً
      var next = ups[ups.length - 1].update_id + 1;
      setProp_('OFFSET', String(next));
      tg_('getUpdates', { offset: next, timeout: 0, limit: 1 });
    }
    for (var i = 0; i < ups.length; i++) {
      var key = 'u_' + ups[i].update_id;
      if (cache.get(key)) continue; // اتعالجت قبل كده
      cache.put(key, '1', 21600);
      try { handleUpdate_(ups[i]); } catch (e) { console.error('update ' + ups[i].update_id + ': ' + e.stack); }
    }
    return ups.length;
  }
}

function dailyDigest() {
  var t = digestText_(24), y = cairoDate_(new Date(Date.now() - 86400000));
  var has = dispatchRecent_(48).some(function (d) { return d.date === y; }), url = has ? plantUrl_(y) : null;
  admins_().forEach(function (a) { send_(a, '☀️ ' + t, url ? [[{ text: '🖨 شيت المحطة لامبارح', url: url }]] : null); });
}

// ======================= الإعداد والقائمة =======================
function onOpen() {
  SpreadsheetApp.getUi().createMenu('🤖 البوت')
    .addItem('1) الإعداد (التوكن والمفتاح)', 'setup')
    .addItem('مفتاح Gemini (اختياري)', 'setGeminiKey')
    .addItem('2) تشغيل البوت', 'startBot')
    .addItem('إيقاف البوت', 'stopBot')
    .addSeparator()
    .addItem('3) ربط صفحة التعديل', 'setWebAppUrl')
    .addItem('4) تحديث الشيتات (بعد أي نسخة جديدة)', 'refreshSheets')
    .addItem('5) لينك التطبيق للفنيين', 'appLink')
    .addItem('6) طباعة شيت متابعة الإنتاج بالمحطة', 'plantSheetLink')
    .addItem('7) طباعة سجل مراقبة الإنتاج (QC-F-25)', 'prodSheetLink')
    .addItem('8) طباعة تقرير الإنتاجية والاستهلاك', 'prodRepLink')
    .addSeparator()
    .addItem('🧹 مسح كل البيانات (بداية جديدة)', 'resetData')
    .addItem('اختبار الاتصال', 'testConnection')
    .addToUi();
}

function setup() {
  var ui = SpreadsheetApp.getUi();
  var t = ui.prompt('توكن البوت', 'الصق التوكن اللي خدته من @BotFather:', ui.ButtonSet.OK_CANCEL);
  if (t.getSelectedButton() !== ui.Button.OK) return;
  var k = ui.prompt('مفتاح Claude', 'الصق مفتاح API (بيبدأ بـ sk-ant-):', ui.ButtonSet.OK_CANCEL);
  if (k.getSelectedButton() !== ui.Button.OK) return;
  setProp_('TELEGRAM_BOT_TOKEN', t.getResponseText().trim());
  setProp_('ANTHROPIC_API_KEY', k.getResponseText().trim());
  setProp_('SHEET_ID', ss_().getId());
  createSheets_();
  ui.alert('✅ اتحفظ. دلوقتي من القائمة اختار «2) تشغيل البوت».');
}

function createSheets_() {
  var ss = ss_();
  var lim = ss.getSheetByName(SH.LIMITS) || ss.insertSheet(SH.LIMITS);
  if (lim.getLastRow() >= 2) {
    var have = {}; lim.getRange(2, 1, lim.getLastRow() - 1, 1).getValues().forEach(function (r) { have[r[0]] = 1; });
    for (var nk in DEFAULTS) if (!have[nk]) lim.appendRow([nk, LIMIT_LABELS[nk] || '', DEFAULTS[nk]]);
  }
  if (lim.getLastRow() < 2) {
    var rows = [['المفتاح', 'الوصف', 'القيمة']];
    for (var k in DEFAULTS) rows.push([k, LIMIT_LABELS[k] || '', DEFAULTS[k]]);
    lim.getRange(1, 1, rows.length, 3).setValues(rows);
    lim.setColumnWidth(2, 380);
    lim.getRange(2, 3, rows.length - 1, 1).setBackground('#fff2cc');
    styleHeader_(lim, 3);
  }
  for (var name in HEADERS) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (sh.getLastRow() === 0) sh.appendRow(HEADERS[name]);
    else sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]);
    styleHeader_(sh, HEADERS[name].length);
    sh.setRightToLeft(true);
  }
  ss.getSheetByName(SH.SUBS).hideColumns(8, 3);
  ss.getSheetByName(SH.DISPATCH).hideColumns(1); ss.getSheetByName(SH.DISPATCH).hideColumns(15);
  ss.getSheetByName(SH.PROD).hideColumns(1); ss.getSheetByName(SH.SILO).hideColumns(1); ss.getSheetByName(SH.SILO).hideColumns(12); ss.getSheetByName(SH.ADM).hideColumns(1); ss.getSheetByName(SH.ADM).hideColumns(10); ss.getSheetByName(SH.PROD).hideColumns(24, 2);
  ss.getSheetByName(SH.ALERTS).setColumnWidth(7, 650);
  ss.getSheetByName(SH.CLIENTS).setColumnWidth(1, 320);
  lim.setRightToLeft(true);
  var s1 = ss.getSheetByName('Sheet1') || ss.getSheetByName('ورقة1');
  if (s1 && s1.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(s1);
}
function styleHeader_(sh, n) {
  sh.getRange(1, 1, 1, n).setFontWeight('bold').setBackground('#1f4e78').setFontColor('#ffffff').setWrap(true);
  sh.setFrozenRows(1);
}

function startBot() {
  stopBot(true);
  tg_('deleteWebhook', {});
  ScriptApp.newTrigger('poll').timeBased().everyMinutes(1).create();
  ScriptApp.newTrigger('dailyDigest').timeBased().atHour(CFG().DIGEST_HOUR || 8).everyDays(1).inTimezone('Africa/Cairo').create();
  var me = tg_('getMe', {});
  SpreadsheetApp.getUi().alert('✅ البوت شغال' + (me ? ' (@' + me.username + ')' : '') +
    '.\n\nافتح البوت من موبايلك وابعت /start — أول واحد يبعتها بيبقى المدير.\nالرد بياخد لحد دقيقة.');
}

function stopBot(silent) {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['poll', 'dailyDigest'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  if (silent !== true) SpreadsheetApp.getUi().alert('البوت وقف.');
}

function appLink() {
  var ui = SpreadsheetApp.getUi(), site = prop_('APP_SITE_URL');
  var api = prop_('WEBAPP_URL');
  if (!api) return ui.alert('❌ اعمل «3) ربط صفحة التعديل» الأول (رابط /exec).');
  if (!site) {
    var r = ui.prompt('رابط التطبيق', 'الصق رابط موقع التطبيق على Netlify (زي https://egymix-site.netlify.app):', ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return;
    site = r.getResponseText().trim().replace(/\/+$/, '');
    setProp_('APP_SITE_URL', site);
  }
  var link = site + '/?api=' + encodeURIComponent(api);
  var out = HtmlService.createHtmlOutput('<div dir="rtl" style="font-family:Tahoma"><p>ابعت اللينك ده للفنيين (واتساب). يفتحوه مرة واحدة من Chrome ويدوسوا «تثبيت»:</p>' +
    '<textarea style="width:100%;height:90px" onclick="this.select()">' + link + '</textarea><p>وكل فني ياخد الكود بتاعه من شيت «أكواد التطبيق».</p></div>').setWidth(520).setHeight(250);
  ui.showModalDialog(out, 'لينك التطبيق');
}

/** يمسح كل بيانات التشغيل/التجارب ويسيب الإعدادات */
function resetData() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.alert('🧹 مسح كل البيانات',
    'هيتمسح نهائياً (ومينفعش يرجع):\n• التقارير، الصب، الأحداث، التكسير، التنبيهات، خروج العربيات، مراقبة الإنتاج، حركة السايلوهات (اعمل جرد بعدها)\n• الصبات المفتوحة والمحفوظة على موبايلات الفنيين والمشرفين\n• ترقيم التقارير يرجع من 1\n\nهيفضل زي ما هو:\n• العملاء، أكواد التطبيق، الفنيين، الحدود\n• التوكن والمفاتيح واللينكات\n• صور الدرايف (تقدر تمسحها بإيدك من فولدر «صور تقارير الجودة»)\n\nمتأكد؟',
    ui.ButtonSet.YES_NO);
  if (r !== ui.Button.YES) return;
  [SH.SUBS, SH.POURS, SH.EVENTS, SH.CUBES, SH.ALERTS, SH.DISPATCH, SH.PROD, SH.SILO, SH.ADM, SH.ACT, SH.BAK].forEach(function (n) {
    var sh = sheet_(n); if (sh && sh.getLastRow() > 1) sh.deleteRows(2, sh.getLastRow() - 1);
  });
  var keep = { TELEGRAM_BOT_TOKEN: 1, ANTHROPIC_API_KEY: 1, GEMINI_API_KEY: 1, SHEET_ID: 1, FOLDER_ID: 1, WEBAPP_URL: 1, APP_SITE_URL: 1, OFFSET: 1, plant_tok: 1, STATION: 1 };
  var props = PropertiesService.getScriptProperties(), all = props.getProperties();
  Object.keys(all).forEach(function (k) { if (!keep[k]) props.deleteProperty(k); });
  setProp_('RESET_AT', String(Date.now()));
  ui.alert('✅ اتمسح. الموبايلات هتمسح الصبات القديمة اللي عليها أول ما تتفتح وعليها نت.');
}

function refreshSheets() { createSheets_(); fixNumCells_(); SpreadsheetApp.getUi().alert('✅ الشيتات اتحدثت. اكتب الفنيين وأكوادهم في شيت «أكواد التطبيق».'); }

function setGeminiKey() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('مفتاح Gemini', 'الصق مفتاح Gemini API (من aistudio.google.com ← Get API key):', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  setProp_('GEMINI_API_KEY', r.getResponseText().trim());
  ui.alert('✅ اتحفظ. علشان تشتغل بـ Gemini: في شيت «الحدود» غيّر MODEL لاسم موديل Gemini (زي gemini-3.8-flash).');
}

function setWebAppUrl() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('رابط صفحة التعديل', 'الصق رابط تطبيق الويب (Web app URL) اللي بينتهي بـ /exec:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var u = r.getResponseText().trim();
  if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(u)) return ui.alert('❌ الرابط لازم يبدأ بـ https://script.google.com ويخلص بـ /exec');
  setProp_('WEBAPP_URL', u);
  ui.alert('✅ اتربط. من دلوقتي هيظهر زرار «عدّل الأرقام بإيدك» تحت كل قراية.');
}

function testConnection() {
  var ui = SpreadsheetApp.getUi(), out = [];
  try { var me = tg_('getMe', {}); out.push(me ? '✅ تليجرام: @' + me.username : '❌ تليجرام: التوكن غلط'); }
  catch (e) { out.push('❌ تليجرام: ' + e.message); }
  if (isGemini_()) {
    try { callGemini_('رد بـ JSON', [{ name: 'ping', description: 'اختبار', input_schema: { type: 'object' } }], 'قول تمام'); out.push('✅ Gemini شغال (' + CFG().MODEL + ')'); }
    catch (e) { out.push('❌ ' + e.message); }
    return ui.alert(out.join('\n'));
  }
  try {
    var res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', { method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'x-api-key': prop_('ANTHROPIC_API_KEY'), 'anthropic-version': '2023-06-01' },
      payload: JSON.stringify({ model: CFG().MODEL || DEFAULTS.MODEL, max_tokens: 10, messages: [{ role: 'user', content: 'قول تمام' }] }) });
    out.push(res.getResponseCode() === 200 ? '✅ Claude شغال' : '❌ Claude: ' + res.getContentText().slice(0, 200));
  } catch (e) { out.push('❌ Claude: ' + e.message); }
  ui.alert(out.join('\n'));
}

// للاختبار خارج جوجل (Node)
if (typeof module !== 'undefined') module.exports = { siteSheetAlerts: siteSheetAlerts, cubeAlerts: cubeAlerts, formatAlerts: formatAlerts,
  summary_: summary_, fmt: fmt, SITE_TOOL: SITE_TOOL, CUBE_TOOL: CUBE_TOOL };


// ======================= السايلوهات: الأسمنت اللي دخل واللي اتصرف =======================
/** كجم أسمنت في المتر من الرتبة: من شيت الخلطات، أو الرقم اللي تحت الشرطة (300/400 = 400) */
var _mixC = null;
function cementKg_(grade) {
  grade = String(grade || '').trim(); if (!grade) return 0;
  if (!_mixC) _mixC = mixes_();
  var m = _mixC.filter(function (x) { return x.code === grade; })[0];
  if (m && Number(m.cement)) return Number(m.cement);
  var p = grade.split('/'); var n = Number(p[p.length - 1]);
  return n >= 150 && n <= 700 ? n : 0;
}
function siloMoves_() {
  var sh = sheet_(SH.SILO);
  if (!sh || sh.getLastRow() < 2) return [];
  var tz = ss_().getSpreadsheetTimeZone() || 'Africa/Cairo';
  function tm(v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'HH:mm') : String(v || ''); }
  function dt(v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v || ''); }
  return sh.getRange(2, 1, sh.getLastRow() - 1, 12).getValues().map(function (r, i) {
    return { row: i + 2, id: String(r[0]), date: dt(r[1]), time: tm(r[2]), silo: String(r[3]).trim(), kind: /بداية/.test(String(r[4])) ? 'بداية' : /جرد/.test(String(r[4])) ? 'جرد' : 'استلام',
      type: String(r[5] || '').trim(), source: String(r[6] || '').trim(), tons: Number(r[7]) || 0, bill: String(r[8] || ''), by: String(r[9] || ''), note: String(r[10] || '') };
  }).filter(function (m) { return m.silo && m.date; });
}
function saveSilo_(u, items) {
  var ra = +(prop_('RESET_AT') || 0), sh = sheet_(SH.SILO), byId = {};
  siloMoves_().forEach(function (m) { byId[m.id] = m; });
  (items || []).forEach(function (it) {
    if (!it || !it.id || (ra && (+it.ts || 0) < ra)) return;
    var row = [it.id, "'" + (it.date || cairoDate_()), "'" + (it.time || nowHM_()), String(it.silo || '').trim(), it.kind === 'بداية' ? 'بداية مدة' : it.kind === 'جرد' ? 'جرد' : 'استلام',
      it.type || '', it.source || '', Number(it.tons) || 0, it.bill || '', u.name, it.note || '', new Date()];
    var ex = byId[it.id];
    if (!/^(cnt|opn)_/.test(it.id) && (!ex || Number(ex.tons) !== Number(it.tons))) logAct_(u, it.kind === 'جرد' ? '📏 جرد سايلو' : '🚛 استلام أسمنت', 'سايلو ' + it.silo + ': ' + it.tons + ' طن ' + (it.source || '') + ' ' + (it.type || ''), it.id);
    if (it.cancelled) { if (ex) sh.deleteRow(ex.row); return; }
    if (ex) sh.getRange(ex.row, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  });
}
/** بيمشي على كل الحركات بالترتيب: اللي دخل الأول يتصرف الأول (طبقات) */
function siloStatus_() {
  var ev = [];
  siloMoves_().forEach(function (m) { ev.push({ k: m.date + ' ' + (m.time || '00:00'), o: m.kind === 'استلام' ? 0 : 2, m: m }); });
  dispatchRows_().forEach(function (d) {
    if (!d.silo || d.status === 'ملغية') return;
    var kg = Number(d.ckg) || cementKg_(d.grade), q = Number(d.qty_m3) || 0;
    if (!kg || !q) return;
    ev.push({ k: d.date + ' ' + (d.exit || '00:00'), o: 1, d: d, t: q * kg / 1000, kg: kg });
  });
  ev.sort(function (a, b) { return a.k < b.k ? -1 : a.k > b.k ? 1 : a.o - b.o; });
  var S = {}, used = {};
  function silo(n) { return S[n] || (S[n] = { silo: n, layers: [], lastKg: 0 }); }
  function lbl(l) { return (l.source || '؟') + (l.type ? ' ' + l.type : ''); }
  function take(s, t) {
    var parts = [];
    while (t > 1e-9 && s.layers.length) {
      var l = s.layers[0], x = Math.min(l.tons, t);
      l.tons -= x; t -= x; if (parts.indexOf(lbl(l)) < 0) parts.push(lbl(l));
      if (l.tons <= 1e-6) s.layers.shift();
    }
    if (t > 1e-9) { s.short = (s.short || 0) + t; parts.push('؟ (السايلو مفيهوش رصيد متسجل)'); }
    return parts;
  }
  ev.forEach(function (e) {
    if (e.o !== 1) {
      var m = e.m, s = silo(m.silo);
      if (m.kind === 'استلام') {
        var last = s.layers[s.layers.length - 1];
        if (last && last.type === m.type && last.source === m.source) last.tons += m.tons;
        else s.layers.push({ type: m.type, source: m.source, tons: m.tons, since: m.date + ' ' + m.time });
      } else {
        var tot = s.layers.reduce(function (a, l) { return a + l.tons; }, 0), diff = m.tons - tot;
        if (diff < 0) take(s, -diff);
        else if (diff > 0) { if (s.layers.length) s.layers[s.layers.length - 1].tons += diff; else s.layers.push({ type: m.type, source: m.source, tons: diff, since: m.date }); }
        s.short = 0;
      }
    } else {
      var s2 = silo(e.d.silo); s2.lastKg = e.kg;
      used[e.d.id] = take(s2, e.t).join(' ← ');
    }
  });
  var out = Object.keys(S).sort().map(function (n) {
    var s = S[n], cur = s.layers[0] || null, nxt = s.layers[1] || null, kg = s.lastKg || 400;
    return { silo: n, total: r1_(s.layers.reduce(function (a, l) { return a + l.tons; }, 0)), kg: kg,
      layers: s.layers.map(function (l) { return { type: l.type, source: l.source, since: l.since, tons: r1_(l.tons), m3: Math.floor(l.tons * 1000 / kg) }; }),
      change: !!(cur && nxt && (cur.type !== nxt.type || cur.source !== nxt.source)), short: s.short ? r1_(s.short) : 0 };
  });
  return { silos: out, used: used };
}
function r1_(x) { return Math.round(x * 10) / 10; }

/** بيكتب الأسمنت المحسوب لكل عربية + يبعت تنبيه قبل ما النوع يتغير ولحظة ما يتغير */
function siloCheck_(dsh) {
  var st = siloStatus_(), C = CFG(), warn = Number(C.SILO_WARN_TONS) || 5;
  dsh = dsh || sheet_(SH.DISPATCH);
  dispatchRows_().forEach(function (d) {
    var u = st.used[d.id];
    if (u === undefined || u === d.cem) return;
    dsh.getRange(d.row, 24).setValue(u);
    if (u.indexOf(' ← ') > 0 && !prop_('silox_' + d.id)) {
      setProp_('silox_' + d.id, '1');
      admins_().forEach(function (a) { send_(a, '🔄 سايلو ' + d.silo + ': العربية ' + d.truck + ' (' + d.client + ' — ' + d.exit + ') فيها أول أسمنت جديد: ' + u + '.\nالعربيات اللي بعدها على النوع الجديد — خد بالك من المكعبات والمية.'); });
    }
  });
  st.silos.forEach(function (s) {
    if (!s.change) return;
    var cur = s.layers[0], nxt = s.layers[1], key = 'silow_' + s.silo + '_' + nxt.source + '_' + nxt.type + '_' + nxt.since;
    if (cur.tons > warn || prop_(key)) return;
    setProp_(key, '1');
    admins_().forEach(function (a) { send_(a, '⚠️ سايلو ' + s.silo + ': فاضل حوالي ' + cur.tons + ' طن ' + (cur.source || '') + ' ' + (cur.type || '') + ' (~' + cur.m3 + ' م³ من خلطة ' + s.kg + ' كجم).\nبعدها هيبدأ ' + (nxt.source || '') + ' ' + (nxt.type || '') + ' — بلّغ المشرف والفني.'); });
  });
}


// ======================= القوايم (عربيات، سواقين، مضخات، مشغلين، رتب) =======================
var _lists = null;
function lists_() {
  if (_lists) return _lists;
  var sh = sheet_(SH.LISTS), o = { trucks: [], drivers: [], pumps: [], operators: [], grades: [], cements: [] };
  function add(a, v) { v = String(v == null ? '' : v).trim(); if (v && a.indexOf(v) < 0) a.push(v); }
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 6).getValues().forEach(function (r) {
    var t = String(r[0]).trim(); if (t && !o.trucks.some(function (x) { return x.t === t; })) o.trucks.push({ t: t, d: String(r[1] || '').trim() });
    add(o.drivers, r[1]); add(o.pumps, r[2]); add(o.operators, r[3]); add(o.grades, r[4]); add(o.cements, r[5]);
  });
  var pairs = [];
  mixes_().forEach(function (m) { add(o.grades, m.grade); add(o.cements, m.cement); if (m.grade && m.cement) pairs.push([String(m.grade), String(m.cement)]); });
  o.pairs = pairs;
  [o.grades, o.cements].forEach(function (a) { a.sort(function (x, y) { return Number(x) - Number(y); }); });
  return (_lists = o);
}


function truckKey_(t) { return String(t || '').toUpperCase().replace(/[\s\-_.]/g, '').replace(/^T(?=\d)/, ''); }
/** نفس العميل حتى لو فيه غلطة حرف (ابماء / ابناء) */
function sameClient_(a, b) {
  a = normName_(a).replace(/\s/g, ''); b = normName_(b).replace(/\s/g, '');
  if (!a || !b) return false;
  if (a === b) return true;
  if (Math.min(a.length, b.length) < 6 || Math.abs(a.length - b.length) > 1) return false;
  var p = [], c = [], i, j;
  for (j = 0; j <= b.length; j++) p[j] = j;
  for (i = 1; i <= a.length; i++) { c = [i]; for (j = 1; j <= b.length; j++) c[j] = Math.min(p[j] + 1, c[j - 1] + 1, p[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)); p = c; }
  return p[b.length] <= 1;
}


/** عربية خرجت: نبعت للفني على تليجرام (فني الموقع المكتوب في الخروج + صاحب الصبة الشغالة لنفس العميل) */
function notifyTechDispatch_(it) {
  var names = [], ml = mixLab_(it.grade), bad = [];
  function addN(n) { n = String(n || '').trim(); if (n && !names.some(function (x) { return sameClient_(x, n); })) names.push(n); }
  addN(it.site_tech);
  openReports_().forEach(function (o) {
    if (!sameClient_(o.client, it.client)) return;
    if (it.site && o.site && normName_(o.site) !== normName_(it.site)) return;
    addN(o.owner);
    if (ml && o.g && (Number(o.g) !== Number(ml.g) || (o.c && ml.c && Number(o.c) !== Number(ml.c)))) bad.push('#' + o.sid + ' ' + o.g + '/' + (o.c || '؟'));
  });
  var warn = bad.length ? '\n🔴 خلطة العربية ' + ml.g + '/' + ml.c + ' والصبة المفتوحة ' + bad.join('، ') + ' — اتأكد قبل الصب!' : '';
  if (warn) admins_().forEach(function (a) { send_(a, '🔴 عربية ' + (it.truck || '؟') + ' خرجت ' + (it.exit || '') + ' لـ ' + (it.client || '') + ' على خلطة ' + it.grade + ' (' + ml.g + '/' + ml.c + ')، والصبة المفتوحة ' + bad.join('، ') + '.\nخرّجها: ' + (it.by || '؟')); });
  if (!names.length) return;
  var tg = users_().filter(function (u) { return u.status === 'موافق' || u.role === 'مدير'; });
  var msg = '🚚 عربية ' + (it.truck || '؟') + (it.driver ? ' (' + it.driver + ')' : '') + ' خرجت من المحطة ' + (it.exit || '') +
    '\nلـ ' + (it.client || '') + (it.site ? ' — ' + it.site : '') + ' · ' + (it.qty_m3 || '؟') + ' م³' + (it.grade ? ' · خلطة ' + it.grade + (ml ? ' (' + ml.g + '/' + ml.c + ')' : '') : '') + (it.ticket ? ' · بون ' + it.ticket : '') +
    (it.samples ? '\nعينات ' + it.samples : '') + warn;
  var sent = {};
  names.forEach(function (n) {
    tg.forEach(function (u) { if (!sent[u.id] && sameClient_(u.name, n)) { sent[u.id] = 1; send_(u.id, msg); } });
  });
}

// ======================= الإضافات: توريد (كجم) وصرف (محطة كجم/م³ + موقع لتر) وجرد (لتر) =======================
function num_(v) { if (v === null || v === undefined || v === '') return ''; var n = Number(String(v).replace(',', '.')); return isNaN(n) ? '' : n; }
function admTypes_() {
  var sh = sheet_(SH.ADMT), o = {};
  if (sh && sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    var t = String(r[0]).trim(), dn = Number(cellNum_(r[1]));
    if (t) o[t] = dn >= 0.8 && dn <= 2.5 ? dn : 1;
  });
  mixes_().forEach(function (m) { var t = String(m.admix_type || '').trim(); if (t && !o[t]) o[t] = 1; });
  return o;
}
function admMoves_() {
  var sh = sheet_(SH.ADM);
  if (!sh || sh.getLastRow() < 2) return [];
  var tz = ss_().getSpreadsheetTimeZone() || 'Africa/Cairo';
  function tm(v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'HH:mm') : String(v || ''); }
  function dt(v) { return v instanceof Date ? Utilities.formatDate(v, tz, 'yyyy-MM-dd') : String(v || ''); }
  return sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().map(function (r, i) {
    return { row: i + 2, id: String(r[0]), date: dt(r[1]), time: tm(r[2]), type: String(r[3]).trim(), kind: /بداية/.test(String(r[4])) ? 'بداية' : /جرد/.test(String(r[4])) ? 'جرد' : 'توريد',
      qty: Number(r[5]) || 0, unit: /لتر/.test(String(r[6])) ? 'لتر' : 'كجم', by: String(r[7] || ''), note: String(r[8] || '') };
  }).filter(function (m) { return m.type && m.date; });
}
function saveAdm_(u, items) {
  var ra = +(prop_('RESET_AT') || 0), sh = sheet_(SH.ADM), byId = {};
  admMoves_().forEach(function (m) { byId[m.id] = m; });
  var known = admTypes_(), tsh = sheet_(SH.ADMT);
  (items || []).forEach(function (it) {
    var t = String((it && it.type) || '').trim();
    if (t && !known[t] && tsh) { tsh.appendRow([t, Number(it.newDens) || 1, 'اتضاف من التطبيق']); known[t] = Number(it.newDens) || 1; }
  });
  (items || []).forEach(function (it) {
    if (!it || !it.id || (ra && (+it.ts || 0) < ra)) return;
    var row = [it.id, "'" + (it.date || cairoDate_()), "'" + (it.time || nowHM_()), String(it.type || '').trim(), it.kind === 'بداية' ? 'بداية مدة' : it.kind === 'جرد' ? 'جرد' : 'توريد',
      Number(it.qty) || 0, it.unit === 'لتر' ? 'لتر' : 'كجم', u.name, it.note || '', new Date()];
    var ex = byId[it.id];
    if (!/^(cnt|opn)_/.test(it.id) && (!ex || Number(ex.qty) !== Number(it.qty))) logAct_(u, it.kind === 'جرد' ? '📏 تصحيح إضافة' : '🧴 توريد إضافات', it.type + ': ' + it.qty + ' ' + (it.unit || 'كجم'), it.id);
    if (it.cancelled) { if (ex) sh.deleteRow(ex.row); return; }
    if (ex) sh.getRange(ex.row, 1, 1, row.length).setValues([row]); else sh.appendRow(row);
  });
}
/** الرصيد الدفتري لكل إضافة بالكيلو واللتر */
function admixStatus_() {
  var dens = admTypes_(), ev = [], st = {}, today = cairoDate_();
  function S(t) { return st[t] || (st[t] = { type: t, dens: dens[t] || 1, kg: 0, inToday: 0, outToday: 0, siteToday: 0, last: null }); }
  admMoves_().forEach(function (m) { ev.push({ k: m.date + ' ' + (m.time || '00:00'), o: m.kind === 'توريد' ? 0 : 2, m: m }); });
  var prod = prodRows_();
  dispatchRows_().forEach(function (d) {
    if (d.status === 'ملغية') return;
    var q = Number(d.qty_m3) || 0, k = d.date + ' ' + (d.exit || '00:00'), ds = prodDose_(d, prod);
    if (ds.t && ds.kg && q) ev.push({ k: k, o: 1, t: ds.t, kg: q * ds.kg, date: d.date });
    if (d.sadm_t && Number(d.sadm_l)) ev.push({ k: k, o: 1, t: d.sadm_t, l: Number(d.sadm_l), date: d.date, site: 1 });
  });
  sadmRows_().forEach(function (x) { if (x.t) ev.push({ k: x.date + ' 23:58', o: 1, t: x.t, l: x.l, date: x.date, site: 1 }); });
  ev.sort(function (a, b) { return a.k < b.k ? -1 : a.k > b.k ? 1 : a.o - b.o; });
  ev.forEach(function (e) {
    if (e.m) {
      var s = S(e.m.type), kg = e.m.unit === 'لتر' ? e.m.qty * s.dens : e.m.qty;
      if (e.m.kind !== 'توريد') { s.kg = kg; s.last = e.m.date + ' ' + e.m.time; }
      else { s.kg += kg; if (e.m.date === today) s.inToday += kg; }
    } else {
      var s2 = S(e.t), kg2 = e.l ? e.l * s2.dens : e.kg;
      s2.kg -= kg2; if (e.date === today) { s2.outToday += kg2; if (e.site) s2.siteToday += kg2; }
    }
  });
  Object.keys(dens).forEach(S);
  return Object.keys(st).sort().map(function (t) {
    var s = st[t]; function r(x) { return Math.round(x * 10) / 10; }
    return { type: t, dens: s.dens, kg: r(s.kg), l: r(s.kg / s.dens), inToday: r(s.inToday), outToday: r(s.outToday), siteToday: r(s.siteToday), last: s.last };
  });
}
// ======================= إضافات الموقع: المشرف بيكتبها للصبة كلها (عميل + موقع + خلطة) في اليوم =======================
var SADM_SH = 'إضافات الموقع';
function sadmSheet_() {
  var ss = ss_(), sh = ss.getSheetByName(SADM_SH);
  if (!sh) { sh = ss.insertSheet(SADM_SH); sh.appendRow(['التاريخ', 'العميل', 'الموقع', 'الخلطة', 'نوع الإضافة', 'الكمية لتر', 'المشرف', 'اتسجل']); sh.setFrozenRows(1); try { sh.setRightToLeft(true); } catch (x) {} }
  return sh;
}
function sadmKey_(client, site, mix) { return [normName_(client).replace(/\s/g, ''), normName_(site).replace(/\s/g, ''), String(mix || '').trim()].join('|'); }
function sadmRows_() {
  var sh = ss_().getSheetByName(SADM_SH); if (!sh || sh.getLastRow() < 2) return [];
  var tz = ss_().getSpreadsheetTimeZone() || 'Africa/Cairo';
  return sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues().map(function (r, i) {
    return { row: i + 2, date: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0] || ''), client: String(r[1] || ''), site: String(r[2] || ''),
      mix: String(r[3] instanceof Date ? cellNum_(r[3]) : r[3] || '').trim(), t: String(r[4] || '').trim(), l: Number(cellNum_(r[5])) || 0, by: String(r[6] || '') };
  }).filter(function (x) { return x.date && x.l; });
}
/** items = [{client, site, mix, t, l}] — نفس العميل والموقع والخلطة في نفس اليوم بيتعدل مش بيتكرر */
function saveSadm_(u, date, items) {
  var sh = sadmSheet_(), have = {}, n = 0;
  if (sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(function (r, i) {
    var dt = r[0] instanceof Date ? Utilities.formatDate(r[0], ss_().getSpreadsheetTimeZone() || 'Africa/Cairo', 'yyyy-MM-dd') : String(r[0] || '');
    have[dt + '#' + sadmKey_(r[1], r[2], r[3] instanceof Date ? cellNum_(r[3]) : r[3])] = i + 2;
  });
  (items || []).forEach(function (it) {
    var l = num_(it.l), t = String(it.t || '').trim(), row = have[date + '#' + sadmKey_(it.client, it.site, it.mix)];
    if (l !== '' && l > 0 && !t) throw new Error('اختار نوع الإضافة لـ ' + it.client);
    var vals = ["'" + date, it.client || '', it.site || '', "'" + String(it.mix || ''), t, l === '' ? 0 : l, u.name, new Date()];
    if (row) sh.getRange(row, 1, 1, 8).setValues([vals]); else if (l) { sh.appendRow(vals); have[date + '#' + sadmKey_(it.client, it.site, it.mix)] = sh.getLastRow(); } else return;
    n++; logAct_(u, '🧴 إضافات موقع', date + ' · ' + (it.client || '') + (it.site ? ' — ' + it.site : '') + ' · خلطة ' + (it.mix || '') + ' · ' + (l || 0) + ' لتر ' + t);
  });
  return n;
}

/** الجرد اليومي: الفعلي لكل سايلو (طن) ولكل إضافة (لتر) — بيسجّل جرد وبيبعت الفرق */
function saveCount_(u, c) {
  c = c || {}; var date = c.date || cairoDate_(), time = c.time || nowHM_(), ts = Date.now();
  var silos = siloStatus_().silos, adm = admixStatus_(), lines = [], bad = false, pct = Number(CFG().COUNT_DIFF_PCT) || 3, rep = [];
  var led = {}; try { bookLedger_().forEach(function (x) { led[x.cat + '|' + x.name] = x; }); } catch (e) { console.warn('ledger ' + e); }
  function r1(x) { return Math.round(x * 10) / 10; }
  function line(name, book, act, unit, lk) {
    var L = led[lk]; if (L && L.opened) book = L.book;   // الدفتري من بداية المدة (مش من آخر جرد)
    var d = r1(act - book), p = book ? Math.abs(d) / Math.abs(book) * 100 : (act ? 100 : 0), red = p > pct && Math.abs(d) > 0.05;
    if (red) bad = true;
    var w = Math.abs(d) < 0.05 ? 'مطابق' : d < 0 ? 'عجز ' + r1(-d) : 'زيادة ' + d;
    rep.push({ name: name, book: book, act: act, diff: d, pct: r1(p), unit: unit, red: red, word: w });
    lines.push((red ? '🔴 ' : '✅ ') + name + ': دفتري ' + book + ' · فعلي ' + act + ' ' + unit + ' ← ' + w + (book && Math.abs(d) >= 0.05 ? ' (' + r1(p) + '%)' : ''));
  }
  function ok(v) { return !(v === '' || v === null || v === undefined || isNaN(Number(v))); }
  var siloItems = [], admItems = [];
  (c.silos || []).forEach(function (x) {
    if (!ok(x.tons)) return;
    var b = silos.filter(function (s) { return String(s.silo) === String(x.silo); })[0], cur = b && b.layers[b.layers.length - 1];
    line('سايلو ' + x.silo, b ? b.total : 0, Number(x.tons), 'طن', 's|' + String(x.silo).trim());
    siloItems.push({ id: 'cnt_' + ts + '_s' + x.silo, ts: ts, date: date, time: time, silo: x.silo, kind: 'جرد', tons: Number(x.tons), type: cur ? cur.type : '', source: cur ? cur.source : '', note: 'جرد يومي' });
  });
  (c.admix || []).forEach(function (x) {
    if (!ok(x.l)) return;
    var b = adm.filter(function (s) { return s.type === x.type; })[0];
    line('إضافة ' + x.type, b ? b.l : 0, Number(x.l), 'لتر', 'a|' + x.type);
    admItems.push({ id: 'cnt_' + ts + '_a' + x.type, ts: ts, date: date, time: time, type: x.type, kind: 'جرد', qty: Number(x.l), unit: 'لتر', note: 'جرد يومي' });
  });
  if (!lines.length) throw new Error('مفيش أرقام في الجرد');
  saveSilo_(u, siloItems); saveAdm_(u, admItems);
  var msg = (bad ? '🔴' : '📋') + ' الجرد اليومي ' + date + ' ' + time + ' — ' + u.name + '\n' + lines.join('\n');
  admins_().forEach(function (a) { send_(a, msg); });
  logAct_(u, '📋 الجرد اليومي', lines.join(' | ').slice(0, 450), '');
  return rep;
}


/* ===================== الدفتري والفعلي =====================
 * الدفتري = بداية المدة + التوريد − الاستهلاك (العربيات: الكمية × أسمنت الخلطة / جرعة الإضافة) — الجرد ما بيغيّروش.
 * الفعلي = الجرد (يومي/أسبوعي) → الفرق = الفعلي − الدفتري (عجز / زيادة). لو مفيش «بداية مدة» أول جرد هو البداية. */
function bookLedger_() {
  var ev = [], dens = admTypes_();
  siloMoves_().forEach(function (m) { ev.push({ k: m.date + ' ' + (m.time || '00:00'), o: m.kind === 'بداية' ? -1 : m.kind === 'جرد' ? 2 : 0, cat: 's', name: m.silo, kind: m.kind, q: m.tons, at: m.date + ' ' + m.time, by: m.by }); });
  admMoves_().forEach(function (m) { var dd = dens[m.type] || 1, l = m.unit === 'لتر' ? m.qty : m.qty / dd; ev.push({ k: m.date + ' ' + (m.time || '00:00'), o: m.kind === 'بداية' ? -1 : m.kind === 'جرد' ? 2 : 0, cat: 'a', name: m.type, kind: m.kind === 'توريد' ? 'استلام' : m.kind, q: l, at: m.date + ' ' + m.time, by: m.by }); });
  var prod = prodRows_();
  dispatchRows_().forEach(function (d) {
    if (d.status === 'ملغية') return;
    var q = Number(d.qty_m3) || 0, k = d.date + ' ' + (d.exit || '00:00'); if (!q) return;
    var kg = Number(d.ckg) || cementKg_(d.grade); if (d.silo && kg) ev.push({ k: k, o: 1, cat: 's', name: String(d.silo).trim(), kind: 'صرف', q: q * kg / 1000 });
    var ds = prodDose_(d, prod); if (ds.t && ds.kg) ev.push({ k: k, o: 1, cat: 'a', name: ds.t, kind: 'صرف', q: q * ds.kg / (dens[ds.t] || 1) });
    if (d.sadm_t && Number(d.sadm_l)) ev.push({ k: k, o: 1, cat: 'a', name: d.sadm_t, kind: 'صرف', q: Number(d.sadm_l) });
  });
  sadmRows_().forEach(function (x) { if (x.t) ev.push({ k: x.date + ' 23:58', o: 1, cat: 'a', name: x.t, kind: 'صرف', q: x.l }); });
  ev.sort(function (a, b) { return a.k < b.k ? -1 : a.k > b.k ? 1 : a.o - b.o; });
  var st = {}, pct = Number(CFG().COUNT_DIFF_PCT) || 3;
  function r1(x) { return Math.round(x * 10) / 10; }
  ev.forEach(function (e) {
    var key = e.cat + '|' + e.name, s = st[key] || (st[key] = { cat: e.cat, name: e.name, unit: e.cat === 's' ? 'طن' : 'لتر', opened: false, book: 0, inQ: 0, outQ: 0, inS: 0, outS: 0, counts: [] });
    if (e.kind === 'بداية') { s.opened = true; s.book = e.q; s.open = { at: e.at, q: r1(e.q), by: e.by }; s.inQ = s.outQ = s.inS = s.outS = 0; s.counts = []; return; }
    if (e.kind === 'جرد' && !s.opened) { s.opened = true; s.book = e.q; s.open = { at: e.at, q: r1(e.q), by: e.by, auto: true }; s.inQ = s.outQ = s.inS = s.outS = 0; return; }
    if (!s.opened) return;
    if (e.kind === 'استلام') { s.book += e.q; s.inQ += e.q; s.inS += e.q; }
    else if (e.kind === 'صرف') { s.book -= e.q; s.outQ += e.q; s.outS += e.q; }
    else if (e.kind === 'جرد') {
      var d = e.q - s.book, p = s.book ? Math.abs(d) / Math.abs(s.book) * 100 : 0, prev = s.counts[s.counts.length - 1];
      s.counts.push({ at: e.at, by: e.by, book: r1(s.book), act: r1(e.q), diff: r1(d), pct: r1(p), red: p > pct && Math.abs(d) > 0.05, inS: r1(s.inS), outS: r1(s.outS), step: prev ? r1(d - prev.diffRaw) : r1(d), diffRaw: d });
      s.inS = s.outS = 0;
    }
  });
  return Object.keys(st).sort().map(function (k) {
    var s = st[k], last = s.counts[s.counts.length - 1] || null;
    return { cat: s.cat, name: s.name, unit: s.unit, opened: s.opened, open: s.open || null, inQ: r1(s.inQ), outQ: r1(s.outQ), book: r1(s.book),
      counts: s.counts.slice(-40).map(function (c) { delete c.diffRaw; return c; }), last: last ? { at: last.at, act: last.act, book: last.book, diff: last.diff, pct: last.pct, red: last.red } : null };
  });
}
/** بداية المدة: المشرف/المدير بيكتب الرصيد الفعلي اللي هيبدأ منه الحساب */
function saveOpening_(u, c) {
  c = c || {}; var date = c.date || cairoDate_(), time = c.time || nowHM_(), ts = Date.now(), si = [], ai = [], L = [];
  function ok(v) { return !(v === '' || v === null || v === undefined || isNaN(Number(v))); }
  var silos = siloStatus_().silos;
  (c.silos || []).forEach(function (x) { if (!ok(x.tons)) return; var b = silos.filter(function (s) { return String(s.silo) === String(x.silo); })[0], cur = b && b.layers[b.layers.length - 1];
    si.push({ id: 'opn_' + ts + '_s' + x.silo, ts: ts, date: date, time: time, silo: x.silo, kind: 'بداية', tons: Number(x.tons), type: cur ? cur.type : '', source: cur ? cur.source : '', note: 'بداية مدة' }); L.push('سايلو ' + x.silo + ': ' + x.tons + ' طن'); });
  (c.admix || []).forEach(function (x) { if (!ok(x.l)) return; ai.push({ id: 'opn_' + ts + '_a' + x.type, ts: ts, date: date, time: time, type: x.type, kind: 'بداية', qty: Number(x.l), unit: 'لتر', note: 'بداية مدة' }); L.push(x.type + ': ' + x.l + ' لتر'); });
  if (!L.length) throw new Error('اكتب رقم واحد على الأقل');
  saveSilo_(u, si); saveAdm_(u, ai);
  logAct_(u, '📌 بداية مدة', date + ' ' + time + ' — ' + L.join(' · '), '');
  admins_().forEach(function (a) { send_(a, '📌 بداية مدة جديدة ' + date + ' ' + time + ' — ' + u.name + '\n' + L.join('\n') + '\nالدفتري هيتحسب من هنا (+ التوريد − الاستهلاك).'); });
  return true;
}
/** جرعة إضافة المحطة لعربية: من سجل مراقبة الإنتاج (QC-F-25) لنفس العميل والخلطة —
 *  آخر سطر (أساسي أو تعديل) وقته قبل خروج العربية؛ لو العميل اتسجل بعد أول عربية ناخد السطر الأساسي؛ وإلا الخلطة */
function prodDose_(d, prod) {
  var ex = d.exit || '23:59', best = null, first = null;
  (prod || []).forEach(function (o) {
    if (o.date !== d.date || !sameClient_(o.client, d.client)) return;
    if (d.grade && o.mix && String(o.mix).trim() !== String(d.grade).trim()) return;
    if (o.admix === '' || o.admix === null || o.admix === undefined) return;
    if (!o.adj && (!first || String(o.time) < String(first.time))) first = o;
    if (String(o.time || '00:00') <= ex && (!best || String(o.time) >= String(best.time))) best = o;
  });
  var o = best || first;
  if (!o && d.grade) {   // مفيش سطر للعميل ده النهارده: جرعة نفس الخلطة النهارده لأي عميل (الجرعة بتمشي بالخلطة في اليوم)
    var b2 = null, f2 = null;
    (prod || []).forEach(function (x) {
      if (x.date !== d.date || !x.mix || String(x.mix).trim() !== String(d.grade).trim()) return;
      if (x.admix === '' || x.admix === null || x.admix === undefined) return;
      if (!f2 || String(x.time) < String(f2.time)) f2 = x;
      if (String(x.time || '00:00') <= ex && (!b2 || String(x.time) >= String(b2.time))) b2 = x;
    });
    var o2 = b2 || f2;
    if (o2) return { row: o2, t: String(o2.admix_type || '').trim() || mixAdmT_(d.grade), kg: Number(o2.admix) || 0, src: 'QC-F-25 نفس الخلطة (' + o2.client + ')', other: o2.client };
  }
  if (!o) (prod || []).forEach(function (x) {   // مفيش سطر النهارده: آخر جرعة اتكتبت لنفس العميل والخلطة قبل كده
    if (!(x.date < d.date) || !sameClient_(x.client, d.client)) return;
    if (!d.grade || !x.mix || String(x.mix).trim() !== String(d.grade).trim()) return;
    if (x.admix === '' || x.admix === null || x.admix === undefined) return;
    if (!o || x.date > o.date || (x.date === o.date && String(x.time) > String(o.time))) o = x;
  });
  if (o && o.date !== d.date) return { row: o, t: String(o.admix_type || '').trim() || mixAdmT_(d.grade), kg: Number(o.admix) || 0, src: 'QC-F-25 من ' + o.date, old: o.date };
  if (o) return { row: o, t: String(o.admix_type || '').trim() || mixAdmT_(d.grade), kg: Number(o.admix) || 0, src: 'QC-F-25' + (o.adj ? ' تعديل ' + o.adj : '') + ' ' + (o.time || '') };
  var m = (_mixC || (_mixC = mixes_())).filter(function (x) { return x.code === String(d.grade || '').trim(); })[0];
  if (m && Number(m.admix)) return { t: String(m.admix_type || '').trim(), kg: Number(m.admix), src: 'الخلطة' };
  return { t: '', kg: 0, src: '' };
}
function mixLab_(g) { var m = (_mixC || (_mixC = mixes_())).filter(function (x) { return x.code === String(g || '').trim(); })[0]; return m ? { g: m.grade, c: m.cement } : null; }
function mixAdmT_(g) { var m = (_mixC || (_mixC = mixes_())).filter(function (x) { return x.code === String(g || '').trim(); })[0]; return m ? String(m.admix_type || '').trim() : ''; }
/** بيكتب جرعة كل عربية النهارده/امبارح في شيت خروج العربيات (للمراجعة) */
function admWrite_() {
  var sh = sheet_(SH.DISPATCH), prod = prodRows_(), today = cairoDate_(), y = cairoDate_(new Date(Date.now() - 86400000));
  dispatchRecent_().forEach(function (d) {
    if (d.date !== today && d.date !== y) return;
    var ds = prodDose_(d, prod);
    if (String(d.adm_t) !== String(ds.t) || Number(d.adm_kg || 0) !== ds.kg) sh.getRange(d.row, 25, 1, 2).setValues([[ds.t, ds.kg || '']]);
  });
}

// ======================= تقرير الإنتاجية والاستهلاك F-EGYMIX-QC-P-01-13 (يوم من 12 بالليل لـ 12 بالليل) =======================
/** "ابناء سينا سولار" → العميل "ابناء سينا" والملاحظة "سولار" (لو فيه عميل في القايمة اسمه أول الاسم) */
function splitClient_(name) {
  name = String(name || '').trim(); var n = normName_(name), best = '';
  var w = name.split(/\s+/);
  clients_().forEach(function (p) {
    var q = normName_(p), k = String(p).trim().split(/\s+/).length; if (!q || q === n || w.length <= k) return;
    // «ابماء سينا عبيد» = «ابناء سينا» + عبيد (غلطة حرف في اسم العميل)
    if ((n.indexOf(q + ' ') === 0 || sameClient_(w.slice(0, k).join(' '), p)) && q.length > normName_(best).length) best = p;
  });
  if (!best) return { client: name, sub: '' };
  return { client: best, sub: name.split(/\s+/).slice(best.split(/\s+/).length).join(' ') };
}
/** إنتاج الشهر قبل ما التطبيق يبدأ: سطر في شيت «الحدود» مفتاحه OPEN_2026-11 والقيمة في العمود التالت */
function monthOpen_(month) {
  var sh = ss_().getSheetByName(SH.LIMITS), v = 0; if (!sh || sh.getLastRow() < 2) return 0;
  sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues().forEach(function (r) { if (String(r[0]).trim() === 'OPEN_' + month) v = Number(r[2] instanceof Date ? cellNum_(r[2]) : r[2]) || 0; });
  return v;
}
function prodReport_(date) {
  date = date || cairoDate_();
  var prod = prodRows_(), mixes = mixes_(), groups = {}, order = [], pumps = L_pumps_(), subH = null, month = date.slice(0, 7), monthBefore = monthOpen_(date.slice(0, 7)), wd = {};
  function mixOf(code) { return mixes.filter(function (m) { return m.code === String(code || '').trim(); })[0] || {}; }
  dispatchRows_().forEach(function (d) {
    if (d.status === 'ملغية') return;
    var q = Number(d.qty_m3) || 0, hh = null, hit = null;
    if (d.date.slice(0, 7) === month && d.date <= date) {
      // الكمية اللي اتصبت فعلاً (من السايت شيت) زي التقرير اليدوي — لو أقل من اللي خرج (عربية صبت جزء والباقي رجع)
      if (!subH) subH = subHeaders_();
      hh = !d.notech && d.sid ? subH[String(d.sid)] || null : null;
      if (!hh && !d.notech) hh = pourAt_(subH, d);
      hit = hh ? rowOf_(hh, d) : null;
    }
    // الإنتاج = اللي خرج من المحطة. لو السايت شيت أقل، ده غالباً كمية الخروج غلط — بنكتب تنبيه بس
    var q0 = (hit && hit.q > 0 && hit.q < q) ? hit.q : q;
    if (d.date.slice(0, 7) === month && d.date < date) { monthBefore += q; wd[d.date] = 1; }
    if (d.date === date && q) wd[d.date] = 1;
    if (d.date !== date) return;
    var sc = splitClient_(d.client), ds = prodDose_(d, prod), pr = ds.row || {}, m = mixOf(d.grade);
    // سطر جديد بس لو الجرعة أو الخامات اتغيرت (مش لمجرد إن الجرعة جاية من سطر QC-F-25 تاني بنفس الرقم)
    var key = [normName_(sc.client), normName_(d.site), d.grade, ds.kg || '', ds.t || '', pr.cement || '', pr.water || '', sc.sub].join('|');
    var g = groups[key];
    if (!g) {
      g = groups[key] = { client: sc.client, site: d.site, sub: sc.sub, mix: d.grade, grade: pr.grade || m.grade || '', cement: pr.cement || m.cement || '', ctype: pr.cement_type || m.cement_type || '',
        agg1: pr.agg1 || m.agg1 || '', agg2: pr.agg2 || m.agg2 || '', sand: pr.sand || m.sand || '', water: pr.water || m.water || '',
        adm: ds.kg || '', admT: ds.t || '', qty: 0, siteL: 0, siteT: '', pumps: {}, trucks: 0, adj: pr.adj || 0,
        akey: sadmKey_(d.client, d.site, d.grade), fullClient: d.client,
        warn: [!String(d.grade || '').trim() ? 'الخلطة مش متحددة في الخروج' : '', ds.old ? 'الإضافات من QC-F-25 يوم ' + ds.old : '', ds.other ? 'الإضافات من QC-F-25 بتاع ' + ds.other : '', !ds.kg ? 'مفيش جرعة إضافات في QC-F-25' : ''].filter(Boolean) };
      order.push(key);
    }
    g.qty += q; g.trucks++; if (q0 < q) { g.out = (g.out || 0) + (q - q0); (g.outT = g.outT || []).push((d.truck || '') + ' ' + (d.exit || '') + ': خروج ' + q + ' / سايت شيت ' + q0); }
    if (Number(d.sadm_l)) { g.siteL += Number(d.sadm_l); g.siteT = d.sadm_t || g.siteT; }
    // المضخة من السايت شيت
    var pm = '؟';
    if (d.notech) pm = d.method === 'مضخة' ? (d.pump || '؟') : 'مزراب';
    var h = hh;   // الصبة: المربوطة، أو اللي كانت شغالة لنفس العميل والموقع وقت خروجها
    if (h) pm = /مزراب|مباشر|سقوط|زلاقة/.test(String(h.pour_method || '')) ? 'مزراب' : (pumpOf_(h, d) || '؟');
    if (pm !== '؟' && pm !== 'مزراب' && pumps.indexOf(pm) < 0) pumps.push(pm);
    g.pumps[pm] = (g.pumps[pm] || 0) + q;
  });
  var rows = order.map(function (k) { return groups[k]; }), sa = {};
  sadmRows_().forEach(function (x) { if (x.date === date) sa[sadmKey_(x.client, x.site, x.mix)] = x; });
  var seenK = {};
  rows.forEach(function (g) {   // إضافة الموقع للصبة كلها: بتتكتب على أول سطر للعميل والخلطة دي
    if (g.out) g.warn = (g.warn || []).concat(['السايت شيت أقل من الخروج: ' + g.outT.join('، ') + ' — صحح كمية الخروج لو اتحمّلت أقل']);
    if (seenK[g.akey]) { g.sadmFirst = false; return; }
    seenK[g.akey] = 1; g.sadmFirst = true;
    var x = sa[g.akey]; if (x) { g.siteL += x.l; g.siteT = x.t || g.siteT; g.sadmL = x.l; g.sadmT = x.t; g.sadmBy = x.by; }
  });
  var total = rows.reduce(function (a, g) { return a + g.qty; }, 0), day = +date.slice(8, 10) || 1;   // زي التقرير اليدوي: تراكمي الشهر ÷ رقم اليوم في الشهر
  return { date: date, rows: rows, pumps: pumps, total: total, monthBefore: monthBefore, cum: monthBefore + total, avg: Math.round((monthBefore + total) / day * 10) / 10, days: day,
    hasUnknown: rows.some(function (g) { return g.pumps['؟']; }) };
}
function L_pumps_() { try { return lists_().pumps.slice(); } catch (x) { return []; } }
function prodRepUrl_(date) { var u = plantUrl_(date); return u ? u.replace('?plant=', '?prodrep=') : null; }
function prodRepPage_(date) {
  var R = prodReport_(date), P = R.pumps.slice(), extra = R.hasUnknown ? ['؟'] : [];
  function e(v) { return v === null || v === undefined ? '' : String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;'); }
  function n(v) { return v ? Math.round(v * 100) / 100 : ''; }
  var pc = P.concat(['مزراب']).concat(extra);
  var head = '<tr><th rowspan="3">م</th><th rowspan="3">اسم العميل</th><th rowspan="3">عنوان الموقع</th><th colspan="3">الكمية م³</th><th rowspan="2">الإجهاد</th><th rowspan="2">كود</th>' +
    '<th colspan="2">الأسمنت كجم</th><th colspan="2">السن كجم</th><th rowspan="2">رمل كجم/م³</th><th rowspan="2">مياه كجم/م³</th><th colspan="2">إضافات بالمحطة كجم/م³</th><th colspan="2">إضافات بموقع العميل</th>' +
    '<th colspan="' + pc.length + '">طريقة الصب</th><th rowspan="3">ملاحظات</th></tr>' +
    '<tr><th rowspan="2">B.P1</th><th rowspan="2">B.P2</th><th rowspan="2">الإجمالي</th><th>المحتوى</th><th>النوع</th><th>D1</th><th>D2</th><th>كمية</th><th>نوع</th><th>لتر</th><th>نوع</th>' +
    pc.map(function (p) { return '<th rowspan="2" class="pm">' + e(p) + '</th>'; }).join('') + '</tr>' +
    '<tr><th>كجم/سم²</th><th>الخلطة</th><th colspan="10"></th></tr>';
  var body = R.rows.map(function (g, i) {
    return '<tr><td>' + (i + 1) + '</td><td class="c">' + e(g.client) + '</td><td>' + e(g.site) + '</td><td>' + n(g.qty) + '</td><td>0</td><td><b>' + n(g.qty) + '</b></td><td>' + e(g.grade) + '</td><td>' + e(g.mix) +
      '</td><td>' + e(g.cement) + '</td><td>' + e(g.ctype) + '</td><td>' + e(g.agg1) + '</td><td>' + e(g.agg2) + '</td><td>' + e(g.sand) + '</td><td>' + e(g.water) + '</td><td>' + e(g.adm) + '</td><td>' + e(g.admT) +
      '</td><td>' + (g.siteL ? n(g.siteL) : '') + '</td><td>' + (g.siteL ? e(g.siteT) : '') + '</td>' + pc.map(function (p) { return '<td>' + (g.pumps[p] ? n(g.pumps[p]) : '') + '</td>'; }).join('') +
      '<td class="c">' + e([g.sub, g.adj ? 'بعد تعديل ' + g.adj : ''].concat(g.warn || []).filter(Boolean).join(' · ')) + '</td></tr>';
  }).join('');
  var cols = 19 + pc.length;
  for (var k = R.rows.length; k < 15; k++) body += '<tr>' + new Array(cols + 1).join('<td>&nbsp;</td>') + '</tr>';
  var html = '<!DOCTYPE html><html dir="rtl"><head><meta charset="utf-8"><title>تقرير الإنتاجية ' + e(R.date) + '</title><style>' +
    '@page{size:A4 landscape;margin:7mm}body{font-family:Tahoma,Arial;font-size:10px;margin:0;color:#000}.top{display:flex;justify-content:space-between;align-items:flex-start}' +
    '.ttl{border:2px solid #000;padding:3px 24px;font-size:14px;font-weight:bold;display:inline-block}table{width:100%;border-collapse:collapse;margin-top:5px}' +
    'th,td{border:1px solid #000;padding:2px;text-align:center;height:15px}th{background:#dde6f0;font-size:9px}td{font-weight:bold;color:#0b3d91}td.c{text-align:right}th.pm{font-size:8px;writing-mode:horizontal-tb}' +
    '.tot td{background:#eee;color:#000}.sg{display:flex;justify-content:space-around;margin-top:22px;font-weight:bold}.no{text-align:center;margin:6px}@media print{.no{display:none}}</style></head><body>' +
    '<div class="no"><button onclick="print()" style="font-size:18px;padding:6px 30px">🖨 طباعة</button></div>' +
    '<div class="top"><div>شركة ايجي مكس للخرسانة الجاهزة<br>إدارة مراقبة الجودة<br>محطة: موقع رفح - مشروع البيوت البدوية</div>' +
    '<div style="text-align:center"><div class="ttl">تقرير الإنتاجية والاستهلاك</div><div style="margin-top:4px">التاريخ: <b>' + e(R.date.split('-').reverse().join('/')) + '</b> (من 12 بالليل لـ 12 بالليل)</div></div>' +
    '<div style="font-weight:bold">EGY MIX<br><span style="font-size:8px;font-weight:normal">F-EGYMIX-QC-P-01-13</span></div></div>' +
    '<table>' + head + body +
    '<tr class="tot"><td colspan="3">إنتاج اليوم</td><td>' + n(R.total) + '</td><td>0</td><td>' + n(R.total) + '</td><td colspan="6">تراكمي الشهر (قبل اليوم): ' + (n(R.monthBefore) || 0) + '</td>' +
    '<td colspan="6">تراكمي حتى تاريخه: ' + n(R.cum) + '</td><td colspan="' + (pc.length + 1) + '">متوسط اليوم: ' + n(R.avg) + ' م³</td></tr></table>' +
    (R.hasUnknown ? '<p style="font-size:9px">؟ = عربيات مش مربوطة بسايت شيت (مش معروف اتصبت بأنهي مضخة).</p>' : '') +
    '<p>ملاحظات: ..............................................................................................................................</p>' +
    '<div class="sg"><span>محاسب الموقع</span><span>التشغيل</span><span>مهندس الجودة</span><span>يعتمد / مدير المحطة</span></div></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('تقرير الإنتاجية ' + R.date);
}
function prodRepLink() {
  var ui = SpreadsheetApp.getUi(), r = ui.prompt('تقرير الإنتاجية والاستهلاك', 'التاريخ (سيبه فاضي للنهارده) زي 2026-11-23:', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var url = prodRepUrl_(r.getResponseText().trim() || cairoDate_());
  if (!url) return ui.alert('❌ اعمل «3) ربط صفحة التعديل» الأول.');
  ui.showModalDialog(HtmlService.createHtmlOutput('<div dir="rtl" style="font-family:Tahoma"><a href="' + url + '" target="_blank" style="font-size:18px">🖨 افتح تقرير الإنتاجية للطباعة</a></div>').setWidth(400).setHeight(100), 'F-01-13');
}


/** جوجل شيت ساعات بيقلب الرقم العشري لتاريخ (1.18 → 18 يناير). بنرجّعه رقم تاني */
var _tzC = null;
function cellNum_(v) {
  if (v instanceof Date) {
    var tz = _tzC || (_tzC = ss_().getSpreadsheetTimeZone() || 'Africa/Cairo');
    return Number(Utilities.formatDate(v, tz, 'M') + '.' + Utilities.formatDate(v, tz, 'd'));
  }
  if (typeof v === 'string') { var n = Number(v.replace(',', '.').trim()); return v.trim() === '' || isNaN(n) ? v : n; }
  return v;
}
/** بيصلّح الخلايا اللي اتقلبت تواريخ في «الإضافات» و«الخلطات» وبيخلي الأعمدة نص عشان ده ميتكررش */
function fixNumCells_() {
  [[SH.ADMT, 2, 2], [SH.MIXES, 2, 9], [SH.LIMITS, 3, 3]].forEach(function (x) {
    var sh = sheet_(x[0]); if (!sh) return;
    var n = Math.max(sh.getMaxRows() - 1, 1), rg = sh.getRange(2, x[1], n, x[2] - x[1] + 1), v = rg.getValues(), ch = false;
    v = v.map(function (r) { return r.map(function (c) { if (c instanceof Date) { ch = true; return String(cellNum_(c)); } return c === '' ? '' : String(c); }); });
    rg.setNumberFormat('@');
    if (ch || true) rg.setValues(v);
  });
}

/** هيدر كل السايت شيتات مرة واحدة (أسرع من getSub_ لكل عربية) */
/** مضخة العربية دي في الصبة: سطرها (نفس العربية ووقت الخروج) ← وإلا آخر سطر خرج قبلها ← وإلا رقم المضخة في الشيت */
/** سطر العربية دي في الصبة (بالربط أو نفس العربية ووقت الخروج) */
function rowOf_(h, d) {
  var R = h._rows || [], ex = toMin(d.exit), tk = truckKey_(d.truck), hit = null;
  R.forEach(function (r) { if (r.did && r.did === d.id) hit = r; });
  if (!hit && ex !== null) R.forEach(function (r) { if (!hit && r.tk === tk && r.ex !== null && Math.min(Math.abs(r.ex - ex), 1440 - Math.abs(r.ex - ex)) <= 15) hit = r; });
  return hit;
}
function pumpOf_(h, d) {
  var R = h._rows || [], ex = toMin(d.exit), hit = rowOf_(h, d);
  if (!hit && ex !== null && d.date) {
    var q = d.date.split('-'), t = Date.UTC(+q[0], +q[1] - 1, +q[2]) + (ex - 120) * 60000;
    R.forEach(function (r) { if (r.ms !== null && r.ms <= t && (!hit || r.ms >= hit.ms)) hit = r; });
  }
  return String((hit && hit.p) || h.pump_id || '').trim();
}
/** الصبة (سايت شيت) اللي كانت مفتوحة لنفس العميل والموقع وقت خروج العربية — لو واحدة بس */
function pourAt_(subH, d) {
  var ex = toMin(d.exit); if (ex === null || !d.date) return null;
  var p = d.date.split('-'), t = Date.UTC(+p[0], +p[1] - 1, +p[2]) + (ex - 120) * 60000, c = [];
  Object.keys(subH).forEach(function (k) {
    var h = subH[k], m = h._k; if (!m || m.kind !== 'سايت شيت' || !m.created) return;
    if (!sameClient_(h.client || m.client, d.client)) return;
    if (d.site && h.site && normName_(d.site) !== normName_(h.site)) return;
    if (m.created > t + 30 * 60000) return;            // اتفتحت بعد خروج العربية
    if (m.end !== null && m.end < t) return;           // كانت خلصت قبلها
    if (m.end === null && t - m.created > 48 * 3600000) return;
    c.push(h);
  });
  return c.length === 1 ? c[0] : null;
}
function subHeaders_() {
  var sh = sheet_(SH.SUBS), o = {};
  if (!sh || sh.getLastRow() < 2) return o;
  sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().forEach(function (v) {
    if (!v[9]) return;
    try {
      var d = JSON.parse(v[9]), h = d.header || {};
      // للعربيات اللي مش مربوطة: الصبة كانت مفتوحة امتى (من إنشائها لآخر عربية خلصت)
      var cr = v[1] instanceof Date ? v[1].getTime() : null, rows = d.rows || [], dts = inferDates_(rows, h.date), endT = null;
      rows.forEach(function (r, i) {
        var t = toMin(r.end || r.start || r.arrival), ds = dts[i]; if (t === null || !ds) return;
        var p = ds.split('-'), ms = Date.UTC(+p[0], +p[1] - 1, +p[2]) + (t - 120) * 60000;   // القاهرة = UTC+2
        if (endT === null || ms > endT) endT = ms;
      });
      h._k = { sid: v[0], client: v[4] || h.client, site: h.site, created: cr, end: v[5] === 'مأكد' ? endT : null, kind: v[3] };
      // المضخة لكل عربية: رقم المضخة في الشيت، وبعدها «تغيير المضخة» (أو نص قديم زي «المضخة 47B»)
      var ch = (d.events || []).map(function (e) {
        var pid = e.pump_id || '';
        if (!pid && e.type === 'pump_move' && /تغي[يى]?ر/.test(String(e.text || '') + String(e.cause || ''))) {
          var mm = String(e.element || e.text || '').match(/المضخ[ةه]\s*([A-Za-z]?\d+\s?[A-Za-z]?)/); if (mm) pid = mm[1].replace(/\s/g, '').toUpperCase();
        }
        return pid ? { a: Number(e.after_row) || 0, p: String(pid) } : null;
      }).filter(Boolean).sort(function (x, y) { return x.a - y.a; });
      h._rows = rows.map(function (r, i) {
        var pm = String(h.pump_id || '').trim(); ch.forEach(function (c) { if (i + 1 > c.a) pm = c.p; });
        var t = toMin(r.exit), ds = dts[i], ms = null;
        if (t !== null && ds) { var q = ds.split('-'); ms = Date.UTC(+q[0], +q[1] - 1, +q[2]) + (t - 120) * 60000; }
        var rq = Number(r.qty_m3); if (!(rq > 0 && rq <= 12)) rq = 0;
        if (r.diverted) rq = 0;
        return { tk: truckKey_(r.truck), ex: t, ms: ms, p: pm, did: r.dispatch_id || '', q: rq };
      });
      o[String(v[0])] = h;
    } catch (x) {}
  });
  return o;
}


/** الصبة تاريخها قبل النهارده (وعدّى 8 الصبح لو كانت من امبارح) = قديمة */
function pourStale_(data, sid) {
  if (sid && prop_('act_' + sid) === cairoDate_()) return false;   // الفني لسه بيضيف/بيعدّل فيها النهارده = شغالة
  var d = String(((data || {}).header || {}).date || '').trim(); if (!d) return false;
  d = d.replace(/\//g, '-'); if (/^\d{1,2}-\d{1,2}-\d{4}$/.test(d)) d = d.split('-').reverse().join('-');
  var today = cairoDate_(), y = cairoDate_(new Date(Date.now() - 86400000));
  if (d >= today) return false;
  if (d === y && nowMinCairo_() < 8 * 60) return false;
  return true;
}
/** مرة في اليوم (بعد 9 الصبح): صبات من أيام فاتت لسه مفتوحة → تنبيه للمدير والفني يقفلها */
/* ===================== تسليم الوردية: التأكد إن كل العربيات متسجلة ===================== */
/** آخر مرة موبايل الفني كلّم السيرفر + عدد الحاجات اللي عنده مستنية. بنكتب كل 10 دقايق أو لو العدد اتغيّر. */
function seen_(name, pend) {
  var c = CacheService.getScriptCache(), k = 'sn_' + String(name).slice(0, 80), v = c.get(k);
  if (v !== null && +v === pend) return;
  c.put(k, String(pend), 600);
  var o = {}; try { o = JSON.parse(prop_('SEEN') || '{}'); } catch (x) {}
  o[name] = { t: Date.now(), p: pend }; setProp_('SEEN', JSON.stringify(o));
}
function shiftTimes_(v) {
  if (v === undefined) v = prop_('SHIFTS') || '';
  return String(v).replace(/[٠-٩]/g, function (d) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(d); }).split(/[^0-9:]+/).map(function (x) {
    var m = x.match(/^(\d{1,2})(?::(\d{2}))?$/); if (!m || +m[1] > 23) return null; return ('0' + m[1]).slice(-2) + ':' + (m[2] || '00');
  }).filter(function (x, i, a) { return x && a.indexOf(x) === i; }).sort();
}
function supNames_() {
  var sh = sheet_(SH.APPUSERS); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().filter(function (r) { return r[0] && String(r[2]).trim() !== 'موقوف' && /مشرف/.test(String(r[3])); }).map(function (r) { return String(r[0]).trim(); });
}
/** بيتنده كل دقيقة: قبل معاد تسليم الوردية بـ 45 دقيقة (ومرة تانية قبلها بربع ساعة) */
/** المشرف بيأكّد المواعيد كل يوم — التأكيد صالح 24 ساعة */
function shiftConf_() { try { return JSON.parse(prop_('SHIFTC') || 'null') || {}; } catch (x) { return {}; } }
function shiftActive_() { var c = shiftConf_(); return c.at && Date.now() - c.at < 24 * 3600000 ? (c.t || []) : []; }
function shiftInfo_() {
  var c = shiftConf_(), ok = !!(c.at && Date.now() - c.at < 24 * 3600000);
  return { shifts: ok ? (c.t || []) : [], confirmed: ok, by: c.by || '', at: c.at ? Utilities.formatDate(new Date(c.at), 'Africa/Cairo', 'HH:mm') : '', last: c.t || shiftTimes_() };
}
function shiftCheck_() {
  var c = shiftConf_(), now = nowMinCairo_(), today = cairoDate_();
  if (!(c.at && Date.now() - c.at < 24 * 3600000)) {   // ما اتأكدتش: نفكّر المشرفين مرة في اليوم (بعد 6 الصبح)
    if (now >= 360 && !prop_('shrem_' + today)) {
      setProp_('shrem_' + today, '1');
      var m = '⏰ مواعيد تسليم الوردية ما اتأكدتش النهارده — مراجعة العربيات قبل التسليم مش شغالة.\nافتح التطبيق ودوس «⏰ أكّد مواعيد تسليم الوردية» فوق.' + (c.t && c.t.length ? '\n(آخر مواعيد: ' + c.t.join(' و ') + ')' : '');
      var sent = {}; admins_().forEach(function (x) { sent[x] = 1; send_(x, m); }); supNames_().forEach(function (n) { tgName_(n, m, sent); });
    }
    return;
  }
  var T = c.t || []; if (!T.length) return;
  T.forEach(function (t) {
    var tm = toMin(t), d = (tm - now + 1440) % 1440, stage = d <= 45 && d > 15 ? 1 : d <= 15 ? 2 : 0;
    if (!stage) return;
    var day = tm < now ? cairoDate_(new Date(Date.now() + 86400000)) : today;     // وردية بعد نص الليل
    var key = 'shc_' + day + '_' + t + '_' + stage; if (prop_(key)) return; setProp_(key, '1');
    shiftReport_(t, stage, d);
  });
}
function shiftReport_(t, stage, left) {
  var T = shiftActive_(), tm = toMin(t), prev = T.length > 1 ? toMin(T[(T.indexOf(t) - 1 + T.length) % T.length]) : (tm + 720) % 1440;
  var spanMin = ((tm - prev + 1440) % 1440) || 1440, maxAgo = spanMin - left + 60;   // من أول الوردية (وساعة قبلها)
  var nowAbs = Date.now(), nowM = nowMinCairo_(), td = dayN_(cairoDate_());
  function ago(d) { var e = toMin(d.exit), dd = dayN_(d.date); if (e === null || dd === null) return -1; return (td - dd) * 1440 + nowM - e; }
  var open = openReports_(), seen = {}; try { seen = JSON.parse(prop_('SEEN') || '{}'); } catch (x) {}
  var miss = dispatchRecent_().filter(function (d) {
    var g = ago(d); return d.status === 'في الطريق' && !d.notech && g >= 40 && g <= maxAgo;
  });
  var byTech = {}, noPour = [];
  miss.forEach(function (d) {
    var o = open.filter(function (x) { return sameClient_(x.client, d.client); })[0];
    var line = d.truck + ' خروج ' + d.exit + ' — ' + d.client + (d.site ? ' (' + d.site + ')' : '');
    if (o) (byTech[o.owner] = byTech[o.owner] || []).push(line); else noPour.push(line + (d.by ? ' · خرّجها ' + d.by : ''));
  });
  // موبايلات مكلمتش السيرفر من بدري أو عندها حاجات مستنية
  var phones = [], owners = {};
  open.forEach(function (o) { owners[o.owner] = 1; });
  Object.keys(owners).forEach(function (n) {
    var s = seen[n], m = s ? Math.round((nowAbs - s.t) / 60000) : null;
    if (!s) phones.push(n + ': مفيش اتصال من موبايله من ساعة تحديث السيستم');
    else if (s.p > 0) phones.push(n + ': عنده ' + s.p + ' حاجة مستنية تتبعت (آخر اتصال من ' + m + ' دقيقة)');
    else if (m > 30) phones.push(n + ': آخر مرة موبايله كلّم السيرفر من ' + m + ' دقيقة');
  });
  var head = (stage === 2 ? '🔴' : '🟡') + ' تسليم الوردية ' + t + ' (فاضل ' + left + ' دقيقة)\n';
  var tg = users_().filter(function (u) { return u.status === 'موافق' || u.role === 'مدير'; }), adm = admins_(), sent = {};
  function to(name, msg) { tg.forEach(function (u) { if (sameClient_(u.name, name) && !sent[u.id + msg.length]) { sent[u.id + msg.length] = 1; send_(u.id, msg); } }); }
  // الفني: عربياته بس
  Object.keys(byTech).forEach(function (n) {
    to(n, head + 'العربيات دي خرجت لعميلك ولسه مش متسجلة عند السيرفر:\n• ' + byTech[n].join('\n• ') + '\nسجّلها في التطبيق واتأكد إن مفيش «مستنية نت» قبل ما تسلّم.');
  });
  phones.forEach(function (p) { var n = p.split(':')[0]; to(n, head + '⚠️ ' + p.slice(n.length + 2) + '\nافتح التطبيق على نت كويس لحد ما يبقى «🟢 متصل» ومفيش حاجة مستنية.'); });
  var all = Object.keys(byTech).map(function (n) { return '👷 ' + n + ':\n• ' + byTech[n].join('\n• '); });
  if (noPour.length) all.push('❓ مفيش صبة مفتوحة لعميلها:\n• ' + noPour.join('\n• '));
  if (phones.length) all.push('📵 موبايلات:\n• ' + phones.join('\n• '));
  var msg = all.length ? head + all.join('\n\n') : (stage === 2 ? '✅ تسليم الوردية ' + t + ': كل العربيات اللي خرجت متسجلة، ومفيش موبايل عنده حاجة مستنية.' : '');
  if (!msg) return;
  adm.forEach(function (a) { sent[a + msg.length] = 1; send_(a, msg); });
  supNames_().forEach(function (n) { to(n, msg); });
}
function checkStalePours_() {
  if (nowMinCairo_() < 9 * 60) return;
  var key = 'stale_' + cairoDate_(); if (prop_(key)) return; setProp_(key, '1');
  var list = poursOverview_().filter(function (o) { return o.stale; });
  if (!list.length) return;
  var tg = users_().filter(function (u) { return u.status === 'موافق' || u.role === 'مدير'; });
  admins_().forEach(function (a) { send_(a, '⚠️ صبات من أيام فاتت لسه مفتوحة (التنبيهات اللحظية بتاعتها اتوقفت):\n' + list.map(function (o) { return '• #' + o.sid + ' ' + o.client + (o.site ? ' — ' + o.site : '') + ' (' + o.date + ') — ' + o.owner; }).join('\n') + '\nخلي الفني ينهيها ويمضي، أو يمسحها لو اتفتحت بالغلط.'); });
  list.forEach(function (o) { tg.forEach(function (u) { if (sameClient_(u.name, o.owner) && admins_().indexOf(u.id) < 0) send_(u.id, '⚠️ صبة ' + o.client + (o.site ? ' — ' + o.site : '') + ' بتاريخ ' + o.date + ' لسه مفتوحة عندك. افتح التطبيق وادوس «✍️ إنهاء الصبة».'); }); });
}

// ======================= المدير: سجل النشاط + تعديل أي صبة + اعتماد =======================
function logAct_(u, act, details, ref) {
  try {
    var sh = sheet_(SH.ACT); if (!sh) return;
    sh.appendRow([new Date(), "'" + cairoDate_(), "'" + nowHM_(), u ? u.name : '', u ? (u.mgr ? 'مدير' : u.role === 'sup' ? 'مشرف' : 'فني') : '', act, details || '', ref || '']);
  } catch (x) { console.warn('log ' + x); }
}
function activity_(days) {
  var sh = sheet_(SH.ACT); if (!sh || sh.getLastRow() < 2) return [];
  var n = Math.min(sh.getLastRow() - 1, 400), start = sh.getLastRow() - n + 1, tz = ss_().getSpreadsheetTimeZone() || 'Africa/Cairo';
  return sh.getRange(start, 1, n, 8).getValues().map(function (r) {
    return { date: r[1] instanceof Date ? Utilities.formatDate(r[1], tz, 'yyyy-MM-dd') : String(r[1]), time: r[2] instanceof Date ? Utilities.formatDate(r[2], tz, 'HH:mm') : String(r[2]),
      who: String(r[3]), role: String(r[4]), act: String(r[5]), details: String(r[6]), ref: String(r[7]) };
  }).reverse();
}
/** المدير بيعدّل صبة (حتى لو اتقفلت) */
function rowKey_(r) { return truckKey_(r.truck) + '|' + (r.exit || '') + '|' + (r.arrival || ''); }
function evKey_(e) { return (e.type || '') + '|' + (e.from || '') + '|' + (e.pump_id || '') + '|' + String(e.text || '').slice(0, 40); }
/** نسخة الفني + اللي المدير ضافه وهي مفتوحة: العربيات تدخل في مكانها بالوقت، والأحداث اللي بعدها تتزق */
function mgrMerge_(sid, data) {
  var add = JSON.parse(prop_('mgradd_' + sid) || 'null'); if (!add) return data;
  data.rows = data.rows || []; data.events = data.events || [];
  function ms(r, ds) { var t = toMin(r.arrival || r.start || r.exit); if (t === null || !ds) return null; var q = ds.split('-'); return Date.UTC(+q[0], +q[1] - 1, +q[2]) * 1 + t * 60000; }
  (add.rows || []).forEach(function (m) {
    var mk = rowKey_(m), tk = truckKey_(m.truck), mx = toMin(m.exit);
    if (data.rows.some(function (r) { return rowKey_(r) === mk || (truckKey_(r.truck) === tk && mx !== null && toMin(r.exit) !== null && Math.abs(toMin(r.exit) - mx) <= 15); })) return;
    var dts = inferDates_(data.rows, (data.header || {}).date), mt = ms(m, m.arrDate || (data.header || {}).date), pos = data.rows.length;
    if (mt !== null) for (var i = 0; i < data.rows.length; i++) { var t = ms(data.rows[i], dts[i]); if (t !== null && t > mt) { pos = i; break; } }
    data.rows.splice(pos, 0, m);
    data.events.forEach(function (e) { if ((+e.after_row || 0) > pos) e.after_row = (+e.after_row) + 1; });
  });
  (add.events || []).forEach(function (m) { if (!data.events.some(function (e) { return evKey_(e) === evKey_(m); })) data.events.push(m); });
  if (add.patch) data.rows.forEach(function (r) { var p = add.patch[rowKey_(r)]; if (p) Object.keys(p).forEach(function (x) { if (p[x] === null || p[x] === false) delete r[x]; else r[x] = p[x]; }); });
  return data;
}
function mgrSave_(u, sid, data, base) {
  var s = getSub_(+sid); if (!s || s.kind !== 'site') throw new Error('الصبة مش موجودة');
  data = data || {}; data.header = data.header || {};
  var old = s.data || {}, diff = [];
  ['client', 'site', 'element', 'date', 'grade_strength', 'cement_content', 'pump_id', 'operator'].forEach(function (k) {
    var AR = { client: 'العميل', site: 'الموقع', element: 'العنصر', date: 'التاريخ', grade_strength: 'الإجهاد', cement_content: 'الأسمنت', pump_id: 'المضخة', operator: 'المشغل' };
    if (String((old.header || {})[k] || '') !== String(data.header[k] || '')) diff.push(AR[k] + ': ' + ((old.header || {})[k] || '—') + ' ← ' + (data.header[k] || '—'));
  });
  if ((old.rows || []).length !== (data.rows || []).length) diff.push('العربيات: ' + (old.rows || []).length + ' ← ' + (data.rows || []).length);
  else if (JSON.stringify(old.rows) !== JSON.stringify(data.rows)) diff.push('تعديل في بيانات العربيات');
  if (JSON.stringify(old.events || []) !== JSON.stringify(data.events || [])) diff.push('تعديل في الأحداث');
  if (JSON.stringify(old.footer || {}) !== JSON.stringify(data.footer || {})) diff.push('تعديل في آخر الشيت');
  data.edits = (old.edits || []).concat([{ by: u.name, at: cairoDate_() + ' ' + nowHM_(), what: diff.join(' · ') }]);
  // صبة لسه مفتوحة: اللي المدير ضافه (عربيات/أحداث) يتحفظ لوحده، عشان موبايل الفني لما يبعت نسخته ما يمسحوش
  if (s.status !== 'مأكد') try {
    var add = JSON.parse(prop_('mgradd_' + sid) || '{"rows":[],"events":[]}');
    var ok = {}; (old.rows || []).forEach(function (r) { ok[rowKey_(r)] = 1; });
    (data.rows || []).forEach(function (r) { if (!ok[rowKey_(r)] && !add.rows.some(function (x) { return rowKey_(x) === rowKey_(r); })) add.rows.push(r); });
    var oe = {}; (old.events || []).forEach(function (e) { oe[evKey_(e)] = 1; });
    (data.events || []).forEach(function (e) { if (!oe[evKey_(e)] && !add.events.some(function (x) { return evKey_(x) === evKey_(e); })) add.events.push(e); });
    // تعديل عربية موجودة (نفس المفتاح): يتحفظ كـ«تصحيح» يتطبق على نسخة الفني كل مرة
    add.patch = add.patch || {};
    var nk = {}; (data.rows || []).forEach(function (r) { nk[rowKey_(r)] = r; });
    (old.rows || []).forEach(function (r) {
      var k = rowKey_(r), n = nk[k]; if (!n) return;
      var f = {}, any = false, keys = {}; Object.keys(r).concat(Object.keys(n)).forEach(function (x) { keys[x] = 1; });
      Object.keys(keys).forEach(function (x) { if (x === 'arrDate' || x === 'arrAt') return; if (JSON.stringify(r[x]) !== JSON.stringify(n[x])) { f[x] = n[x] === undefined ? null : n[x]; any = true; } });
      if (any) add.patch[k] = Object.assign(add.patch[k] || {}, f);   // الحقول اللي المدير غيّرها بس
    });
    if (add.rows.length || add.events.length || Object.keys(add.patch).length) setProp_('mgradd_' + sid, JSON.stringify(add));
    // عربية المدير شالها أو غيّر وقت خروجها/وصولها: النسخة القديمة اللي عند الفني تتشال
    var seen = base && base.length ? base : [];   // المفاتيح اللي المدير كان شايفها لما فتح الصبة (عربية الفني ضافها بعدها ما تتمسحش)
    var gone = (old.rows || []).map(rowKey_).filter(function (k) { return !nk[k] && seen.indexOf(k) >= 0; });
    if (gone.length) { var del = JSON.parse(prop_('mgrdel_' + sid) || '{"rows":[],"events":[]}'); gone.forEach(function (k) { if (del.rows.indexOf(k) < 0) del.rows.push(k); }); setProp_('mgrdel_' + sid, JSON.stringify(del)); }
  } catch (x) { console.warn('mgradd ' + x); }
  ['qa', 'handovers', 'closed', 'broken'].forEach(function (k) { if (old[k] !== undefined && data[k] === undefined) data[k] = old[k]; });
  updSub_(+sid, { data: data, client: data.header.client || '' });
  try { markArrivals_(+sid, data.rows, data.header.client, data.header.date); } catch (x) {}
  logAct_(u, '✏️ تعديل صبة', '#' + sid + ' ' + (data.header.client || '') + ' — ' + (diff.join(' · ') || 'من غير تغيير'), sid);
  return diff;
}
/** المدير بيقفل صبة خلصت والفني نسي يقفلها: بتبقى زي اللي خلصت (تظهر في الطباعة والإنتاجية)، وموبايل الفني بيعرف إنها اتقفلت */
/** المدير: عربيات اتسجلت في صبة وهي في الحقيقة لعميل تاني (نفس المضخة) → شيت جديد مقفول للعميل ده، وتتشال من الصبة الأصلية.
 *  الأحداث اللي بين العربيات دي (نقل مضخة/توقف) بتروح معاها، و«الباقي لعميل تاني» اللي بيشاور على نفس العميل بيتشال. */
function mgrSplit_(u, sid, idx, client, site, element) {
  var s = getSub_(+sid); if (!s || s.kind !== 'site') throw new Error('الصبة مش موجودة');
  client = String(client || '').trim(); site = String(site || '').trim(); if (!client) throw new Error('اكتب العميل');
  var d = s.data || {}, rows = d.rows || [], ev = d.events || [], hd = d.header || {};
  var sel = {}; (idx || []).forEach(function (i) { i = +i; if (i >= 0 && i < rows.length) sel[i] = 1; });
  var ids = Object.keys(sel).map(Number).sort(function (a, b) { return a - b; });
  if (!ids.length) throw new Error('اختار العربيات');
  if (ids.length === rows.length) throw new Error('كل العربيات؟ غيّر العميل من «عدّل» أحسن');
  function cnt(ar) { var n = 0; ids.forEach(function (i) { if (i < ar) n++; }); return n; }
  var dts = inferDates_(rows, hd.date), nRows = ids.map(function (i) { var r = JSON.parse(JSON.stringify(rows[i])); delete r.diverted; if (dts[i]) r.arrDate = r.arrDate || dts[i]; return r; });
  var nEv = [], keep = [], dropE = [];
  ev.forEach(function (e) {
    var ar = +e.after_row || 0;
    if (e.type === 'leftover' && ar && sel[ar - 1] && sameClient_(e.client || '', client)) { dropE.push(evKey_(e)); return; }
    if (ar && sel[ar - 1] && sel[ar]) { var c = JSON.parse(JSON.stringify(e)); c.after_row = cnt(ar); nEv.push(c); dropE.push(evKey_(e)); return; }
    var k = JSON.parse(JSON.stringify(e)); if (ar) k.after_row = (ar - cnt(ar)) || null; keep.push(k);
  });
  var own = ((d.handovers || []).slice(-1)[0] || {}).to || hd.technician || '', at = cairoDate_() + ' ' + nowHM_();
  var nh = JSON.parse(JSON.stringify(hd)); nh.client = client; if (site) nh.site = site; nh.element = String(element || '').trim() || (nRows[0].note || hd.element || ''); nh.technician = own; nh.date = dts[ids[0]] || hd.date;
  var nd = { header: nh, rows: nRows, events: nEv, footer: { problems_text: 'اتفصلت من صبة #' + sid + ' (' + (hd.client || '') + ') — نفس المضخة، العربيات خارجة باسم ' + client }, closed: true, splitFrom: +sid,
    mgrClosed: { name: u.name, time: at, why: 'اتفصلت من #' + sid }, edits: [{ at: at, by: u.name, what: '✂️ اتعملت من صبة #' + sid + ' (' + ids.length + ' عربية)' }] };
  var sid2 = newSub_('app', '', '', own);
  updSub_(sid2, { kind: 'site', client: client, status: 'مأكد', data: nd });
  // الأصلية
  var keys = ids.map(function (i) { return rowKey_(rows[i]); });
  d.rows = rows.filter(function (r, i) { return !sel[i]; }); d.events = keep;
  (d.edits = d.edits || []).push({ at: at, by: u.name, what: '✂️ ' + ids.length + ' عربية اتنقلت لشيت جديد #' + sid2 + ' (' + client + ')' });
  updSub_(+sid, { data: d });
  if (s.status !== 'مأكد') {   // لسه مفتوحة: موبايل الفني هيبعتهم تاني → السيرفر يشيلهم ويقول للموبايل يمسحهم
    var del = JSON.parse(prop_('mgrdel_' + sid) || '{"rows":[],"events":[]}');
    del.rows = del.rows.concat(keys); del.events = del.events.concat(dropE); setProp_('mgrdel_' + sid, JSON.stringify(del));
  }
  // الخروج يتربط بالشيت الجديد
  var sh = sheet_(SH.DISPATCH), dl = dispatchRecent_(96);
  nRows.forEach(function (r) { if (!r.dispatch_id) return; dl.forEach(function (x) { if (x.id === r.dispatch_id) sh.getRange(x.row, 12, 1, 2).setValues([['وصلت', sid2]]); }); });
  try { markArrivals_(sid2, nRows, client, nh.date, own); } catch (x) { console.warn('split arr ' + x); }
  logAct_(u, '✂️ فصل صبة', '#' + sid + ' ← #' + sid2 + ' ' + client + ': ' + nRows.map(function (r) { return r.truck + ' ' + (r.exit || ''); }).join('، '), sid2);
  try { (users_() || []).forEach(function (x) { if (x.status === 'موافق' && own && sameClient_(x.name, own)) send_(x.id, '✂️ المدير نقل ' + ids.length + ' عربية (' + nRows.map(function (r) { return r.truck; }).join('، ') + ') من صبة #' + sid + ' لشيت جديد باسم «' + client + '» #' + sid2 + '.\nالمرة الجاية لما المضخة تشتغل لعميل تاني: «نقل المضخة» ← «عميل تاني» عشان يتفتحله شيت لوحده.'); }); } catch (x) {}
  return { ok: true, sid: sid2 };
}
/** اللي المدير شاله من صبة لسه مفتوحة */
function mgrDrop_(sid, data) {
  var del = JSON.parse(prop_('mgrdel_' + sid) || 'null'); if (!del) return null;
  var rk = {}, ek = {}; del.rows.forEach(function (k) { rk[k] = 1; }); del.events.forEach(function (k) { ek[k] = 1; });
  var rows = data.rows || [], map = [], n = 0, out = [];
  rows.forEach(function (r) { if (!rk[rowKey_(r)]) { n++; out.push(r); } map.push(n); });
  data.events = (data.events || []).filter(function (e) { return !ek[evKey_(e)]; });
  if (out.length !== rows.length) { data.events.forEach(function (e) { var ar = +e.after_row || 0; if (ar) e.after_row = map[ar - 1] || null; }); data.rows = out; }
  return del;
}
function mgrClose_(u, sid, why) {
  var s = getSub_(+sid); if (!s || s.kind !== 'site') throw new Error('الصبة مش موجودة');
  if (s.status === 'مأكد') throw new Error('الصبة مقفولة خلاص');
  var d = s.data || {}, at = cairoDate_() + ' ' + nowHM_();
  d.closed = true; d.mgrClosed = { name: u.name, time: at, why: String(why || '').slice(0, 200) };
  d.footer = d.footer || {};
  if (!d.footer.problems_text) d.footer.problems_text = 'اتقفلت من المدير ' + u.name + ' — ' + (why || '');
  (d.edits = d.edits || []).push({ at: at, by: u.name, what: '🔒 قفل الصبة: ' + (why || '') });
  updSub_(+sid, { status: 'مأكد', data: d });
  logAct_(u, '🔒 قفل صبة', '#' + sid + ' ' + ((d.header || {}).client || '') + ' — ' + (why || ''), sid);
  var own = ((d.handovers || []).slice(-1)[0] || {}).to || (d.header || {}).technician || '';
  try { (users_() || []).forEach(function (x) { if (x.status === 'موافق' && own && sameClient_(x.name, own)) send_(x.id, '🔒 الصبة #' + sid + ' (' + ((d.header || {}).client || '') + ') اتقفلت من المدير ' + u.name + '.\nلو لسه شغال، افتح صبة جديدة.'); }); } catch (x) {}
  return true;
}
function mgrApprove_(u, sid) {
  var s = getSub_(+sid); if (!s) throw new Error('الصبة مش موجودة');
  var d = s.data || {}; d.qa = { name: u.name, time: cairoDate_() + ' ' + nowHM_() };
  updSub_(+sid, { data: d });
  logAct_(u, '✅ اعتماد', '#' + sid + ' ' + ((d.header || {}).client || ''), sid);
  return d.qa;
}
function dispFull_(d) {
  return { id: d.id, date: d.date, exit: d.exit, client: d.client, site: d.site, truck: d.truck, driver: d.driver, qty_m3: d.qty_m3, grade: d.grade, ticket: d.ticket, by: d.by, status: d.status,
    exit_slump: d.exit_slump, temp: d.temp, samples: d.samples, site_tech: d.site_tech, sup_note: d.sup_note, silo: d.silo, sadm_t: d.sadm_t, sadm_l: d.sadm_l, notech: d.notech, method: d.method, pump: d.pump, arrival: d.arrival, sid: d.sid };
}


/** مدى تطابق عربية كتبها الفني بإيده مع خروج من المحطة (رقم أقل = أحسن، null = مش هي) */
function dayN_(s) { var p = String(s || '').split('-'); return p.length === 3 ? Date.UTC(+p[0], +p[1] - 1, +p[2]) / 864e5 : null; }
/** تاريخ كل سطر: من arrDate لو موجود، وإلا من تاريخ الصبة + عدّى 12 بالليل (الصفوف مترتبة بالوصول) */
function inferDates_(rows, hdate) {
  var cur = /^\d{4}-\d{2}-\d{2}$/.test(String(hdate || '')) ? String(hdate) : '', prev = null;
  function plus1(ds) { var p = ds.split('-'), t = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2] + 1)); return t.toISOString().slice(0, 10); }
  return (rows || []).map(function (r) {
    var a = toMin(r.arrival || r.start || r.exit);
    if (r.arrDate) cur = String(r.arrDate);
    else if (cur && a !== null && prev !== null && a < prev - 90) cur = plus1(cur);
    if (a !== null) prev = a;
    return r.arrDate || cur || '';
  });
}
function typedScore_(r, d, guess) {
  if (truckKey_(r.truck) !== truckKey_(d.truck)) return null;
  var de = toMin(d.exit); if (de === null) return null;
  var ex = toMin(r.exit), ar = toMin(r.arrival || r.start), rd = dayN_(r.arrDate), dd = dayN_(d.date), rg = rd !== null ? rd : dayN_(guess);
  // تاريخ العربية (معروف أو متقدّر من مكانها في الصبة): الخروج لازم يكون نفس اليوم أو اليوم اللي قبله
  // (عربية امبارح 20:28 متتربطش بخروج النهارده 20:35 لنفس العربية)
  if (rg !== null && dd !== null && (dd > rg || dd < rg - 1)) return null;
  if (ex !== null && Math.abs(de - ex) <= 15) return Math.abs(de - ex);            // نفس وقت الخروج (ربع ساعة بالكتير)
  // بوقت الوصول: بس لو تاريخه معروف (من غير تاريخ ممكن تكون عربية يوم تاني)
  // لو الفني كاتب وقت خروج ومختلف (أكتر من ربع ساعة) يبقى دي رحلة تانية — منربطش بالوصول
  if (ex !== null) return null;
  if (ar !== null && rd !== null && dd !== null) { var df = rd * 1440 + ar - (dd * 1440 + de); if (df >= 0 && df <= 360) return 20 + df; }
  return null;
}
/* ===== «اتحولت»: الفني بيقول العربية راحت لعميل تاني → المشرف يوافق → عميل الخروج يتغيّر (والإنتاجية معاه) ===== */
function divGet_() { try { var o = JSON.parse(prop_('DIVQ') || '{}'), lim = Date.now() - 72 * 3600000, k; for (k in o) if ((o[k].at || 0) < lim) delete o[k]; return o; } catch (x) { return {}; } }
function divCheck_(sid, data, tech) {
  var rows = data.rows || [], hd = data.header || {}; if (!rows.some(function (r) { return r.diverted && r.divert_to; })) return;
  var o = divGet_(), chg = false, dts = inferDates_(rows, hd.date), all = dispatchRecent_(72);
  rows.forEach(function (r, i) {
    if (!r.diverted || !r.divert_to || !r.truck) return;
    var d = nodMatch_(all, sid, { truck: r.truck, exit: r.exit, dispatch_id: r.dispatch_id, date: dts[i] || hd.date }); if (!d) return;
    var k = d.id, e = o[k];
    if (e && (e.done || (e.to === r.divert_to && e.sid == sid))) return;   // اتقرر أو نفس الطلب
    if (sameClient_(d.client, r.divert_to)) return;   // الخروج أصلاً باسم العميل ده
    o[k] = { key: k, sid: sid, from: d.client, site: d.site, to: r.divert_to, toSite: r.divert_site || '', at2: r.divert_at || '', note: r.divert_note || '', truck: d.truck, exit: d.exit, date: d.date, qty: d.qty_m3, tech: tech || '', by: d.by || '', at: Date.now() }; chg = true;
    var m = '🔀 طلب تحويل — محتاج موافقة المشرف\n' + d.truck + ' خروج ' + d.exit + ' (' + (d.qty_m3 || '') + ' م³) — خارجة لـ «' + d.client + '»\nالفني ' + (tech || '') + ' (صبة #' + sid + ') بيقول اتحولت لـ «' + r.divert_to + '»' + (r.divert_at ? ' الساعة ' + r.divert_at : '') + (r.divert_note ? '\nملاحظة: ' + r.divert_note : '') + '\nوافق أو ارفض من التطبيق (فوق في الصفحة الرئيسية) — لحد ما توافق، الإنتاجية حاسباها على «' + d.client + '».';
    var sent = {}; admins_().forEach(function (a) { sent[a] = 1; send_(a, m); }); supNames_().forEach(function (n) { tgName_(n, m, sent); });
    logAct_({ name: tech || 'السيستم' }, '🔀 طلب تحويل', d.truck + ' ' + d.exit + ': «' + d.client + '» ← «' + r.divert_to + '» #' + sid, k);
  });
  if (chg) setProp_('DIVQ', JSON.stringify(o));
}
function divList_() { var o = divGet_(); return Object.keys(o).map(function (k) { return o[k]; }).filter(function (e) { return !e.done; }); }
function divOk_(u, key, ok, client, site, why) {
  var o = divGet_(), e = o[key]; if (!e || e.done) return { ok: false, error: 'الطلب ده اتقرر قبل كده' };
  var d = dispatchRecent_(96).filter(function (x) { return x.id === key; })[0]; if (!d) return { ok: false, error: 'الخروج مش موجود' };
  var msg;
  if (ok) {
    client = String(client || e.to).trim(); site = String(site || e.toSite || '').trim();
    var sh = sheet_(SH.DISPATCH); sh.getRange(d.row, 4).setValue(client); if (site) sh.getRange(d.row, 5).setValue(site);
    sh.getRange(d.row, 16).setValue('اتحولت من «' + d.client + '» — ' + (e.at2 || '') + ' (وافق ' + u.name + ')');
    logAct_(u, '✅ موافقة تحويل', d.truck + ' ' + d.exit + ': «' + d.client + '» ← «' + client + '»' + (site ? ' — ' + site : ''), key);
    try { relinkLate_([{ id: key, client: client, site: site || d.site, truck: d.truck, exit: d.exit, date: d.date }]); } catch (x) {}
    msg = '✅ ' + u.name + ' وافق: ' + d.truck + ' (خروج ' + d.exit + ') اتحسبت على «' + client + '».';
  } else {
    logAct_(u, '❌ رفض تحويل', d.truck + ' ' + d.exit + ' — ' + (why || ''), key);
    msg = '❌ ' + u.name + ' رفض تحويل ' + d.truck + ' (خروج ' + d.exit + ') لـ «' + e.to + '»' + (why ? ': ' + why : '') + '\nالعربية لسه محسوبة على «' + d.client + '». الفني ' + (e.tech || '') + ' يراجع صبة #' + e.sid + '.';
  }
  e.done = ok ? 'ok' : 'no'; e.doneBy = u.name; setProp_('DIVQ', JSON.stringify(o));
  var sent = {}; admins_().forEach(function (a) { sent[a] = 1; send_(a, msg); }); tgName_(e.tech, msg, sent);
  return { ok: true };
}
/* ===== عربية الفني سجّلها في السايت شيت ومش متسجلة في خروج المحطة (المشرف نسيها) ===== */
function nodGet_() { try { var o = JSON.parse(prop_('NODISP') || '{}'), lim = Date.now() - 48 * 3600000, k; for (k in o) if ((o[k].at || 0) < lim) delete o[k]; return o; } catch (x) { return {}; } }
function nodLinked_(all, sid, r) { return !!nodMatch_(all, sid, r); }
function nodMatch_(all, sid, r) {
  var tk = truckKey_(r.truck), ex = toMin(r.exit);
  return all.filter(function (d) {
    if (d.status === 'ملغية') return false;
    if (r.dispatch_id && d.id === r.dispatch_id) return true;
    if (truckKey_(d.truck) !== tk) return false;
    var de = toMin(d.exit); if (de === null || ex === null) return false;
    var rd = dayN_(r.date), dd = dayN_(d.date);
    if (rd !== null && dd !== null) return Math.abs((dd * 1440 + de) - (rd * 1440 + ex)) <= 15;
    var df = Math.abs(de - ex); df = Math.min(df, 1440 - df);
    return df <= 15;   // نفس العربية ونفس وقت الخروج (أي عميل — لو عميل تاني ده تنبيه «عميل تاني»)
  })[0] || null;
}
function tgName_(name, msg, sent) {
  sent = sent || {};
  try { (users_() || []).forEach(function (x) { if ((x.status === 'موافق' || x.role === 'مدير') && name && sameClient_(x.name, name) && !sent[x.id]) { sent[x.id] = 1; send_(x.id, msg); } }); } catch (e) {}
  return sent;
}
function nodCheck_(sid, data, tech) {
  var rows = data.rows || [], hd = data.header || {}; if (!rows.length) return;
  var o = nodGet_(), chg = false, dts = inferDates_(rows, hd.date), all = dispatchRecent_(48);
  var td = dayN_(cairoDate_()), nowM = nowMinCairo_(), seen = {};
  rows.forEach(function (r, i) {
    if (!r.truck || toMin(r.exit) === null || r.diverted) return;
    var k = sid + '|' + rowKey_(r); seen[k] = 1;
    var dd = dayN_(dts[i] || hd.date); if (dd === null) return;
    var ago = (td - dd) * 1440 + nowM - toMin(r.exit);
    var dm = nodMatch_(all, sid, { truck: r.truck, exit: r.exit, dispatch_id: r.dispatch_id, date: dts[i] || hd.date });
    if (dm) {
      if (o[k]) { delete o[k]; chg = true; }
      // الكمية في السايت شيت غير الخروج (الفني ضاف السطر بإيده والكمية فضلت 9 مثلاً)
      var qs = +r.qty_m3, qd = +dm.qty_m3, qk = 'qd_' + sid + '_' + k;
      if (qs && qd && Math.abs(qs - qd) >= 0.5 && (r.end || ago >= 120) && !prop_(qk)) {
        setProp_(qk, '1');
        var qm = '⚠️ ' + r.truck + ' خروج ' + r.exit + ' — «' + (hd.client || '') + '» (#' + sid + ', ' + (tech || '') + ')\nالكمية في خروج المحطة ' + qd + ' م³ وفي السايت شيت ' + qs + ' م³.' +
          (qs > qd ? '\nالسايت شيت أكتر من اللي خرج — غالباً الفني ساب الكمية الافتراضية. الفني يصحّحها.' : '\nلو العربية اتحمّلت أقل، المشرف يصحّح كمية الخروج. لو رجعت بباقي، اكتب ده في الملاحظات.');
        var qsent = {}; admins_().forEach(function (a) { qsent[a] = 1; send_(a, qm); });
        tgName_(tech, qm, qsent); if (dm.by) tgName_(dm.by, qm, qsent);
      }
      return;
    }
    if (o[k] || ago < 45 || ago > 1440) return;   // نسيب المشرف 45 دقيقة يسجّلها
    o[k] = { sid: sid, client: hd.client || '', site: hd.site || '', truck: r.truck, exit: r.exit, date: dts[i] || hd.date, qty: r.qty_m3 || '', g: hd.grade_strength || '', c: hd.cement_content || '', tech: tech || '', at: Date.now() }; chg = true;
    var m = '⚠️ عربية ' + r.truck + ' خروج ' + r.exit + ' متسجلة في السايت شيت عند ' + (tech || '') + ' — «' + (hd.client || '') + '»' + (hd.site ? ' ' + hd.site : '') + ' (#' + sid + ')\nبس مش متسجلة في خروج المحطة، فمش محسوبة في الإنتاجية.' +
      '\n• المشرف: سجّلها (في التطبيق فوق في الصفحة الرئيسية فيه زرار جاهز).\n• الفني: لو رقم العربية أو وقت الخروج غلط صحّحه.';
    var sent = {}; admins_().forEach(function (a) { sent[a] = 1; send_(a, m); });
    tgName_(tech, m, sent); supNames_().forEach(function (n) { tgName_(n, m, sent); });
    logAct_({ name: tech || 'السيستم' }, '⚠️ عربية من غير خروج', r.truck + ' ' + r.exit + ' — ' + (hd.client || '') + ' #' + sid, sid);
  });
  Object.keys(o).forEach(function (k) { if (o[k].sid == sid && !seen[k]) { delete o[k]; chg = true; } });   // الفني مسحها/صحّحها
  if (chg) setProp_('NODISP', JSON.stringify(o));
}
function nodList_() {
  var o = nodGet_(), ks = Object.keys(o); if (!ks.length) return [];
  var all = dispatchRecent_(48);
  return ks.map(function (k) { var e = o[k]; e.key = k; return e; }).filter(function (e) { return !nodLinked_(all, e.sid, { truck: e.truck, exit: e.exit, date: e.date }); });
}
/* ===== عربية خارجة باسم عميل والفني سجّلها وصلت عند عميل تاني ===== */
function wcGet_() { try { var o = JSON.parse(prop_('WRONGC') || '{}'), lim = Date.now() - 48 * 3600000, k; for (k in o) if ((o[k].at || 0) < lim) delete o[k]; return o; } catch (x) { return {}; } }
function wcSet_(o) { setProp_('WRONGC', JSON.stringify(o)); }
/** لسه غلط؟ (لو المشرف صحّح العميل خلاص) */
function wcOpen_(wc, d) { var w = wc[d.id]; return w && !w.ok && !sameClient_(d.client, w.client) ? w : null; }
function wrongClientCheck_(sid, rows, client, tech, all, map, linked, gd, today, y) {
  var wc = wcGet_(), chg = false, mine = {};
  Object.keys(map).forEach(function (id) { mine[id] = 1; });
  (rows || []).forEach(function (r, ri) {
    if (!r.truck || toMin(r.exit) === null || linked(r) || all.some(function (d) { return map[d.id] === r; })) return;
    var best = null, bs = 1e9;
    all.forEach(function (d) {
      if (mine[d.id] || sameClient_(d.client, client) || (d.date !== today && d.date !== y)) return;
      if (d.status === 'ملغية' || d.status === 'وصلت' || d.status === 'اتحولت') return;   // وصلت فعلاً في حتة تانية
      var sc = typedScore_(r, d, gd[ri]); if (sc === null) return;
      if (sc < bs) { bs = sc; best = d; }
    });
    if (!best) return;
    var old = wc[best.id];
    if (old && (old.ok || String(old.sid) === String(sid))) return;
    wc[best.id] = { sid: sid, client: client, tech: tech || '', truck: best.truck, exit: best.exit, dc: best.client, by: best.by, at: Date.now() }; chg = true;
    var m = '⚠️ عربية ' + best.truck + ' (خروج ' + best.exit + ') اتسجلت في المحطة لـ «' + best.client + '»' + (best.site ? ' — ' + best.site : '') +
      '\nبس الفني ' + (tech || '') + ' سجّلها وصلت عنده في «' + client + '» (صبة #' + sid + ').' +
      '\n' + (best.by ? 'يا ' + best.by + ': ' : '') + 'اتأكد وصحّح العميل من التطبيق («🚚 كل خروج اليوم» فوق هتلاقي زرار التصحيح).';
    var sent = {};
    try { admins_().forEach(function (a) { sent[a] = 1; send_(a, m); }); } catch (x) {}
    try { (users_() || []).forEach(function (x) { if (x.status === 'موافق' && best.by && sameClient_(x.name, best.by) && !sent[x.id]) send_(x.id, m); }); } catch (x) {}
    logAct_({ name: tech || 'السيستم' }, '⚠️ عربية لعميل تاني', best.truck + ' ' + best.exit + ': خروج «' + best.client + '» ← وصلت «' + client + '» #' + sid, best.id);
  });
  if (chg) wcSet_(wc);
}
/** المشرف/المدير: صحّح عميل الخروج لعميل الصبة اللي وصلت فيها (ok) أو قال إن الخروج صح (no) */
function wcFix_(u, id, ok) {
  var wc = wcGet_(), w = wc[id]; if (!w) return { ok: false, error: 'التنبيه ده اتقفل' };
  var d = dispatchRecent_(72).filter(function (x) { return x.id === id; })[0]; if (!d) return { ok: false, error: 'الخروج مش موجود' };
  if (ok) {
    sheet_(SH.DISPATCH).getRange(d.row, 4).setValue(w.client);
    logAct_(u, '✏️ تصحيح عميل خروج', d.truck + ' ' + d.exit + ': «' + d.client + '» ← «' + w.client + '» (وصلت في #' + w.sid + ')', id);
    delete wc[id]; wcSet_(wc);
    try { var it = { id: id, client: w.client, site: d.site, truck: d.truck, exit: d.exit, date: d.date }; relinkLate_([it]); } catch (x) { console.warn('wc relink ' + x); }
  } else {
    w.ok = 1; wcSet_(wc);
    logAct_(u, '✔ الخروج صح', d.truck + ' ' + d.exit + ' لـ «' + d.client + '» — سطر الفني في #' + w.sid + ' غلط', id);
    try { admins_().forEach(function (a) { send_(a, '✔ ' + u.name + ' أكّد إن ' + d.truck + ' (خروج ' + d.exit + ') راحت «' + d.client + '» — يبقى السطر اللي في صبة #' + w.sid + ' (' + w.client + ') غلط، الفني ' + (w.tech || '') + ' يراجعه.'); }); } catch (x) {}
  }
  return { ok: true };
}
/** الخروجات اللي ليها سطر مكتوب بالإيد في صبات العميل ده (آخر يومين) — مطابقة واحد لواحد */
function typedTaken_(client, cand) {
  var sh = sheet_(SH.SUBS), out = {}; if (!sh || sh.getLastRow() < 2) return out;
  var lim = Date.now() - 48 * 3600000, rows = [], dmap = {};
  dispatchRecent_().forEach(function (x) { dmap[x.id] = x; });
  function bad(r) {   // ربط «وصلت» اتغيّر بعده رقم العربية أو وقت خروجها
    var x = dmap[r.dispatch_id]; if (!x) return false;
    if (truckKey_(x.truck) !== truckKey_(r.truck)) return true;
    var a = toMin(r.exit), b = toMin(x.exit);
    return a !== null && b !== null && Math.min(Math.abs(a - b), 1440 - Math.abs(a - b)) > 15;
  }
  sh.getRange(2, 1, sh.getLastRow() - 1, 10).getValues().forEach(function (v) {
    if (v[3] !== 'سايت شيت' || !v[9]) return;
    var t = v[1] instanceof Date ? v[1].getTime() : 0; if (t && t < lim) return;
    try { var d = JSON.parse(v[9]); } catch (x) { return; }
    if (!sameClient_((d.header || {}).client, client)) return;
    var gdt = inferDates_(d.rows, (d.header || {}).date); (d.rows || []).forEach(function (r, ri) { if (r.truck && (!r.dispatch_id || bad(r))) rows.push({ r: r, g: gdt[ri] }); });
  });
  var pairs = [];
  rows.forEach(function (x, i) { cand.forEach(function (d) { var sc = typedScore_(x.r, d, x.g); if (sc !== null) pairs.push([sc, i, d.id]); }); });
  pairs.sort(function (a, b) { return a[0] - b[0]; });
  var rUsed = {};
  // الخروجات اللي «وصلت» خلاص بتاخد سطرها الأول
  var arrivedIds = {}; cand.forEach(function (d) { if (d.status === 'وصلت' || d.status === 'اتحولت') arrivedIds[d.id] = 1; });
  pairs.sort(function (a, b) { return (arrivedIds[b[2]] ? 1 : 0) - (arrivedIds[a[2]] ? 1 : 0) || a[0] - b[0]; });
  pairs.forEach(function (p) { if (!rUsed[p[1]] && !out[p[2]]) { rUsed[p[1]] = 1; out[p[2]] = 1; } });
  return out;
}


/** لو عربيات اتمسحت من صبة: نسخة احتياطية من القديم + سطر في سجل النشاط + تنبيه للمدير */
function guardRows_(u, sid, s, data) {
  var old = (s && s.data) || {}, oldRows = old.rows || [], newRows = data.rows || [];
  if (!oldRows.length) return;
  function k(r) { return truckKey_(r.truck) + '|' + (r.exit || '') + '|' + (r.dispatch_id || ''); }
  var left = {}; newRows.forEach(function (r) { var kk = k(r); left[kk] = (left[kk] || 0) + 1; });
  var gone = [];
  oldRows.forEach(function (r) { var kk = k(r); if (left[kk]) left[kk]--; else if (r.truck || r.exit || r.arrival) gone.push(r); });
  if (!gone.length) return;
  var sh = sheet_(SH.BAK);
  if (sh) sh.appendRow([new Date(), sid, u.name, 'اتمسح ' + gone.length + ' عربية', JSON.stringify(old).slice(0, 49000)]);
  var txt = gone.map(function (r) { return (r.truck || '؟') + ' ' + (r.exit || '') + (r.arrival ? '→' + r.arrival : ''); }).join('، ');
  logAct_(u, '🗑 مسح عربيات', '#' + sid + ' ' + ((data.header || {}).client || '') + ': ' + txt, sid);
  if (gone.length >= 2) admins_().forEach(function (a) { send_(a, '🗑 ' + u.name + ' مسح ' + gone.length + ' عربية من صبة #' + sid + ' ' + ((data.header || {}).client || '') + ':\n' + txt + '\n(النسخة القديمة محفوظة في شيت «نسخ الصبات»)'); });
}

// ======================= تصدير Excel =======================
/** بيحوّل صفحة الطباعة (HTML اللي احنا بنعمله) لجدول خانات: سطور الكلام + الجدول بالـ colspan/rowspan */
function htmlGrid_(html) {
  function dec(t) { return String(t).replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;/g, "'").replace(/&amp;/g, '&'); }
  html = String(html).replace(/<head[\s\S]*?<\/head>/i, '').replace(/<style[\s\S]*?<\/style>/gi, '').replace(/<script[\s\S]*?<\/script>/gi, '')
    .replace(/<div class="no"[\s\S]*?<\/div>/gi, '').replace(/<img[^>]*>/gi, '');
  var parts = [], re = /<table[\s\S]*?<\/table>/gi, last = 0, m;
  while ((m = re.exec(html))) { parts.push({ text: html.slice(last, m.index) }); parts.push({ table: m[0] }); last = re.lastIndex; }
  parts.push({ text: html.slice(last) });
  var blocks = [];
  parts.forEach(function (p) {
    if (p.text !== undefined) {
      dec(p.text.replace(/<\/(div|p|tr|h\d)>/gi, '\n')).split('\n').forEach(function (l) {
        l = l.replace(/[ \t ]+/g, ' ').trim(); if (l) blocks.push({ line: l });
      });
      return;
    }
    var grid = [], occ = {}, r = 0;
    (p.table.match(/<tr[\s\S]*?<\/tr>/gi) || []).forEach(function (tr) {
      var c = 0, cm, cre = /<(td|th)([^>]*)>([\s\S]*?)<\/\1>/gi;
      grid[r] = grid[r] || [];
      while ((cm = cre.exec(tr))) {
        while (occ[r + ',' + c]) c++;
        var cs = +((cm[2].match(/colspan="?(\d+)/i) || [])[1] || 1), rs = +((cm[2].match(/rowspan="?(\d+)/i) || [])[1] || 1);
        var v = dec(cm[3]).replace(/[ \t ]+/g, ' ').replace(/ *\n */g, '\n').trim();
        grid[r][c] = { v: v, cs: cs, rs: rs, th: cm[1].toLowerCase() === 'th' };
        for (var i = 0; i < rs; i++) for (var j = 0; j < cs; j++) occ[(r + i) + ',' + (c + j)] = 1;
        c += cs;
      }
      r++;
    });
    var w = 0; Object.keys(occ).forEach(function (k) { w = Math.max(w, +k.split(',')[1] + 1); });
    blocks.push({ grid: grid, rows: Math.max(r, Object.keys(occ).reduce(function (a, k) { return Math.max(a, +k.split(',')[0] + 1); }, 0)), w: w });
  });
  return blocks;
}

/** بيكتب الصفحة في شيت: الأرقام أرقام والأوقات نص زي ما هي */
function gridToSheet_(sh, blocks) {
  var W = Math.max(4, blocks.reduce(function (a, b) { return Math.max(a, b.w || 0); }, 0));
  var H = blocks.reduce(function (a, b) { return a + (b.grid ? b.rows : 1); }, 0) || 1;
  if (sh.getMaxColumns() < W) sh.insertColumnsAfter(sh.getMaxColumns(), W - sh.getMaxColumns());
  if (sh.getMaxRows() < H) sh.insertRowsAfter(sh.getMaxRows(), H - sh.getMaxRows());
  var vals = [], fmts = [], bold = [], bg = [], merges = [], tables = [], lines = [];
  for (var i = 0; i < H; i++) { vals.push(new Array(W).fill('')); fmts.push(new Array(W).fill('@')); bold.push(new Array(W).fill('normal')); bg.push(new Array(W).fill(null)); }
  function put(r, c, v) {
    var s = String(v), n = s.replace(/,/g, '');
    if (/^-?\d+(\.\d+)?$/.test(n) && n.length < 12) { vals[r][c] = Number(n); fmts[r][c] = '0.##'; } else vals[r][c] = s;
  }
  var row = 0;
  blocks.forEach(function (b) {
    if (!b.grid) {
      var k = b.line.indexOf(':'), lw = Math.max(1, Math.floor(W / 3));
      if (k > 0 && k < 40 && b.line.length - k > 1) {   // «اسم العميل: ...» → خانة للعنوان وخانة للقيمة
        put(row, 0, b.line.slice(0, k).trim()); bold[row][0] = 'bold'; put(row, lw, b.line.slice(k + 1).trim());
        if (lw > 1) merges.push([row, 0, 1, lw]); merges.push([row, lw, 1, W - lw]);
      } else { put(row, 0, b.line); bold[row][0] = 'bold'; merges.push([row, 0, 1, W]); }
      lines.push(row); row++; return;
    }
    tables.push([row, b.rows, b.w]);
    b.grid.forEach(function (cells, r) {
      (cells || []).forEach(function (x, c) {
        if (!x) return;
        put(row + r, c, x.v);
        if (x.th) { bold[row + r][c] = 'bold'; bg[row + r][c] = '#dde6f0'; }
        if (x.cs > 1 || x.rs > 1) merges.push([row + r, c, x.rs, x.cs]);
      });
    });
    row += b.rows;
  });
  var rg = sh.getRange(1, 1, H, W);
  rg.setNumberFormats(fmts); rg.setValues(vals); rg.setFontWeights(bold); rg.setBackgrounds(bg);
  rg.setHorizontalAlignment('center').setVerticalAlignment('middle').setWrap(true).setFontFamily('Arial').setFontSize(10);
  lines.forEach(function (r) { sh.getRange(r + 1, 1, 1, W).setHorizontalAlignment('right'); });
  merges.forEach(function (m) { try { sh.getRange(m[0] + 1, m[1] + 1, m[2], m[3]).merge(); } catch (x) {} });
  tables.forEach(function (t) { sh.getRange(t[0] + 1, 1, t[1], t[2]).setBorder(true, true, true, true, true, true); });
  sh.setRightToLeft(true);
  for (var c = 1; c <= W; c++) sh.setColumnWidth(c, 78);
  return sh;
}

/** items = [{name, html}] → ملف xlsx (base64). بيعمل ملف مؤقت ويمسحه */
function xlsxBook_(fileName, items) {
  var ss = SpreadsheetApp.create('tmp-export ' + fileName), id = ss.getId();
  try {
    var first = ss.getSheets()[0], used = {};
    items.forEach(function (it, i) {
      var nm = String(it.name || ('شيت ' + (i + 1))).replace(/[\[\]\*\?\/\\:]/g, ' ').slice(0, 31).trim(), n = nm, k = 2;
      while (used[n]) n = nm.slice(0, 27) + ' (' + (k++) + ')';
      used[n] = 1;
      var sh = i === 0 ? first.setName(n) : ss.insertSheet(n);
      gridToSheet_(sh, htmlGrid_(it.html));
    });
    SpreadsheetApp.flush();
    var resp = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + id + '/export?format=xlsx',
      { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) throw new Error('التصدير مشتغلش (' + resp.getResponseCode() + ') — شغّل authXlsx مرة من المحرر');
    return { ok: true, name: fileName + '.xlsx', b64: Utilities.base64Encode(resp.getContent()) };
  } finally { try { DriveApp.getFileById(id).setTrashed(true); } catch (x) {} }
}

/** kind: site (sid) / plant / prod / prodrep / day (date) */
function exportXlsx_(u, body) {
  var kind = String(body.kind || ''), date = String(body.date || cairoDate_()), items = [], name = '';
  function pg(o) { return o.getContent(); }
  function site(sid) { var s = getSub_(+sid); if (!s || s.kind !== 'site') return null; var h = (s.data || {}).header || {}; return { name: 'صبة ' + s.id + ' ' + (h.client || '').replace(/^ا?[أا]?بناء سين[اء]+ /, ''), html: pg(printPage_(s)) }; }
  if (kind !== 'site' && u.role !== 'sup') throw new Error('التصدير ده للمشرفين بس');
  if (kind === 'site') { var it = site(body.sid); if (!it) throw new Error('الصبة مش موجودة'); items.push(it); name = 'Site Sheet ' + body.sid; }
  else if (kind === 'plant') { items.push({ name: 'F01-10 متابعة الإنتاج', html: pg(plantPage_(date)) }); name = 'F01-10 ' + date; }
  else if (kind === 'prod') { items.push({ name: 'QC-F-25 مراقبة الإنتاج', html: pg(prodPage_(date)) }); name = 'QC-F-25 ' + date; }
  else if (kind === 'prodrep') { items.push({ name: 'F-01-13 الإنتاجية', html: pg(prodRepPage_(date)) }); name = 'F-01-13 ' + date; }
  else if (kind === 'day') {
    items.push({ name: 'F-01-13 الإنتاجية', html: pg(prodRepPage_(date)) });
    items.push({ name: 'F01-10 متابعة الإنتاج', html: pg(plantPage_(date)) });
    items.push({ name: 'QC-F-25 مراقبة الإنتاج', html: pg(prodPage_(date)) });
    poursOverview_(date, '').forEach(function (p) { var x = site(p.sid); if (x) items.push(x); });
    name = 'تقارير يوم ' + date;
  } else throw new Error('نوع تصدير مش معروف');
  return xlsxBook_(name, items);
}

/** شغّلها مرة واحدة من المحرر عشان Google يدّي صلاحية عمل ملف الإكسل */
function authXlsx() { var ss = SpreadsheetApp.create('tmp-auth'); DriveApp.getFileById(ss.getId()).setTrashed(true); UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true }); Logger.log('✅ تمام — التصدير جاهز'); }


// ======================= شاشة المدير: الأكواد والقوايم (من التطبيق بدل الشيت) =======================
function admin_(u, b) {
  var op = String(b.op || 'get');
  if (op === 'useradd') {
    var nm = String(b.name || '').replace(/\s+/g, ' ').trim(), role = b.role === 'مشرف' ? 'مشرف' : 'فني', code = String(b.ucode || '').replace(/\D/g, '');
    if (nm.length < 3) throw new Error('اكتب الاسم');
    var us = adminUsers_();
    if (us.some(function (x) { return x.name === nm; })) throw new Error('الاسم ده موجود — لو موقوف فعّله من القايمة');
    if (code && code.length < 4) throw new Error('الكود لازم 4 أرقام أو أكتر');
    if (code && us.some(function (x) { return x.code === code; })) throw new Error('الكود ده مستخدم لحد تاني');
    if (!code) code = newCode_(us);
    sheet_(SH.APPUSERS).appendRow([nm, "'" + code, 'فعال', role]);
    logAct_(u, '👤 إضافة ' + role, nm, '');
    return { ok: true, code: code, name: nm, data: adminData_() };
  }
  if (op === 'userset') {
    var us2 = adminUsers_(), x = us2.filter(function (y) { return y.name === String(b.name || ''); })[0];
    if (!x) throw new Error('مش لاقي الاسم ده');
    if (x.mgr) throw new Error('المدير بيتعدل من الشيت بس');
    var sh = sheet_(SH.APPUSERS), out = { ok: true };
    if (b.status) { var st = b.status === 'موقوف' ? 'موقوف' : 'فعال'; sh.getRange(x.row, 3).setValue(st); logAct_(u, st === 'موقوف' ? '⛔ إيقاف كود' : '✅ تفعيل كود', x.name, ''); }
    if (b.newCode) { var c2 = newCode_(us2); sh.getRange(x.row, 2).setValue("'" + c2); out.code = c2; logAct_(u, '🔑 كود جديد', x.name, ''); }
    out.data = adminData_(); return out;
  }
  if (op === 'listadd' || op === 'listdel') {
    var kind = String(b.kind || ''), col = { truck: 1, driver: 2, pump: 3, operator: 4 }[kind];
    if (!col) throw new Error('نوع غلط');
    var v = String(b.value || '').replace(/\s+/g, ' ').trim(); if (!v) throw new Error('اكتب القيمة');
    if (kind === 'truck') v = v.toUpperCase().replace(/\s/g, '');
    var shL = sheet_(SH.LISTS) || ss_().insertSheet(SH.LISTS);
    if (shL.getLastRow() < 1) shL.appendRow(HEADERS[SH.LISTS] || HEADERS['القوايم']);
    var n = Math.max(shL.getLastRow() - 1, 0), vals = n ? shL.getRange(2, 1, n, 6).getValues() : [];
    var same = function (a) { a = String(a || '').trim(); return kind === 'truck' ? truckKey_(a) === truckKey_(v) : normName_(a) === normName_(v); };
    var hit = -1; vals.forEach(function (r, i) { if (hit < 0 && same(r[col - 1])) hit = i; });
    var names = { truck: 'عربية', driver: 'سواق', pump: 'مضخة', operator: 'مشغل' };
    if (op === 'listdel') {
      if (hit < 0) throw new Error('مش موجود');
      vals.forEach(function (r, i) { if (same(r[col - 1])) shL.getRange(i + 2, col).setValue(''); });
      logAct_(u, '🗑 شيل ' + names[kind], v, '');
    } else if (kind === 'truck') {
      var drv = String(b.driver || '').replace(/\s+/g, ' ').trim();
      if (hit >= 0) { if (drv) shL.getRange(hit + 2, 2).setValue(drv); else throw new Error('العربية موجودة'); }
      else shL.appendRow([v, drv]);
      logAct_(u, '🚚 ' + (hit >= 0 ? 'تعديل سواق' : 'إضافة عربية'), v + (drv ? ' — ' + drv : ''), '');
    } else {
      if (hit >= 0) throw new Error('موجود قبل كده');
      var empty = -1;
      if (kind !== 'driver') vals.forEach(function (r, i) { if (empty < 0 && !String(r[col - 1] || '').trim()) empty = i; });
      if (empty >= 0) shL.getRange(empty + 2, col).setValue(v);
      else { var row = ['', '', '', '']; row[col - 1] = v; shL.appendRow(row); }
      logAct_(u, '➕ إضافة ' + names[kind], v, '');
    }
    _lists = null;
    return { ok: true, data: adminData_() };
  }
  return { ok: true, data: adminData_() };
}
function adminUsers_() {
  var sh = sheet_(SH.APPUSERS); if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().map(function (r, i) {
    return { row: i + 2, name: String(r[0] || '').trim(), code: String(r[1] || '').trim(), status: String(r[2] || '').trim() === 'موقوف' ? 'موقوف' : 'فعال', role: String(r[3] || '').trim(), mgr: /مدير/.test(String(r[3])) };
  }).filter(function (x) { return x.name; });
}
function newCode_(us) {
  for (var k = 0; k < 200; k++) {
    var c = String(Math.floor(100000 + Math.random() * 900000));
    if (!us.some(function (x) { return x.code === c; })) return c;
  }
  throw new Error('مقدرتش أعمل كود');
}
function adminData_() {
  _lists = null; var L = lists_();
  return {
    users: adminUsers_().map(function (x) { return { name: x.name, code: x.mgr ? '' : x.code, status: x.status, role: x.mgr ? 'مدير' : (/مشرف/.test(x.role) ? 'مشرف' : 'فني') }; }),
    trucks: L.trucks, drivers: L.drivers, pumps: L.pumps, operators: L.operators
  };
}

// ============================================================================
//  Cloudflare Worker: تحميل من D1 ← تشغيل Code.gs زي ما هو ← حفظ التغييرات صف بصف ← إرسال تليجرام
// ============================================================================
var __SCHEMA = [
  "CREATE TABLE IF NOT EXISTS rows (id INTEGER PRIMARY KEY AUTOINCREMENT, sheet TEXT NOT NULL, v TEXT NOT NULL, seq INTEGER NOT NULL DEFAULT 0)",
  "CREATE INDEX IF NOT EXISTS rows_seq ON rows(seq)",
  "CREATE INDEX IF NOT EXISTS rows_sheet ON rows(sheet, id)",
  "CREATE TABLE IF NOT EXISTS gone (id INTEGER PRIMARY KEY, sheet TEXT, seq INTEGER)",
  "CREATE INDEX IF NOT EXISTS gone_seq ON gone(seq)",
  "CREATE TABLE IF NOT EXISTS props (k TEXT PRIMARY KEY, v TEXT, seq INTEGER NOT NULL DEFAULT 0)",
  "CREATE INDEX IF NOT EXISTS props_seq ON props(seq)",
  "CREATE TABLE IF NOT EXISTS sheets (name TEXT PRIMARY KEY, pos INTEGER)",
  "CREATE TABLE IF NOT EXISTS meta (k TEXT PRIMARY KEY, v INTEGER)",
  "INSERT OR IGNORE INTO meta (k, v) VALUES ('seq', 0)",
  "CREATE TABLE IF NOT EXISTS files (id TEXT PRIMARY KEY, name TEXT, type TEXT, data TEXT, at INTEGER)"
];
var __schemaOk = false;

// قيم الخلايا: التاريخ بيتخزن {"$d": ms}
function __enc(v) { return JSON.stringify(v.map(function (x) { return x instanceof Date ? { $d: x.getTime() } : x; })); }
function __dec(s) { var a = JSON.parse(s); return a.map(function (x) { return x && typeof x === 'object' && x.$d !== undefined ? new Date(x.$d) : x; }); }

async function __schema(db) {
  if (__schemaOk) return;
  await db.batch(__SCHEMA.map(function (q) { return db.prepare(q); }));
  __schemaOk = true;
}

/** تحميل/تحديث الذاكرة من D1: أول مرة كل حاجة، بعد كده اللي اتغيّر بس (seq) */
async function __sync(db, full) {
  await __schema(db);
  var cur = await db.prepare("SELECT v FROM meta WHERE k='seq'").first();
  var seq = cur ? +cur.v : 0;
  if (!full && __S.ready && seq === __S.seq) return;
  var from = (!full && __S.ready) ? __S.seq - 3 : -1;   // -3: كتابات متوازية ممكن تيجي بـ seq أقدم شوية
  if (from < 0) { __S.sheets = {}; __S.order = []; __S.props = {}; }
  var res = await db.batch([
    db.prepare("SELECT name FROM sheets ORDER BY pos, name"),
    db.prepare("SELECT id, sheet, v FROM rows WHERE seq > ? ORDER BY id").bind(from),
    db.prepare("SELECT id, sheet FROM gone WHERE seq > ?").bind(from),
    db.prepare("SELECT k, v FROM props WHERE seq > ?").bind(from)
  ]);
  res[0].results.forEach(function (r) { if (!__S.sheets[r.name]) { __S.sheets[r.name] = { rows: [], byId: {}, saved: true }; __S.order.push(r.name); } else __S.sheets[r.name].saved = true; });
  res[1].results.forEach(function (r) {
    var st = __S.sheets[r.sheet]; if (!st) { st = __S.sheets[r.sheet] = { rows: [], byId: {}, saved: true }; __S.order.push(r.sheet); }
    var old = st.byId[r.id], v = __dec(r.v);
    if (old) { old.v = v; return; }
    var row = { id: r.id, sheet: r.sheet, v: v }; st.byId[r.id] = row;
    var rows = st.rows, i = rows.length;
    while (i > 0 && (rows[i - 1].id === null || rows[i - 1].id > r.id)) i--;   // بالترتيب (الصفوف الجديدة اللي لسه ملهاش id تفضل في الآخر)
    rows.splice(i, 0, row);
  });
  res[2].results.forEach(function (g) {
    var st = __S.sheets[g.sheet]; if (!st || !st.byId[g.id]) return;
    var row = st.byId[g.id]; delete st.byId[g.id];
    var k = st.rows.indexOf(row); if (k >= 0) st.rows.splice(k, 1);
  });
  res[3].results.forEach(function (p) { if (p.v === null) delete __S.props[p.k]; else __S.props[p.k] = p.v; });
  __S.seq = Math.max(__S.seq, seq); __S.ready = true;
}

/** حفظ معاملة الطلب في D1 */
async function __flush(db, t) {
  var pk = Object.keys(t.props), sheetsNew = __S.order.filter(function (n) { return !__S.sheets[n].saved; });
  if (!t.added.length && !t.dirty.size && !t.deleted.length && !pk.length && !t.files.length && !sheetsNew.length) return;
  var r = await db.prepare("UPDATE meta SET v = v + 1 WHERE k='seq' RETURNING v").first();
  var seq = +r.v, st = [];
  sheetsNew.forEach(function (n) { st.push(db.prepare("INSERT OR IGNORE INTO sheets (name, pos) VALUES (?, ?)").bind(n, __S.order.indexOf(n))); });
  var addedLive = t.added.filter(function (row) { var s = __S.sheets[row.sheet]; return s && s.rows.indexOf(row) >= 0; });
  var addStart = st.length;
  addedLive.forEach(function (row) { st.push(db.prepare("INSERT INTO rows (sheet, v, seq) VALUES (?, ?, ?) RETURNING id").bind(row.sheet, __enc(row.v), seq)); });
  t.dirty.forEach(function (sheet, row) { if (row.id !== null && row.id !== undefined) st.push(db.prepare("UPDATE rows SET v = ?, seq = ? WHERE id = ?").bind(__enc(row.v), seq, row.id)); });
  t.deleted.forEach(function (d) {
    st.push(db.prepare("DELETE FROM rows WHERE id = ?").bind(d.id));
    st.push(db.prepare("INSERT OR REPLACE INTO gone (id, sheet, seq) VALUES (?, ?, ?)").bind(d.id, d.sheet, seq));
  });
  pk.forEach(function (k) { st.push(db.prepare("INSERT OR REPLACE INTO props (k, v, seq) VALUES (?, ?, ?)").bind(k, t.props[k], seq)); });
  t.files.forEach(function (f) { st.push(db.prepare("INSERT OR REPLACE INTO files (id, name, type, data, at) VALUES (?, ?, ?, ?, ?)").bind(f.id, f.name, f.type, f.data, Date.now())); });
  var out = st.length ? await db.batch(st) : [];
  addedLive.forEach(function (row, i) {
    var res = out[addStart + i], id = res && res.results && res.results[0] ? res.results[0].id : (res && res.meta ? res.meta.last_row_id : null);
    row.id = id; __S.sheets[row.sheet].byId[id] = row;
  });
  sheetsNew.forEach(function (n) { __S.sheets[n].saved = true; });
}

/** يجيب الحاجة اللي الكود طلبها (طلب HTTP / ملف) */
async function __resolve(env, need, t) {
  if (need.kind === 'file') {
    var f = await env.DB.prepare("SELECT id, name, type, data FROM files WHERE id = ?").bind(need.req.id).first();
    t.resolved[need.key] = f || { id: need.req.id, name: '', type: 'application/octet-stream', data: '' };
    return;
  }
  var q = need.req, h = {}, body;
  Object.keys(q.headers || {}).forEach(function (k) { h[k] = q.headers[k]; });
  if (q.payload !== undefined && q.payload !== null && q.payload !== '') {
    if (typeof q.payload === 'string') { body = q.payload; if (q.contentType) h['Content-Type'] = q.contentType; }
    else { body = new URLSearchParams(q.payload).toString(); h['Content-Type'] = 'application/x-www-form-urlencoded'; }
  }
  var resp = await fetch(q.url, { method: String(q.method || (body ? 'post' : 'get')).toUpperCase(), headers: h, body: body });
  var buf = new Uint8Array(await resp.arrayBuffer());
  t.resolved[need.key] = { code: resp.status, type: resp.headers.get('Content-Type') || '', b64: __b64enc(buf) };
}

/** إرسال تليجرام اللي اتأجل — بالترتيب، مع تبديل أرقام الرسايل المؤقتة بالحقيقية */
async function __sendOut(out) {
  var ids = {};
  for (var i = 0; i < out.length; i++) {
    var o = out[i], body = o.payload;
    Object.keys(ids).forEach(function (q) { body = body.split('"' + q + '"').join(String(ids[q])); });
    if (/"__Q\d+"/.test(body)) continue;   // رسالة أصلها ما اتبعتتش
    try {
      var r = await fetch(o.url, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: body });
      var j = await r.json();
      if (j && j.ok && j.result && j.result.message_id) ids[o.q] = j.result.message_id;
      else if (j && !j.ok) console.warn(o.method + ' failed: ' + JSON.stringify(j).slice(0, 300));
    } catch (e) { console.warn('tg ' + o.method + ': ' + e); }
  }
}

var __queue = Promise.resolve();   // تشغيلة واحدة في نفس الوقت جوه الـ isolate (الكود متزامن والذاكرة مشتركة)
function __serial(fn) { var p = __queue.then(fn, fn); __queue = p.catch(function () {}); return p; }

/** يشغّل دالة من Code.gs: تحميل ← تشغيل ← (لو محتاج حاجة: يجيبها ويعيد) ← حفظ ← تليجرام */
async function __run(env, ctx, fn, opts) {
  opts = opts || {};
  __ENV.BASE_URL = env.BASE_URL || __ENV.BASE_URL;
  __ENV.secret = {}; ['TELEGRAM_BOT_TOKEN', 'ANTHROPIC_API_KEY', 'GEMINI_API_KEY'].forEach(function (k) { if (env[k]) __ENV.secret[k] = env[k]; });
  return __serial(async function () {
    var resolved = {}, result, t;
    for (var attempt = 0; attempt < 12; attempt++) {
      await __sync(env.DB, attempt > 0);
      __T = __newTx(); __T.resolved = resolved; t = __T;
      var err = null;
      try { result = fn(); } catch (e) { err = e; }
      if (t.need) {   // الكود طلب حاجة (حتى لو مسكها بـ try/catch) → نجيبها ونعيد من الأول
        await __resolve(env, t.need, t);
        __T = null; continue;
      }
      if (err) { __T = null; await __sync(env.DB, true); throw err; }
      break;
    }
    if (t.need) throw new Error('محاولات كتير للبيانات الخارجية');
    __T = null;
    await __flush(env.DB, t);
    if (t.out.length) { var p = __sendOut(t.out); if (ctx && ctx.waitUntil && !opts.awaitSends) ctx.waitUntil(p); else await p; }
    return result;
  });
}

function __cors(h) { h = h || {}; h['Access-Control-Allow-Origin'] = '*'; h['Access-Control-Allow-Methods'] = 'GET, POST, OPTIONS'; h['Access-Control-Allow-Headers'] = 'Content-Type'; return h; }
function __outToResponse(o) {
  if (!o) return new Response('', { status: 204, headers: __cors() });
  if (o.t !== undefined) return new Response(o.t, { headers: __cors({ 'Content-Type': (o.type || 'text/plain') + '; charset=utf-8' }) });
  if (o.h !== undefined) {
    var html = o.h; if (o.title && !/<title>/i.test(html)) html = '<title>' + __xesc(o.title) + '</title>' + html;
    if (!/<meta[^>]+viewport/i.test(html)) html = '<meta name="viewport" content="width=device-width, initial-scale=1">' + html;
    return new Response('<!DOCTYPE html><meta charset="utf-8">' + html, { headers: __cors({ 'Content-Type': 'text/html; charset=utf-8' }) });
  }
  return new Response(String(o), { headers: __cors() });
}

/* ===== إدارة: نقل البيانات / نسخة للشيت / ربط تليجرام — بمفتاح ADMIN_KEY ===== */
async function __admin(req, env, ctx, url) {
  if (!env.ADMIN_KEY || req.headers.get('X-Admin-Key') !== env.ADMIN_KEY) return new Response('no', { status: 403 });
  var db = env.DB, op = url.pathname.slice(7), J = function (o) { return new Response(JSON.stringify(o), { headers: { 'Content-Type': 'application/json' } }); };
  await __schema(db);
  if (op === 'import') {   // {reset, sheets:{name:[[..]]}, props:{}, order:[]}
    var b = await req.json(), st = [];
    if (b.reset) { await db.batch(['DELETE FROM rows', 'DELETE FROM gone', 'DELETE FROM props', 'DELETE FROM sheets', "UPDATE meta SET v = v + 1 WHERE k='seq'"].map(function (q) { return db.prepare(q); })); }
    var seq = +(await db.prepare("UPDATE meta SET v = v + 1 WHERE k='seq' RETURNING v").first()).v, n = 0;
    (b.order || Object.keys(b.sheets || {})).forEach(function (name, i) { st.push(db.prepare("INSERT OR IGNORE INTO sheets (name, pos) VALUES (?, ?)").bind(name, i)); });
    Object.keys(b.sheets || {}).forEach(function (name) {
      (b.sheets[name] || []).forEach(function (r) { st.push(db.prepare("INSERT INTO rows (sheet, v, seq) VALUES (?, ?, ?)").bind(name, JSON.stringify(r), seq)); n++; });
    });
    Object.keys(b.props || {}).forEach(function (k) { st.push(db.prepare("INSERT OR REPLACE INTO props (k, v, seq) VALUES (?, ?, ?)").bind(k, String(b.props[k]), seq)); });
    for (var i = 0; i < st.length; i += 400) await db.batch(st.slice(i, i + 400));
    __S.ready = false; __S.seq = -1;
    return J({ ok: true, rows: n, props: Object.keys(b.props || {}).length });
  }
  if (op === 'export') {   // كل الشيتات (للنسخة في جوجل شيت)
    var sh = (await db.prepare("SELECT name FROM sheets ORDER BY pos, name").all()).results.map(function (r) { return r.name; });
    var rows = (await db.prepare("SELECT sheet, v FROM rows ORDER BY id").all()).results, o = {};
    sh.forEach(function (n) { o[n] = []; });
    rows.forEach(function (r) { (o[r.sheet] = o[r.sheet] || []).push(JSON.parse(r.v)); });
    return J({ ok: true, order: sh, sheets: o, at: Date.now() });
  }
  if (op === 'webhook') {   // ربط بوت تليجرام بالسيرفر الجديد
    var hook = url.origin + '/tg/' + env.TG_SECRET;
    var r = await fetch('https://api.telegram.org/bot' + env.TELEGRAM_BOT_TOKEN + '/setWebhook', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ url: hook, allowed_updates: ['message', 'callback_query'], drop_pending_updates: false }) });
    return J(await r.json());
  }
  if (op === 'stats') {
    var c = (await db.prepare("SELECT sheet, COUNT(*) n FROM rows GROUP BY sheet").all()).results;
    return J({ ok: true, sheets: c, seq: (await db.prepare("SELECT v FROM meta WHERE k='seq'").first()).v });
  }
  return new Response('?', { status: 404 });
}

var __worker = {
  async fetch(req, env, ctx) {
    var url = new URL(req.url);
    if (req.method === 'OPTIONS') return new Response('', { headers: __cors() });
    try {
      // تليجرام webhook: /tg/<السر>
      if (url.pathname.indexOf('/tg/') === 0) {
        if (!env.TG_SECRET || url.pathname !== '/tg/' + env.TG_SECRET) return new Response('no', { status: 403 });
        var up = await req.json();
        ctx.waitUntil(__run(env, ctx, function () {
          var c = CacheService.getScriptCache(), key = 'u_' + up.update_id;
          if (c.get(key)) return; c.put(key, '1', 21600);
          handleUpdate_(up);
        }, { awaitSends: true }).catch(function (e) { console.error('update ' + up.update_id + ': ' + (e && e.stack || e)); }));
        return new Response('ok');
      }
      if (url.pathname.indexOf('/admin/') === 0) return await __admin(req, env, ctx, url);
      // التطبيق نفسه (للـ APK): /app/  — والـ API فاضل على / زي ما هو
      if (req.method === 'GET' && url.pathname === '/.well-known/assetlinks.json') return new Response(env.ASSETLINKS || '[]', { headers: { 'Content-Type': 'application/json' } });
      if (req.method === 'GET' && (url.pathname === '/app' || url.pathname.indexOf('/app/') === 0)) {
        if (url.pathname === '/app') return Response.redirect(url.origin + '/app/', 301);
        var fn = url.pathname.slice(5) || 'index.html';
        if (fn === 'config.json') return new Response(JSON.stringify({ api: env.APP_API || (url.origin + '/') }), { headers: { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' } });
        var sf = __STATIC[fn];
        if (!sf) return new Response('not found', { status: 404 });
        return new Response(sf.b64 ? new Uint8Array(__b64dec(sf.d)) : sf.d, { headers: { 'Content-Type': sf.t, 'Cache-Control': /\.(png)$/.test(fn) ? 'public, max-age=86400' : 'no-cache' } });
      }
      if (url.searchParams.get('file')) {   // صور/إمضاءات اتحفظت
        var f = await env.DB.prepare("SELECT name, type, data FROM files WHERE id = ?").bind(url.searchParams.get('file')).first();
        if (!f) return new Response('not found', { status: 404 });
        return new Response(new Uint8Array(__b64dec(f.data)), { headers: { 'Content-Type': f.type || 'application/octet-stream', 'Cache-Control': 'private, max-age=86400' } });
      }
      if (req.method === 'POST') {
        var body = await req.text();
        var o = await __run(env, ctx, function () { return doPost({ postData: { contents: body, type: req.headers.get('Content-Type') || '' }, parameter: Object.fromEntries(url.searchParams) }); });
        return __outToResponse(o);
      }
      var params = Object.fromEntries(url.searchParams);
      var g = await __run(env, ctx, function () { return doGet({ parameter: params, queryString: url.search.slice(1) }); });
      return __outToResponse(g);
    } catch (e) {
      console.error(e && e.stack || e);
      return new Response(JSON.stringify({ ok: false, error: 'سيرفر: ' + (e && e.message || e) }), { status: 500, headers: __cors({ 'Content-Type': 'application/json' }) });
    }
  },
  async scheduled(ev, env, ctx) {
    var cron = ev.cron || '';
    if (/^0 6 /.test(cron)) {   // 8 الصبح بتوقيت القاهرة = 6 UTC (الشتا)
      await __run(env, ctx, function () { try { dailyDigest(); } catch (x) { console.warn('digest ' + x); } }, { awaitSends: true });
      return;
    }
    await __run(env, ctx, function () {
      try { checkDispatchLate_(); } catch (x) { console.warn('late: ' + x); }
      try { checkStalePours_(); } catch (x) { console.warn('stale: ' + x); }
      try { shiftCheck_(); } catch (x) { console.warn('shift: ' + x); }
    }, { awaitSends: true });
  }
};
var __STATIC = {"index.html": {"t": "text/html; charset=utf-8", "d": "<!DOCTYPE html>\n<html lang=\"ar\" dir=\"rtl\">\n<head>\n<meta charset=\"utf-8\">\n<meta name=\"viewport\" content=\"width=device-width, initial-scale=1, viewport-fit=cover\">\n<meta name=\"theme-color\" content=\"#0f3d5e\">\n<meta name=\"color-scheme\" content=\"light only\">\n<link rel=\"manifest\" href=\"manifest.json\">\n<link rel=\"icon\" href=\"icon-192.png\">\n<link rel=\"apple-touch-icon\" href=\"icon-192.png\">\n<title>Ready Mix Management</title>\n<style>\n:root{color-scheme:light only;--b:#0f3d5e;--b2:#14607e;--acc:#f28c28;--g:#15803d;--r:#c62828;--y:#d99a00;--bg:#f1f4f8;--line:#e3e8ef;--ink:#16202b;--mut:#64748b}\n*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}\nbody{margin:0;font-family:system-ui,\"Segoe UI\",\"Noto Sans Arabic\",Tahoma,Arial,sans-serif;background:var(--bg);color:var(--ink);font-size:calc(17px * var(--z,1));padding-bottom:90px;-webkit-text-size-adjust:100%;line-height:1.45}\nheader{background:linear-gradient(135deg,var(--b) 0%,var(--b2) 100%);color:#fff;padding:12px 14px 14px;display:flex;justify-content:space-between;align-items:center;position:sticky;top:0;z-index:5;box-shadow:0 2px 12px #0f3d5e33;border-radius:0 0 18px 18px}\nheader .brand{display:flex;align-items:center;gap:10px}\nheader .logo{width:38px;height:38px;border-radius:11px;background:#ffffff1f;display:grid;place-items:center;flex:none}\nheader b{font-size:15.5px;letter-spacing:.2px;white-space:nowrap}\nheader button{white-space:nowrap}\nheader small{opacity:.85;font-size:12.5px}\nheader .own{display:block;font-size:10.5px;opacity:.6;margin-top:1px}\n.net{font-size:12px;padding:4px 10px;border-radius:20px;background:#ffffff26;white-space:nowrap}\n.card{background:#fff;margin:12px;padding:14px;border-radius:16px;box-shadow:0 1px 2px #0f172a0d,0 4px 14px #0f172a0a;border:1px solid #eef1f5}\n.card h3{margin:0 0 10px;font-size:calc(16px * var(--z,1));display:flex;justify-content:space-between;align-items:center;gap:6px;color:var(--b);font-weight:700}\nlabel{font-size:calc(13.5px * var(--z,1));color:var(--mut);display:block;margin-bottom:4px;font-weight:600}\n#noteEd{position:fixed;inset:0;z-index:9999;background:#fff;display:flex;flex-direction:column;padding:10px;gap:8px}#noteEd .neTop{display:flex;align-items:center;justify-content:space-between;gap:8px}#noteEd .neTop b{font-size:17px;flex:1}#noteEd .neBtns{display:flex;gap:6px}#noteEd .neBtns .btn{width:auto;padding:10px 16px}#noteEd textarea{flex:1;font-size:21px;line-height:1.6;resize:none}[data-note]{background:#f4f9ff;cursor:pointer}#noteEd{overflow-y:auto}#noteEd #dvN{flex:none;font-size:16px;min-height:80px}\ninput,select,textarea{width:100%;font-size:calc(18px * var(--z,1));padding:11px 10px;border:1.5px solid var(--line);border-radius:12px;background:#f8fafc;font-family:inherit;color:var(--ink);transition:border-color .15s,background .15s}\ninput:focus,select:focus,textarea:focus{outline:none;border-color:var(--b2);background:#fff;box-shadow:0 0 0 3px #14607e22}\n.g2{display:grid;grid-template-columns:1fr 1fr;gap:10px}.g3{display:grid;grid-template-columns:1fr 1fr 1fr;gap:8px}.g4{display:grid;grid-template-columns:repeat(4,1fr);gap:6px}\nbutton{font-family:inherit;font-size:calc(17px * var(--z,1));border:0;border-radius:12px;padding:12px;cursor:pointer;font-weight:600;transition:transform .08s,filter .15s}\nbutton:active{transform:scale(.97);filter:brightness(.95)}\n.btn{background:linear-gradient(135deg,var(--b) 0%,var(--b2) 100%);color:#fff;width:100%;box-shadow:0 2px 6px #0f3d5e33}\n.btn.g{background:linear-gradient(135deg,#15803d,#1f9d55)}.btn.y{background:linear-gradient(135deg,#b45309,#d97706)}.btn.r{background:linear-gradient(135deg,#b91c1c,#dc2626)}\n.btn.l{background:#eaf1f7;color:var(--b);box-shadow:none}\n.big{font-size:calc(18px * var(--z,1));padding:16px;border-radius:14px}\n.now{background:#e7f6ec;color:var(--g);font-weight:700;width:100%;padding:12px 4px;font-size:calc(15px * var(--z,1))}\n.tm input{text-align:center;font-weight:700;color:var(--b)}\n.tm label{text-align:center}\n.mini{font-size:calc(13px * var(--z,1));padding:7px 11px;width:auto;border-radius:20px}\n.del{background:#fdecec;color:var(--r)}\n.row{display:flex;gap:8px;align-items:center}\n.list .it{display:flex;justify-content:space-between;align-items:center;gap:8px;padding:13px 14px;border-bottom:1px solid #f0f3f7;cursor:pointer}\n.list .it:last-child{border-bottom:0}\n.list .it:active{background:#f6f9fc}\n.st{font-size:calc(13px * var(--z,1));padding:4px 10px;border-radius:20px;white-space:nowrap;font-weight:600}\n.st.p{background:#fff4d6;color:#8a6100}.st.s{background:#e4f0fb;color:var(--b)}.st.f{background:#e7f6ec;color:var(--g)}\n.alert{margin:12px;padding:11px 12px;border-radius:14px;font-size:14px;line-height:1.75}\n.alert.r{background:#fdecec;border-right:5px solid var(--r)}.alert.y{background:#fff6dc;border-right:5px solid var(--y)}\n.badge{font-size:calc(12px * var(--z,1));padding:2px 9px;border-radius:20px;background:#fdecec;color:var(--r);font-weight:700}\n.badge.y{background:#fff4d6;color:#8a6100}.badge.g{background:#e7f6ec;color:var(--g)}\n.bar{position:fixed;bottom:0;left:0;right:0;background:#ffffffee;backdrop-filter:blur(8px);-webkit-backdrop-filter:blur(8px);padding:10px 10px calc(10px + env(safe-area-inset-bottom));box-shadow:0 -4px 18px #0f172a14;display:flex;gap:8px;z-index:6;border-radius:18px 18px 0 0}\n.muted{color:var(--mut);font-size:calc(15px * var(--z,1))}\n.ev{border-right:4px solid var(--y)}\n.done{opacity:.75}\n#sigWrap{position:fixed;inset:0;background:#0f172acc;display:none;z-index:20;align-items:center;justify-content:center}\n#sigBox{max-height:94vh;overflow:auto}\n#sigBox{background:#fff;border-radius:18px;padding:14px;width:94%;max-width:520px}\n#sig{width:100%;height:200px;border:2px dashed #94a3b8;border-radius:12px;touch-action:none;background:#fff}\n.toast{position:fixed;top:78px;left:50%;transform:translateX(-50%);background:#0f172aee;color:#fff;padding:11px 18px;border-radius:24px;z-index:30;font-size:14px;display:none;box-shadow:0 6px 20px #0003}\n.center{text-align:center}\n.chk{display:flex;gap:8px;align-items:center;margin-top:8px;font-size:14px}.chk input{width:auto}\n.hero{text-align:center;padding:26px 14px 6px}.hero .hl{width:84px;height:84px;margin:0 auto 12px;border-radius:24px;background:linear-gradient(135deg,var(--b),var(--b2));display:grid;place-items:center;box-shadow:0 8px 24px #0f3d5e40}\n.hero h1{margin:0;font-size:22px;color:var(--b);letter-spacing:.3px}.hero p{margin:4px 0 0;color:var(--mut);font-size:13.5px}\n.foot{text-align:center;color:#94a3b8;font-size:11.5px;padding:18px 10px 4px}\nbody.zbig .g4{grid-template-columns:repeat(2,1fr)}\nbody.zbig .g3{grid-template-columns:repeat(2,1fr)}\n</style>\n</head>\n<body>\n<header><div class=\"brand\"><span class=\"logo\"><svg width=\"24\" height=\"24\" viewBox=\"0 0 64 64\" fill=\"none\"><g stroke=\"#fff\" stroke-width=\"5\" stroke-linecap=\"round\" stroke-linejoin=\"round\"><path d=\"M8 44V30h14l6-8h10\"/><ellipse cx=\"44\" cy=\"30\" rx=\"14\" ry=\"11\" transform=\"rotate(-18 44 30)\"/><path d=\"M36 22l14 16M30 27l12 14\"/><path d=\"M8 44h50\"/></g><circle cx=\"18\" cy=\"48\" r=\"5\" fill=\"#f28c28\"/><circle cx=\"46\" cy=\"48\" r=\"5\" fill=\"#f28c28\"/></svg></span><div><b>Ready Mix Management</b><br><small id=\"who\"></small></div></div><div style=\"display:flex;gap:6px;align-items:center\"><button onclick=\"zoomUp()\" style=\"background:#ffffff22;color:#fff;padding:5px 10px;font-size:15px\">🔍 الخط</button><span class=\"net\" id=\"net\">…</span></div></header>\n<div id=\"app\"></div><div class=\"foot\">Ready Mix Management · المالك: م. مصطفى شاكر © 2026</div>\n<div id=\"sigWrap\"><div id=\"sigBox\">\n  <h3 style=\"margin:4px 0 8px\">✍️ إمضاء الفني</h3>\n  <div class=\"muted\" id=\"sigWho\"></div>\n  <div id=\"sigFoot\"></div>\n  <label style=\"margin-top:8px\">امضي هنا بصباعك</label>\n  <canvas id=\"sig\" width=\"1000\" height=\"400\"></canvas>\n  <div class=\"g3\" style=\"margin-top:8px\"><button class=\"btn l\" onclick=\"sigClear()\">مسح</button><button class=\"btn l\" onclick=\"sigClose()\">رجوع</button><button class=\"btn g\" onclick=\"finish()\">✅ إنهاء وإرسال</button></div>\n</div></div>\n<div class=\"toast\" id=\"toast\"></div>\n<script>\n// ===================== التخزين =====================\nvar KEY = 'qc_site_app_v1';\nvar S = load();\nfunction load() { try { return JSON.parse(localStorage.getItem(KEY)) || {}; } catch (e) { return {}; } }\nfunction save() { try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) { toast('⚠️ الذاكرة مليانة'); } obSoon(); }\n// ===== صندوق الإرسال في الخلفية: اللي لسه متبعتش بيتحط هنا، والموبايل يبعته لوحده أول ما النت يرجع حتى لو التطبيق مقفول =====\nfunction idb(fn) {\n  return new Promise(function (ok, no) {\n    if (!window.indexedDB) return no('no idb');\n    var q = indexedDB.open('qc_outbox', 1);\n    q.onupgradeneeded = function () { var db = q.result; if (!db.objectStoreNames.contains('out')) db.createObjectStore('out'); if (!db.objectStoreNames.contains('done')) db.createObjectStore('done'); };\n    q.onsuccess = function () { var db = q.result; try { fn(db, function (v) { db.close(); ok(v); }); } catch (e) { db.close(); no(e); } };\n    q.onerror = function () { no(q.error); };\n  });\n}\nvar obT = null;\nfunction obSoon() { clearTimeout(obT); obT = setTimeout(obRefresh, 400); }\nfunction obRefresh() {\n  if (!S.api || !S.code) return;\n  var want = {};\n  S.order.forEach(function (id) {\n    var r = S.reports[id]; if (!r || r.closedSynced || r.updatedAt <= (r.syncedAt || 0)) return;\n    if (r.handedTo && r.lostSent) return;\n    if (!r.sid && !(r.data.rows || []).length && !(r.data.events || []).length && !r.final) return;\n    var b = { action: 'sync', code: S.code, report: { id: r.id, created: r.created || 0, data: r.data, final: !!r.final } };\n    if (r.final && r.signature) b.signature = r.signature;\n    want['rep:' + id] = { url: S.api, body: JSON.stringify(b), v: r.updatedAt, since: r.pendSince || r.updatedAt };\n  });\n  var pd = (S.disp || []).filter(function (d) { return !d.synced; });\n  if (pd.length) want['disp'] = { url: S.api, body: JSON.stringify({ action: 'dispatch', code: S.code, items: pd }), v: Math.max.apply(null, pd.map(function (d) { return d.ts || 0; })), since: Math.min.apply(null, pd.map(function (d) { return d.ts || Date.now(); })), ids: pd.map(function (d) { return d.id; }) };\n  idb(function (db, done) {\n    var tx = db.transaction('out', 'readwrite'), st = tx.objectStore('out');\n    st.getAllKeys().onsuccess = function (e) { (e.target.result || []).forEach(function (k) { if (!want[k]) st.delete(k); }); Object.keys(want).forEach(function (k) { st.put(want[k], k); }); };\n    tx.oncomplete = function () { done(Object.keys(want).length); };\n  }).then(function (n) {\n    if (n && navigator.serviceWorker) navigator.serviceWorker.ready.then(function (g) { if (g.sync) return g.sync.register('outbox'); }).catch(function () {});\n  }).catch(function () {});\n}\n/** اللي الموبايل بعته في الخلفية والتطبيق مقفول: نعلّمه إنه اتبعت */\nfunction obApplyDone() {\n  return idb(function (db, done) {\n    var tx = db.transaction('done', 'readwrite'), st = tx.objectStore('done'), got = [];\n    st.openCursor().onsuccess = function (e) { var c = e.target.result; if (!c) return; got.push({ k: c.key, v: c.value }); c.delete(); c.continue(); };\n    tx.oncomplete = function () { done(got); };\n  }).then(function (got) {\n    var n = 0;\n    got.forEach(function (g) {\n      if (g.k.indexOf('rep:') === 0) {\n        var r = S.reports[g.k.slice(4)]; if (!r) return; var res = g.v.res || {};\n        if (res.ok) { if ((g.v.v || 0) > (r.syncedAt || 0)) r.syncedAt = g.v.v; if (res.sid) r.sid = res.sid; if (r.final && res.final) r.closedSynced = true; n++; }\n        else if (res.handedOver) { r.handedTo = res.owner; r.lostSent = true; n++; }\n      } else if (g.k === 'disp' && g.v.res && g.v.res.ok) { (S.disp || []).forEach(function (d) { if ((g.v.ids || []).indexOf(d.id) >= 0) d.synced = true; }); n++; }\n    });\n    if (n) { try { localStorage.setItem(KEY, JSON.stringify(S)); } catch (e) {} if (typeof render === 'function') bg(function () { if (view === 'home') render(); }); toast('📤 اتبعت في الخلفية وإنت قافل التطبيق'); }\n  }).catch(function () {});\n}\nS.reports = S.reports || {}; S.order = S.order || []; S.clients = S.clients || []; S.sites = S.sites || {}; S.disp = S.disp || []; S.dispToday = S.dispToday || [];\nvar qs = new URLSearchParams(location.search);\nif (qs.get('api')) { S.api = qs.get('api'); save(); history.replaceState(null, '', location.pathname); }\n\nvar cur = null;   // التقرير المفتوح\nvar view = 'home';\nvar liveMsgs = {};\n\nfunction uid() { return Date.now().toString(36) + Math.random().toString(36).slice(2, 8); }\nfunction pad(n) { return (n < 10 ? '0' : '') + n; }\nfunction nowHM() { var d = new Date(); return pad(d.getHours()) + ':' + pad(d.getMinutes()); }\nfunction today() { var d = new Date(); return d.getFullYear() + '-' + pad(d.getMonth() + 1) + '-' + pad(d.getDate()); }\nfunction esc(v) { return v == null ? '' : String(v).replace(/&/g, '&amp;').replace(/\"/g, '&quot;').replace(/</g, '&lt;'); }\nfunction toast(t) { var el = document.getElementById('toast'); el.textContent = t; el.style.display = 'block'; clearTimeout(toast.t); toast.t = setTimeout(function () { el.style.display = 'none'; }, 2500); }\nfunction mins(hm) { if (!hm) return null; var p = hm.split(':'); return (+p[0]) * 60 + (+p[1]); }\nfunction since(hm) { var m = mins(hm); if (m == null) return null; var n = mins(nowHM()); return (n - m + 1440) % 1440; }\n\n// ===================== الشبكة والمزامنة =====================\n/** الحاجات اللي لسه متبعتتش: من امتى؟ */\nfunction pendInfo() {\n  var now = Date.now(), list = [];\n  S.order.forEach(function (id) { var r = S.reports[id]; if (r && !r.closedSynced && !r.handedTo && ((r.data.rows || []).length || r.sid) && r.updatedAt > (r.syncedAt || 0)) { r.pendSince = r.pendSince || r.updatedAt; list.push({ t: r.pendSince, what: 'صبة ' + ((r.data.header || {}).client || '') }); } else if (r) delete r.pendSince; });\n  (S.disp || []).forEach(function (d) { if (!d.synced) list.push({ t: d.ts || now, what: 'خروج ' + (d.truck || '') }); });\n  (S.prod || []).forEach(function (d) { if (!d.synced) list.push({ t: d.ts || now, what: 'QC-F-25' }); });\n  var old = list.reduce(function (a, x) { return Math.min(a, x.t); }, now);\n  return { n: list.length, min: Math.round((now - old) / 60000), list: list };\n}\nvar pendNotified = 0;\nfunction pendWatch() {\n  var p = pendInfo(), bar = document.getElementById('pendBar');\n  if (p.n && p.min >= 10) {\n    if (!bar) { bar = document.createElement('div'); bar.id = 'pendBar'; bar.style.cssText = 'position:sticky;top:0;z-index:999;background:#c0392b;color:#fff;padding:9px 12px;font-weight:bold;text-align:center'; document.body.insertBefore(bar, document.body.firstChild); }\n    bar.innerHTML = '⚠️ فيه ' + p.n + ' حاجة متبعتتش للسيرفر من ' + p.min + ' دقيقة' + (navigator.onLine ? ' — النت ضعيف؟' : ' — مفيش نت') +\n      ' <button class=\"btn l mini\" style=\"margin-right:8px\" onclick=\"syncAll(true);if(S.role===\\'sup\\')syncDispatch(true);toast(\\'📤 بيحاول يبعت…\\')\">📤 ابعت دلوقتي</button>';\n    // التطبيق في الخلفية: إشعار كل نص ساعة\n    if (document.hidden && p.min >= 15 && Date.now() - pendNotified > 30 * 60000 && window.Notification && Notification.permission === 'granted' && navigator.serviceWorker) {\n      pendNotified = Date.now();\n      navigator.serviceWorker.ready.then(function (g) { g.showNotification('⚠️ فيه ' + p.n + ' حاجة متبعتتش', { body: 'من ' + p.min + ' دقيقة — افتح النت عشان توصل للسيرفر', tag: 'pending', renotify: true }); }).catch(function () {});\n    }\n  } else if (bar) bar.remove();\n}\nsetInterval(pendWatch, 30000); setTimeout(pendWatch, 3000);\nfunction setNet() {\n  try { pendWatch(); } catch (x) {}\n  var pend = S.order.filter(function (id) { var r = S.reports[id]; return r && !r.closedSynced && !r.handedTo && ((r.data.rows || []).length || r.sid) && r.updatedAt > (r.syncedAt || 0); }).length + S.disp.filter(function (d) { return !d.synced; }).length + (S.prod || []).filter(function (d) { return !d.synced; }).length;\n  document.getElementById('net').textContent = (navigator.onLine ? '🟢 متصل' : '🔴 من غير نت') + (pend ? ' · ⏳ ' + pend : '');\n}\nvar API_OK = /^https:\\/\\/(script\\.google(usercontent)?\\.com|[a-z0-9-]+\\.mustafashaker76\\.workers\\.dev)\\//;\nfunction api(body) {\n  try { if (S.role !== 'sup' && body && body.code && body.pend === undefined) body.pend = pendInfo().n; } catch (e) {}\n  return fetch(S.api, { method: 'POST', body: JSON.stringify(body) }).then(function (r) { return r.json(); }).then(function (res) {\n    if (res && res.moved && API_OK.test(res.moved) && res.moved !== S.api && !body._mv) { S.api = res.moved; save(); body._mv = 1; return api(body); }\n    if (res && res.resetAt) purgeBefore(res.resetAt);\n    return res;\n  });\n}\n/** المدير مسح البيانات: نشيل أي حاجة اتعملت قبل كده من الموبايل */\nfunction purgeBefore(t) {\n  if (!t || (S.resetSeen || 0) >= t) return;\n  var n = 0;\n  S.order = S.order.filter(function (id) { var r = S.reports[id]; if (!r || (r.created || 0) < t) { delete S.reports[id]; n++; return false; } return true; });\n  S.disp = S.disp.filter(function (d) { return (d.ts || 0) >= t; }); S.dispToday = []; S.prod = (S.prod || []).filter(function (d) { return (d.ts || 0) >= t; }); S.prodToday = []; S.siloQ = (S.siloQ || []).filter(function (d) { return (d.ts || 0) >= t; }); S.siloSt = [];\n  S.resetSeen = t; save();\n  if (cur && !S.reports[cur.id]) { cur = null; view = 'home'; }\n  if (n) toast('🧹 اتمسحت الصبات القديمة'); render();\n}\nvar syncing = false;\nfunction syncAll(force) {\n  setNet();\n  if (syncing || !navigator.onLine || !S.api || !S.code) return;\n  if (S.role === 'sup') { if ((S.prod || []).some(function (d) { return !d.synced; }) || force) syncProd(false); if ((S.siloQ || []).some(function (d) { return !d.synced; })) syncSilo(false); return syncDispatch(force); }\n  var ids = S.order.filter(function (id) {\n    var r = S.reports[id]; if (!r || r.closedSynced) return false;\n    // صبة اتسلمت وفيها حاجات اتسجلت من غير نت: نبعتها مرة واحدة عشان السيرفر يبلّغ اللي استلم\n    if (r.handedTo) return !r.lostSent && r.updatedAt > (r.syncedAt || 0);\n    if (!r.sid && !(r.data.rows || []).length && !(r.data.events || []).length && !r.final) return false;\n    var stale = Date.now() - (r.lastPing || 0) > 3 * 60000; // نبعت كل 3 دقايق للتنبيهات اللحظية\n    return r.updatedAt > (r.syncedAt || 0) || (force && !r.final) || (!r.final && stale);\n  });\n  // صبة فاضية لسه مش بتتسجل، بس نجيبلها العربيات الجاية\n  S.order.forEach(function (id) {\n    var r = S.reports[id];\n    if (!r || r.final || r.handedTo || !r.data.header.client || ids.indexOf(id) >= 0) return;\n    if (!force && Date.now() - Math.max(r.lastIncoming || 0, r.lastPing || 0) < 60000) return;\n    r.lastIncoming = Date.now();\n    api({ action: 'incoming', code: S.code, client: r.data.header.client, site: r.data.header.site, since: r.created || 0 }).then(function (res) {\n      if (res && res.ok) { r.incoming = res.incoming || []; notifyNew(r); save(); bg(function () { if (view === 'rep' && cur === r) renderReport(); }); }\n    }).catch(function () {});\n  });\n  if (!ids.length) return;\n  syncing = true;\n  var i = 0;\n  (function next() {\n    if (i >= ids.length) {\n      syncing = false; save(); setNet(); bg(function () { if (view === 'rep' || view === 'home') render(); });\n      var more = S.order.some(function (id) { var x = S.reports[id]; return x && !x.closedSynced && !x.handedTo && x.updatedAt > (x.syncedAt || 0); });\n      if (more) setTimeout(function () { syncAll(false); }, 300);\n      return;\n    }\n    var r = S.reports[ids[i++]], sentAt = r.updatedAt;\n    var body = { action: 'sync', code: S.code, report: { id: r.id, created: r.created || 0, data: r.data, final: !!r.final } };\n    if (r.final && r.signature) body.signature = r.signature;\n    api(body).then(function (res) {\n      if (res && res.ok) {\n        r.syncedAt = sentAt; r.lastPing = Date.now(); r.sid = res.sid;\n        if (r.final && res.final) { r.closedSynced = true; delete r.signature; }\n        else if (res.final && !r.final) {   // المدير قفلها من عنده\n          r.final = true; r.closedSynced = true; r.mgrClosed = true; save();\n          toast('🔒 الصبة #' + (res.sid || '') + ' اتقفلت من المدير — لو لسه شغال افتح صبة جديدة');\n          if (view === 'rep' && cur === r) goHome();\n        }\n        if (res.drop) try { if (applyDrop(r.data, res.drop)) { save(); toast('✂️ المدير نقل عربيات من الصبة دي لشيت عميل تاني'); bg(function () { if (view === 'rep' && cur === r) renderReport(); }); } } catch (e) {}\n        liveMsgs[r.id] = res.live || [];\n        if (res.clients) S.clients = res.clients; if (res.sites) S.sites = res.sites; if (res.lists) S.lists = res.lists;\n        r.incoming = res.incoming || []; notifyNew(r);\n        if (res.ddates && fillDates(r.data, res.ddates) && !r.final && sortRows(r.data, r.created)) { r.updatedAt = Date.now(); save(); bg(function () { if (view === 'rep' && cur === r) renderReport(); }); }\n      } else if (res && res.handedOver && !sameName(res.owner, S.name)) {\n        r.handedTo = res.owner; r.lostSent = true; save();\n        toast(res.lost ? '⚠️ عندك ' + res.lost + ' عربية في الصبة دي ماوصلتش قبل التسليم — اتبعتت لـ ' + res.owner + ' والمدير عشان يضيفوها' : '🔁 الصبة دي اتسلمت لـ ' + res.owner);\n      }\n      else if (res && res.auth === false) { toast('❌ الكود اتوقف — كلم المدير'); }\n      else toast('⚠️ ' + ((res && res.error) || 'مشكلة في الإرسال'));\n      next();\n    }).catch(function () { syncing = false; setNet(); });\n  })();\n}\nwindow.addEventListener('online', function () { setNet(); syncAll(true); });\nwindow.addEventListener('offline', setNet);\nsetInterval(function () { syncAll(false); if (view === 'rep') renderAlerts(); }, 60000);\n\nvar tSave;\n/* ===== الكيبورد: أي تحديث من السيرفر يستنى لحد ما الفني يخلص كتابة ===== */\nvar pendBg = null;\nfunction editing() {\n  if (document.getElementById('noteEd')) return true;\n  var a = document.activeElement;\n  return !!(a && (a.tagName === 'TEXTAREA' || (a.tagName === 'INPUT' && !/^(checkbox|radio|button|submit|file)$/.test(a.type))) && !a.readOnly);\n}\nfunction bg(fn) { if (editing()) { pendBg = fn; return; } fn(); }\ndocument.addEventListener('focusout', function () {\n  setTimeout(function () { if (pendBg && !editing()) { var f = pendBg; pendBg = null; f(); } }, 400);\n});\n/* ===== شاشة كتابة الملاحظات ===== */\nfunction noteEd(title, val, cb) {\n  var old = document.getElementById('noteEd'); if (old) old.remove();\n  var d = document.createElement('div'); d.id = 'noteEd';\n  d.innerHTML = '<div class=\"neTop\"><b></b><div class=\"neBtns\"><button class=\"btn\" id=\"neOk\">✅ تم</button><button class=\"btn l\" id=\"neNo\">إلغاء</button></div></div><textarea id=\"neTx\" dir=\"rtl\" placeholder=\"اكتب هنا...\"></textarea>';\n  d.querySelector('b').textContent = title || 'ملاحظة';\n  var tx = d.querySelector('textarea'); tx.value = val || '';\n  document.body.appendChild(d); document.body.style.overflow = 'hidden';\n  function close(ok) { var v = tx.value; d.remove(); document.body.style.overflow = ''; if (ok) cb(v); else if (cb.cancel) cb.cancel(); setTimeout(function () { if (pendBg && !editing()) { var f = pendBg; pendBg = null; f(); } }, 300); }\n  d.querySelector('#neOk').onclick = function () { close(true); };\n  d.querySelector('#neNo').onclick = function () { close(false); };\n  setTimeout(function () { tx.focus(); try { tx.setSelectionRange(tx.value.length, tx.value.length); } catch (e) {} }, 60);\n}\nfunction isNoteField(el) {\n  if (el.hasAttribute('data-note')) return true;\n  if (el.tagName === 'INPUT' && (el.getAttribute('inputmode') || el.hasAttribute('data-t') || el.hasAttribute('list') || el.type !== 'text')) return false;\n  var lb = el.previousElementSibling, t = (lb && lb.tagName === 'LABEL' ? lb.textContent : '') + ' ' + (el.placeholder || '');\n  return /ملاحظ|مشاكل|السبب|سبب التعديل|التفاصيل/.test(t);\n}\nfunction tagNotes(root) {\n  (root || document).querySelectorAll('#app input, #app textarea').forEach(function (el) {\n    if (el._nt || el.disabled || !isNoteField(el)) return;\n    el._nt = 1; el.readOnly = true; el.setAttribute('data-note', ''); if (!el.value) el.placeholder = '✏️ اضغط هنا واكتب';\n  });\n}\nnew MutationObserver(function () { tagNotes(); }).observe(document.getElementById('app'), { childList: true, subtree: true });\ndocument.addEventListener('click', function (e) {\n  var el = e.target.closest && e.target.closest('[data-note]'); if (!el || el.disabled) return;\n  e.preventDefault();\n  var lb = el.previousElementSibling, title = lb && lb.tagName === 'LABEL' ? lb.textContent : (el.placeholder && el.placeholder.indexOf('اضغط') < 0 ? el.placeholder : 'ملاحظة');\n  noteEd(title, el.value, function (v) {\n    if (el.tagName === 'INPUT') v = v.replace(/\\s*\\n+\\s*/g, ' - ').trim(); el.value = v; el.dispatchEvent(new Event('input', { bubbles: true })); el.dispatchEvent(new Event('change', { bubbles: true }));\n  });\n});\nfunction touch() { if (!cur) return; cur.updatedAt = Date.now(); save(); setNet(); clearTimeout(tSave); tSave = setTimeout(function () { syncAll(false); }, 2500); }\n\n// ===================== الشاشات =====================\nfunction render() {\n  if (S.role !== 'sup' && view === 'home') try { autoClean(12); } catch (e) {}\n  document.getElementById('who').textContent = S.name ? (S.mgr ? '👔 المدير: ' : S.role === 'sup' ? 'المشرف: ' : 'الفني: ') + S.name : '';\n  setNet();\n  if (!S.api) return renderNoApi();\n  if (!S.code) return renderLogin();\n  if (S.role === 'sup' && cur && cur.mgrSid) {\n    if (view === 'rep') return renderReport(); if (view === 'head') return renderHeader();\n    if (view === 'left' && leftForm) return renderLeft(); if (view === 'move' && moveForm) return renderMove(); if (view === 'pump' && pumpForm) return renderPump();\n  }\n  if (S.mgr && view === 'act') return renderAct();\n  if (S.mgr && view === 'mdisp') return renderMDisp();\n  if (S.mgr && view === 'admin') return renderAdmin();\n  if (S.role === 'sup') { if (view === 'prod') return renderProd(); if (view === 'silo') return renderSilo(); if (view === 'book') return renderBook(); if (view === 'rep13') return renderProdRep(); if (view === 'pours' || view === 'pour') view = 'home'; return renderSup(); }\n  if (view === 'rep' && cur) return renderReport();\n  if (view === 'head' && cur) return renderHeader();\n  if (view === 'left' && cur && leftForm) return renderLeft();\n  if (view === 'move' && cur && moveForm) return renderMove();\n  if (view === 'pump' && cur && pumpForm) return renderPump();\n  renderHome();\n}\nfunction renderNoApi() {\n  document.getElementById('app').innerHTML = '<div class=\"card center\"><h3 style=\"justify-content:center\">⚠️ التطبيق مش متوصل بالسيرفر</h3><p>افتح التطبيق من <b>اللينك اللي بعته المدير</b> (مش من البحث).</p>' +\n    '<p class=\"muted\">أو انسخ اللينك اللي المدير بعته والصقه هنا:</p><input id=\"apiLink\" placeholder=\"الصق اللينك هنا\" dir=\"ltr\" style=\"text-align:left\"><div style=\"height:8px\"></div><button class=\"btn big\" onclick=\"setApiLink()\">🔗 اتصال</button></div>';\n  // لو فيه config.json على الموقع فيه لينك السيرفر، نستخدمه لوحده\n  fetch('config.json', { cache: 'no-store' }).then(function (r) { return r.ok ? r.json() : null; }).then(function (c) { if (c && API_OK.test(c.api || '') && !S.api) { S.api = c.api; save(); render(); } }).catch(function () {});\n}\nfunction setApiLink() {\n  var v = (document.getElementById('apiLink').value || '').trim(), m = /[?&]api=([^&\\s]+)/.exec(v);\n  if (m) v = decodeURIComponent(m[1]);\n  if (!API_OK.test(v)) return toast('⚠️ اللينك ده مش صح — انسخ اللينك اللي المدير بعته كله');\n  S.api = v; save(); toast('✅ اتوصل'); render();\n}\nfunction renderLogin() {\n  document.getElementById('app').innerHTML = '<div class=\"hero\"><div class=\"hl\"><svg width=\"50\" height=\"50\" viewBox=\"0 0 64 64\" fill=\"none\"><g stroke=\"#fff\" stroke-width=\"5\" stroke-linecap=\"round\" stroke-linejoin=\"round\"><path d=\"M8 44V30h14l6-8h10\"/><ellipse cx=\"44\" cy=\"30\" rx=\"14\" ry=\"11\" transform=\"rotate(-18 44 30)\"/><path d=\"M36 22l14 16M30 27l12 14\"/><path d=\"M8 44h50\"/></g><circle cx=\"18\" cy=\"48\" r=\"5\" fill=\"#f28c28\"/><circle cx=\"46\" cy=\"48\" r=\"5\" fill=\"#f28c28\"/></svg></div><h1>Ready Mix Management</h1><p>إدارة الخرسانة الجاهزة — من المحطة للموقع</p></div><div class=\"card\"><h3>🔑 تسجيل الدخول</h3><label>الكود اللي إداهولك المدير</label><input id=\"code\" inputmode=\"numeric\" autocomplete=\"off\"><div style=\"height:10px\"></div><button class=\"btn big\" onclick=\"login()\">دخول</button><p class=\"muted\">أول مرة بس محتاج نت. بعد كده التطبيق بيشتغل من غير نت.</p></div>';\n}\nfunction login() {\n  var c = document.getElementById('code').value.trim();\n  if (!c) return;\n  if (!navigator.onLine) return toast('محتاج نت أول مرة بس');\n  toast('⏳ بيتأكد…');\n  api({ action: 'login', code: c }).then(function (r) {\n    if (!r.ok) return toast('❌ ' + (r.error || 'الكود غلط'));\n    S.code = c; S.name = r.name; S.role = r.role || 'tech'; S.mgr = !!r.mgr; if (r.shiftInfo) S.shiftInfo = r.shiftInfo; S.clients = r.clients || []; S.sites = r.sites || {}; if (r.lists) S.lists = r.lists; if (r.silos) S.siloSt = r.silos; if (r.admix) S.admix = r.admix; if (r.admTypes) S.admTypes = r.admTypes; if (r.mixes) S.mixes = r.mixes; if (r.siloWarn) S.siloWarn = r.siloWarn; save(); render(); syncAll(true); restoreMine(true);\n  }).catch(function () { toast('❌ مقدرتش أوصل للسيرفر'); });\n}\n/** عربية جديدة خرجت للفني: صوت/اهتزاز + إشعار على الموبايل */\n/** العربية دي الفني كتبها بإيده قبل كده (مثلاً وهو من غير نت)؟ نفس الرقم + وقت خروج قريب */\nfunction tkey(t) { return String(t || '').toUpperCase().replace(/[\\s\\-_.]/g, '').replace(/^T(?=\\d)/, ''); }\nfunction hm2m(t) { var m = /^(\\d{1,2}):(\\d{2})/.exec(t || ''); return m ? +m[1] * 60 + +m[2] : null; }\nfunction typedAlready(rows, x) {\n  var xe = hm2m(x.exit);\n  return (rows || []).some(function (r) {\n    if (r.dispatch_id || r.diverted || tkey(r.truck) !== tkey(x.truck)) return false;\n    var re = hm2m(r.exit), ra = hm2m(r.arrival || r.start);\n    if (re !== null && xe !== null && Math.abs(re - xe) <= 15) return true;\n    if (ra !== null && xe !== null && r.arrDate && x.date) { var df = dayNum(r.arrDate) * 1440 + ra - (dayNum(x.date) * 1440 + xe); return df >= 0 && df <= 360; }\n    return false;\n  });\n}\nfunction notifyNew(r) {\n  r.seenInc = r.seenInc || {};\n  var first = !r.incInit; r.incInit = 1;\n  (r.incoming || []).forEach(function (x) {\n    if (r.seenInc[x.id]) return; r.seenInc[x.id] = 1;\n    if (typedAlready(r.data.rows, x)) return;\n    if (first || x.broken) return;\n    var msg = 'عربية ' + (x.truck || '') + ' خرجت ' + (x.exit || '') + ' لـ ' + (r.data.header.client || '') + ' — ' + (x.qty_m3 || '') + ' م³' + (x.grade ? ' ' + x.grade : '');\n    toast('🚚 ' + msg);\n    try { navigator.vibrate && navigator.vibrate([400, 150, 400, 150, 400]); } catch (e) {}\n    try {\n      if (window.Notification && Notification.permission === 'granted' && navigator.serviceWorker)\n        navigator.serviceWorker.ready.then(function (reg) { reg.showNotification('🚚 عربية جاية', { body: msg, tag: x.id, renotify: true, vibrate: [400, 150, 400], icon: 'icon-192.png', lang: 'ar', dir: 'rtl' }); });\n    } catch (e) {}\n  });\n}\nfunction askNotif() {\n  if (!window.Notification) return toast('الموبايل ده مش بيدعم الإشعارات من المتصفح');\n  Notification.requestPermission().then(function (p) { toast(p === 'granted' ? '✅ الإشعارات اشتغلت' : '❌ الإشعارات اترفضت — فعّلها من إعدادات المتصفح'); render(); });\n}\nfunction renderHome() {\n  var h = '<div style=\"padding:10px\" class=\"g2\"><button class=\"btn g big\" onclick=\"newReport()\">➕ صبة جديدة</button><button class=\"btn big\" onclick=\"showOpen()\">🔁 استلام صبة شغالة</button></div>' +\n    (window.Notification && Notification.permission === 'default' ? '<div style=\"padding:0 10px 8px\"><button class=\"btn l\" style=\"width:100%\" onclick=\"askNotif()\">🔔 فعّل إشعار العربيات الجاية</button></div>' : '');\n  var items = S.order.slice().reverse().map(function (id) {\n    var r = S.reports[id]; if (!r) return '';\n    var hd = r.data.header || {}, n = (r.data.rows || []).length;\n    if (r.handedTo && sameName(r.handedTo, S.name)) { delete r.handedTo; save(); }\n    var st = r.handedTo ? '<span class=\"st s\">🔁 اتسلمت لـ ' + esc(r.handedTo) + '</span>' : r.closedSynced ? '<span class=\"st f\">✅ خلصت واتبعتت</span>' : r.final ? '<span class=\"st p\">⏳ خلصت — مستنية نت</span>' :\n      (!n && !r.sid ? '<span class=\"st s\">📝 لسه فاضية</span>' : (hd.date && hd.date < today() && n) ? '<span class=\"st p\" style=\"background:#fdecea;color:#c0392b\">📅 من يوم فات — اقفلها</span>' : r.updatedAt > (r.syncedAt || 0) ? '<span class=\"st p\">⏳ شغالة — مستنية نت</span>' : '<span class=\"st s\">🟢 شغالة</span>');\n    var canDel = !r.final && !r.closedSynced && !r.handedTo && !n;\n    return '<div class=\"it\" onclick=\"openRep(\\'' + id + '\\')\"><div><b>' + esc(hd.client || 'بدون عميل') + (hd.site ? ' — ' + esc(hd.site) : '') + '</b><br><span class=\"muted\">' + esc(hd.element || '') + ' · ' + esc(hd.date) + ' · ' + n + ' عربية</span></div>' +\n      '<div style=\"display:flex;gap:6px;align-items:center\">' + st + (canDel ? '<button class=\"mini del\" onclick=\"event.stopPropagation();delReport(\\'' + id + '\\')\">🗑</button>' : '') + '</div></div>';\n  }).join('');\n  h += '<div class=\"card list\" style=\"padding:0\">' + (items || '<p class=\"center muted\" style=\"padding:20px\">مفيش صبات لسه</p>') + '</div>';\n  h += '<div style=\"padding:10px\" class=\"g2\"><button class=\"btn l\" onclick=\"refreshLists()\">🔄 تحديث</button><button class=\"btn l\" onclick=\"cleanup()\">🧹 مسح القديم</button></div>';\n  h += '<p class=\"center muted\"><a href=\"#\" onclick=\"logout();return false\">خروج</a></p>';\n  document.getElementById('app').innerHTML = h;\n}\nfunction refreshLists() {\n  if (!navigator.onLine) return toast('مفيش نت');\n  toast('⏳ بيحدّث…');\n  api({ action: 'login', code: S.code }).then(function (r) { if (r.ok) { S.clients = r.clients || []; S.sites = r.sites || {}; if (r.lists) S.lists = r.lists; if (r.silos) S.siloSt = r.silos; if (r.admix) S.admix = r.admix; if (r.admTypes) S.admTypes = r.admTypes; if (r.mixes) S.mixes = r.mixes; save(); toast('✅ القوايم اتحدثت'); } }).catch(function () {});\n  syncAll(true); restoreMine(false);\n}\n/** الفني دخل من موبايل تاني: نرجّعله صباته الشغالة من السيرفر */\nfunction restoreMine(announce) {\n  if (S.role === 'sup' || !navigator.onLine) return;\n  api({ action: 'open', code: S.code }).then(function (r) {\n    if (!r || !r.ok) return;\n    S.openCache = r.open || [];\n    var mine = (r.open || []).filter(function (o) { return o.owner === S.name && !S.reports[o.repId]; });\n    if (!mine.length) return;\n    var n = 0;\n    (function next() {\n      if (!mine.length) { save(); if (view === 'home') render(); if (n && announce !== null) toast('✅ رجعتلك ' + n + ' صبة شغالة من السيرفر'); return; }\n      var o = mine.shift();\n      api({ action: 'takeover', code: S.code, repId: o.repId }).then(function (t) {\n        if (t && t.ok) { var now = Date.now(); S.reports[o.repId] = { id: o.repId, created: t.created || now, sid: t.sid, data: t.data, updatedAt: now, syncedAt: now, lastPing: 0 };\n          if (S.order.indexOf(o.repId) < 0) S.order.push(o.repId); n++; }\n        next();\n      }).catch(next);\n    })();\n  }).catch(function () {});\n}\nfunction delReport(id) {\n  var r = S.reports[id]; if (!r) return;\n  if (!confirm('تمسح الصبة دي؟ (' + ((r.data.header || {}).client || 'بدون عميل') + ')')) return;\n  if (r.sid && navigator.onLine) api({ action: 'discard', code: S.code, repId: id }).catch(function () {});\n  delete S.reports[id]; S.order = S.order.filter(function (x) { return x !== id; }); save(); render();\n}\nfunction logout() { if (confirm('خروج؟ الصبات اللي متبعتتش هتفضل محفوظة.')) { delete S.code; save(); render(); } }\n/** صبة خلصت واتبعتت، أو اتسلمت لفني تاني ومفيش حاجة عليها مستنية = تتشال من الموبايل (فاضلة على السيرفر وفي «الصبات في المواقع») */\nfunction doneRep(r) { return r && !r.mgrSid && (r.closedSynced || (r.handedTo && (r.lostSent || r.updatedAt <= (r.syncedAt || 0)))); }\nfunction autoClean(hrs) {\n  var n = 0, lim = Date.now() - hrs * 3600000;\n  S.order = S.order.filter(function (id) { var r = S.reports[id]; if (doneRep(r) && (r.updatedAt || 0) < lim && (!cur || cur.id !== id)) { delete S.reports[id]; n++; return false; } return true; });\n  Object.keys(S.reports).forEach(function (id) { if (S.order.indexOf(id) < 0 && doneRep(S.reports[id])) delete S.reports[id]; });\n  if (n) save(); return n;\n}\nfunction cleanup() {\n  var n = autoClean(0);\n  render(); toast(n ? 'اتمسح ' + n : 'مفيش حاجة خلصت تتمسح');\n}\n/** قبل ما الصبة الجديدة تبدأ: فيه صبة مفتوحة لنفس العميل والموقع؟ (زي ما حصل لما المضخة عطلت ومضخة تانية جت مكانها) */\nfunction headNext() {\n  var h = cur.data.header; if (!h.client) return toast('اختار العميل');\n  function go() { view = 'rep'; render(); syncAll(true); }\n  if (cur.sid || (cur.data.rows || []).length) return go();   // صبة قديمة بنعدّل الهيدر بتاعها\n  function same(o) { return o && sameName(o.client, h.client) && (!o.site || !h.site || sameName(o.site, h.site)); }\n  function ask(list) {\n    var o = (list || []).filter(function (x) { return x.repId !== cur.id && same(x); })[0];\n    var loc = S.order.map(function (id) { return S.reports[id]; }).filter(function (r) { return r && r !== cur && !r.final && !r.handedTo && same((r.data || {}).header); })[0];\n    if (!o && !loc) return go();\n    var who = o ? ('#' + (o.sid || '') + ' مع ' + o.owner + ' (' + (o.element || '') + ' · ' + o.trucks + ' عربية' + (o.last ? ' · آخر تسجيل ' + o.last : '') + ')') : ('مفتوحة عندك على الموبايل (' + ((loc.data.header || {}).element || '') + ')');\n    if (confirm('⚠️ فيه صبة مفتوحة لنفس الموقع: ' + who + '\\n\\nلو المضخة عطلت واتغيرت، أو بتكمّل نفس الصب:\\nمتفتحش صبة جديدة — ' + (o && !sameName(o.owner, S.name) ? 'استلمها من «🔁 استلام صبة شغالة» وسجّل فيها «🔧 تغيير المضخة».' : 'افتحها وسجّل فيها «🔧 تغيير المضخة».') +\n      '\\n\\nدوس «إلغاء» عشان ترجع، أو «موافق» لو دي فعلاً صبة تانية (مضخة شغالة في نفس الوقت على عنصر تاني).')) go();\n  }\n  if (navigator.onLine) api({ action: 'open', code: S.code }).then(function (r) { if (r && r.ok) { S.openCache = r.open || []; save(); } ask(r && r.ok ? r.open : S.openCache); }).catch(function () { ask(S.openCache); });\n  else ask(S.openCache);\n}\nfunction newReport() {\n  var id = uid();\n  S.reports[id] = { id: id, created: Date.now(), updatedAt: Date.now(), data: { header: { date: today(), technician: S.name, pour_method: 'مضخة' }, rows: [], events: [], footer: {} } };\n  S.order.push(id); save(); cur = S.reports[id]; view = 'head'; render();\n}\nvar expandedRows = new WeakSet();\nfunction openRep(id) { cur = S.reports[id]; expandedRows = new WeakSet(); view = 'rep'; render(); setTimeout(function () { var el = document.getElementById('lastRow'); if (el) { el.scrollIntoView({ block: 'start' }); window.scrollBy(0, -80); } }, 30); cur.lastPing = 0; syncAll(false); }\nfunction goHome() { view = 'home'; cur = null; render(); }\n\nfunction fld(path, lab, val, attrs) { return '<div><label>' + lab + '</label><input data-p=\"' + path + '\" value=\"' + esc(val) + '\" ' + (attrs || '') + ' oninput=\"setP(this)\"></div>'; }\n/* كمية العربية الواحدة مش التراكمي */\ndocument.addEventListener('change', function (e) {\n  var t = e.target, p = t.getAttribute && t.getAttribute('data-p');\n  if (!p || !/^rows\\.\\d+\\.qty_m3$/.test(p)) return;\n  var v = Number(String(t.value).replace(',', '.'));\n  if (v > 12 && !confirm('⚠️ ' + v + ' م³ في عربية واحدة؟\\nاكتب كمية العربية دي لوحدها (مثلاً 9) مش الإجمالي التراكمي.\\n\\nلو الرقم صح فعلاً ادوس «موافق».')) { t.value = ''; setP(t); }\n}, true);\nfunction setP(el) {\n  var ps = el.getAttribute('data-p').split('.'), o = cur.data;\n  for (var i = 0; i < ps.length - 1; i++) o = o[ps[i]];\n  var k = ps[ps.length - 1], v = el.type === 'checkbox' ? el.checked : el.value;\n  if (el.getAttribute('data-n') !== null && v !== '' && typeof v === 'string') { var n = Number(v.replace(',', '.')); if (!isNaN(n)) v = n; }\n  if (v === '') v = null;\n  o[k] = v; touch();\n}\n\n// ===================== قوايم الاختيار =====================\nfunction L(k) { return ((S.lists || {})[k] || []).map(function (x) { return typeof x === 'object' ? x.t : String(x); }); }\nfunction selF(path, lab, val, opts, attrs) {\n  var v = val == null ? '' : String(val), o = opts.slice(); if (v && o.indexOf(v) < 0) o.unshift(v);\n  var dis = /disabled/.test(attrs || '') ? ' disabled' : '';\n  return '<div><label>' + lab + '</label><select data-p=\"' + path + '\" data-lab=\"' + esc(lab) + '\"' + (/data-n/.test(attrs || '') ? ' data-n' : '') + dis + ' onchange=\"pickSel(this)\">' +\n    '<option value=\"\">— اختار —</option>' + o.map(function (x) { return '<option' + (x === v ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join('') +\n    '<option value=\"__o\">✏️ حاجة مش في القايمة…</option></select></div>';\n}\nfunction pickSel(el) {\n  var v = el.value, p = el.getAttribute('data-p');\n  if (v === '__o') { v = prompt(el.getAttribute('data-lab') || ''); if (v === null) return rerender(); v = v.trim(); }\n  var ps = p.split('.'), o = cur.data; for (var i = 0; i < ps.length - 1; i++) o = o[ps[i]];\n  var k = ps[ps.length - 1];\n  if (el.getAttribute('data-n') !== null && v !== '' && !isNaN(Number(v))) v = Number(v);\n  o[k] = v === '' ? null : v;\n  if (k === 'grade_strength') { var pr = ((S.lists || {}).pairs || []).filter(function (x) { return x[0] === String(v); }); if (pr.length === 1) o.cement_content = Number(pr[0][1]) || pr[0][1]; }\n  if (k === 'truck') { var dl = lastDriver(String(v)); if (dl) o.driver = dl; }\n  touch(); rerender();\n}\n/** السواق: آخر واحد اشتغل على العربية دي (النهارده/امبارح)، ولو مفيش يبقى اللي في شيت القوايم */\nfunction lastDriver(t) {\n  var best = null, bt = 0;\n  (S.disp || []).concat(S.dispToday || []).forEach(function (d) { if (d.truck === t && d.driver && !d.cancelled && (d.ts || 1) >= bt) { best = d.driver; bt = d.ts || 1; } });\n  Object.keys(S.reports || {}).forEach(function (id) { var r = S.reports[id]; ((r.data || {}).rows || []).forEach(function (x) { if (x.truck === t && x.driver && (r.updatedAt || 0) > bt && Date.now() - (r.updatedAt || 0) < 2 * 86400000) { best = x.driver; bt = r.updatedAt; } }); });\n  if (best) return best;\n  var l = ((S.lists || {}).trucks || []).filter(function (x) { return x.t === t; })[0]; return l && l.d;\n}\nfunction rerender() { var y = window.scrollY; if (view === 'head') renderHeader(); else render(); window.scrollTo(0, y); }\nfunction siteList() {\n  var out = [];\n  Object.keys(S.sites || {}).forEach(function (k) { (S.sites[k] || []).forEach(function (x) { if (out.indexOf(x) < 0) out.push(x); }); });\n  return out;\n}\n/** قائمة اختيار العميل والموقع. onPick(نوع, قيمة) */\nfunction clientSelects(client, site, fnName) {\n  var cl = S.clients.slice(); if (client && cl.indexOf(client) < 0) cl.unshift(client);\n  var st = siteList(); if (site && st.indexOf(site) < 0) st.unshift(site);\n  var h = '<div><label>العميل</label><select onchange=\"' + fnName + '(\\'client\\',this.value)\"><option value=\"\">— اختار العميل —</option>' +\n    cl.map(function (c) { return '<option' + (c === client ? ' selected' : '') + '>' + esc(c) + '</option>'; }).join('') + '</select>' +\n    (S.clients.length ? '' : '<div class=\"muted\">القائمة فاضية — المدير يضيف العملاء في شيت «العملاء» ويدوس 🔄</div>') + '</div>';\n  h += '<div style=\"margin-top:8px\"><label>الموقع</label><select onchange=\"' + fnName + '(\\'site\\',this.value)\"' + (st.length ? '' : ' disabled') + '>' +\n    (st.length ? '<option value=\"\">— اختار الموقع —</option>' : '<option value=\"\">مفيش مواقع — المدير يضيفها في شيت «العملاء» عمود المواقع</option>') +\n    st.map(function (x) { return '<option' + (x === site ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join('') + '</select></div>';\n  return h;\n}\nfunction pickHead(k, v) {\n  cur.data.header[k] = v || null;\n  \n  touch(); renderHeader();\n}\nfunction pickSup(k, v) {\n  supForm[k] = v;\n  // العميل اتغير: الخلطة تبقى اللي العميل ده بياخدها، مش اللي فاضلة من العربية اللي قبلها\n  if ((k === 'client' || k === 'site') && view !== 'rep') { var um = usualMix(supForm.client, supForm.site, supForm.id); if (um) supForm.grade = um; }\n  if (k === 'client' && supForm.grade) admAuto(supForm, true);\n  var mm = (S.modeMem || {})[supForm.client + '|' + (supForm.site || '')]; if (mm && (k === 'client' || k === 'site')) { supForm.notech = mm.notech; supForm.method = mm.method; supForm.pump = mm.pump; if (mm.notech) supForm.site_tech = ''; }\n  \n  renderSupForm();\n}\nfunction cancelNew() {\n  if ((cur.data.rows || []).length) { view = 'rep'; return render(); }\n  var id = cur.id; delete S.reports[id]; S.order = S.order.filter(function (x) { return x !== id; }); save(); goHome();\n}\nfunction renderHeader() {\n  var h = cur.data.header;\n  var opts = S.clients.map(function (c) { return '<option value=\"' + esc(c) + '\">'; }).join('');\n  document.getElementById('app').innerHTML = '<div class=\"card\"><h3>بيانات الصبة</h3>' +\n    clientSelects(h.client, h.site, 'pickHead') +\n    '<div class=\"g2\" style=\"margin-top:8px\">' + fld('header.element', 'العنصر المصبوب', h.element) +\n    selF('header.grade_strength', 'الإجهاد', h.grade_strength, L('grades'), 'data-n') + selF('header.cement_content', 'الأسمنت', h.cement_content, L('cements'), 'data-n') +\n    fld('header.qty_required_m3', 'الكمية المطلوبة م³', h.qty_required_m3, 'inputmode=\"decimal\" data-n') + fld('header.date', 'التاريخ', h.date, 'type=\"date\"') +\n    '<div><label>طريقة الصب</label><select data-p=\"header.pour_method\" onchange=\"setP(this)\">' + ['مضخة', 'مزراب'].map(function (x) { return '<option' + (h.pour_method === x ? ' selected' : '') + '>' + x + '</option>'; }).join('') + '</select></div>' +\n    selF('header.pump_id', 'رقم المضخة', h.pump_id, L('pumps')) + selF('header.operator', 'المشغل', h.operator, L('operators')) + fld('header.site_manager', 'مسئول الموقع', h.site_manager) +\n    fld('header.distance_km', 'المسافة كم', h.distance_km, 'inputmode=\"decimal\" data-n') + '</div></div>' +\n    '<div class=\"bar\">' + (!(cur.data.rows || []).length ? '<button class=\"btn l\" style=\"width:32%\" onclick=\"cancelNew()\">✕ إلغاء</button>' : '') + '<button class=\"btn g big\" onclick=\"headNext()\">التالي ← العربيات</button></div>';\n}\n\nfunction liveLocal() {\n  var out = [], rows = cur.data.rows || [];\n  rows.forEach(function (r, i) {\n    if (r.diverted) return;\n    var w = 'عربية ' + (r.truck || (i + 1));\n    if (r.arrival && !r.start) { var m = since(r.arrival); if (m >= 30) out.push([m >= 120 ? 'r' : 'y', '⏳ ' + w + ' مستنية من ' + m + ' دقيقة']); }\n  });\n  var pouring = rows.some(function (r) { return r.start && !r.end && !r.diverted; });\n  var ends = rows.filter(function (r) { return r.end; }).map(function (r) { return r.end; });\n  if (!pouring && ends.length && !cur.final) { var last = ends[ends.length - 1], m2 = since(last); if (m2 >= 60) out.push([m2 >= 120 ? 'r' : 'y', '⏸ الصب واقف من ' + m2 + ' دقيقة' + (m2 >= 120 ? ' — احتمال فاصل صب بارد، بلّغ المهندس' : '')]); }\n  return out;\n}\nfunction renderAlerts() {\n  var el = document.getElementById('alerts'); if (!el || !cur) return;\n  var a = liveLocal();\n  el.innerHTML = a.map(function (x) { return '<div class=\"alert ' + x[0] + '\">' + esc(x[1]) + '</div>'; }).join('');\n}\nfunction timeCell(i, k, lab, emoji) {\n  var r = cur.data.rows[i], v = r[k];\n  if (!v && k === 'exit') return '<div class=\"tm\"><label>' + lab + '</label><input type=\"text\" inputmode=\"numeric\" maxlength=\"5\" placeholder=\"--:--\" data-t autocomplete=\"off\" title=\"اكتب الوقت المطبوع في البون\" onchange=\"setT(' + i + ',\\'exit\\',this.value);renderReport()\"><div class=\"muted\" style=\"font-size:12px\">من البون</div></div>';\n  if (!v) return '<div class=\"tm\"><label>' + lab + '</label><button class=\"now\" onclick=\"stamp(' + i + ',\\'' + k + '\\')\">' + emoji + ' الآن</button>' +\n    '<input type=\"text\" inputmode=\"numeric\" maxlength=\"5\" placeholder=\"--:--\" data-t autocomplete=\"off\" title=\"لو بتسجل متأخر اكتب الوقت الحقيقي\" style=\"margin-top:4px;font-size:14px;padding:5px\" onchange=\"setT(' + i + ',\\'' + k + '\\',this.value);renderReport()\"></div>';\n  return '<div class=\"tm\"><label>' + lab + '</label><input type=\"text\" inputmode=\"numeric\" maxlength=\"5\" placeholder=\"--:--\" data-t autocomplete=\"off\" value=\"' + esc(v) + '\" onchange=\"setT(' + i + ',\\'' + k + '\\',this.value)\"></div>';\n}\n\n/* الوقت 24 ساعة: الفني يكتب 1430 أو 14:30 أو 930 → بيتظبط لوحده */\nfunction fixT(v) {\n  var d = String(v || '').replace(/[٠-٩]/g, function (c) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(c); }).replace(/[^\\d:]/g, '');\n  if (!d) return '';\n  var mm = d.match(/^(\\d{1,2}):(\\d{2})$/), m;\n  d = d.replace(/:/g, '');\n  if (mm) m = mm; else if (d.length <= 2) m = [0, d, '0']; else if (d.length <= 4) m = [0, d.slice(0, d.length - 2), d.slice(-2)]; else return null;\n  var h = +m[1], mi = +m[2]; if (h > 23 || mi > 59) return null;\n  return (h < 10 ? '0' : '') + h + ':' + (mi < 10 ? '0' : '') + mi;\n}\ndocument.addEventListener('input', function (e) {\n  var t = e.target; if (!t.hasAttribute || !t.hasAttribute('data-t')) return;\n  var d = t.value.replace(/[٠-٩]/g, function (c) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(c); }).replace(/[^\\d]/g, '').slice(0, 4);\n  t.value = d.length > 2 ? d.slice(0, 2) + ':' + d.slice(2) : d;\n}, true);\ndocument.addEventListener('change', function (e) {\n  var t = e.target; if (!t.hasAttribute || !t.hasAttribute('data-t')) return;\n  var f = fixT(t.value), dg = String(t.value || '').replace(/[٠-٩]/g, function (c) { return '٠١٢٣٤٥٦٧٨٩'.indexOf(c); }).replace(/[^\\d]/g, '');\n  if (f === null) { toast('⚠️ الوقت غلط — اكتبه 24 ساعة، مثلاً 14:30 أو 09:05'); t.value = ''; return; }\n  // 3 أرقام بس (زي 217 أو 21:7) ممكن تبقى 02:17 أو 21:07 — منخمّنش، نسأل\n  if (dg.length === 3 && +dg.slice(0, 2) <= 23) {\n    var alt = dg.slice(0, 2) + ':0' + dg.slice(2), one = f;\n    f = confirm('الوقت اللي كتبته ناقص رقم:\\n\\nموافق = ' + alt + '\\nإلغاء = ' + one + '\\n\\n(المرة الجاية اكتب 4 أرقام، مثلاً ' + dg.slice(0, 2) + '0' + dg.slice(2) + ')') ? alt : one;\n  }\n  t.value = f;\n}, true);\n/* ترتيب العربيات بوقت الوصول (بيعدّي 12 بالليل صح)؛ الأحداث (نقل مضخة/تسليم/…) بتفضل بعد نفس العربية */\n/* نفس العربية متسجلة مرتين بنفس وقت الخروج تقريباً = غالباً اختار رقم غلط من القايمة */\n/* العربية اتكتبت متأخر؟ (وقت الوصول اتكتب بالإيد بعد الوصول الفعلي بأكتر من 45 دقيقة) */\nfunction lateMin(r) {\n  if (!r || !r.arrAt || !r.arrival) return 0;\n  var a = new Date(r.arrAt), at = a.getHours() * 60 + a.getMinutes(), m = hm2m(r.arrival); if (m == null) return 0;\n  var d = (at - m + 1440) % 1440;\n  return d > 45 ? d : 0;\n}\nfunction lateTag(r) { var l = lateMin(r); if (!l) return ''; var a = new Date(r.arrAt); return '<span class=\"st p\" style=\"background:#fdecea;color:#c0392b\" title=\"اتكتبت متأخر\">⏱ اتكتبت ' + ('0' + a.getHours()).slice(-2) + ':' + ('0' + a.getMinutes()).slice(-2) + ' (بعد ' + (l >= 60 ? Math.floor(l / 60) + ' س ' : '') + (l % 60) + ' د)</span>'; }\nfunction dupWarn(rows, i) {\n  var r = rows[i], m = hm2m(r.exit); if (!r.truck || m == null) return '';\n  var j = -1; rows.forEach(function (x, k) { if (k !== i && j < 0 && tkey(x.truck) === tkey(r.truck) && hm2m(x.exit) != null && Math.abs(hm2m(x.exit) - m) <= 10) j = k; });\n  return j < 0 ? '' : '<div class=\"alert y\" style=\"margin:4px 0\">⚠️ ' + esc(r.truck) + ' متسجلة كمان في عربية ' + (j + 1) + ' بنفس وقت الخروج تقريباً — اتأكد من رقم العربية من البون.</div>';\n}\nfunction dayNum(s) { var p = String(s || '').split('-'); return p.length === 3 ? Date.UTC(+p[0], +p[1] - 1, +p[2]) / 864e5 : 0; }\nfunction yday() { var d = new Date(Date.now() - 864e5); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }\n/* تواريخ العربيات المربوطة بخروج من المحطة (من السيرفر) */\nfunction fillDates(d, dd) {\n  var ch = false;\n  (d.rows || []).forEach(function (x) {\n    if (x.arrDate || !x.dispatch_id || !dd[x.dispatch_id] || !x.arrival) return;\n    var dt = dd[x.dispatch_id];\n    if (hm2m(x.arrival) < hm2m(x.exit || '00:00') - 60) dt = new Date(Date.UTC(+dt.slice(0, 4), +dt.slice(5, 7) - 1, +dt.slice(8, 10)) + 864e5).toISOString().slice(0, 10);\n    x.arrDate = dt; ch = true;\n  });\n  return ch;\n}\nfunction sortRows(d, created) {\n  var rows = d.rows || []; if (rows.length < 2) return false;\n  // بداية اليوم بتاع الصبة = وقت فتحها ناقص ساعتين؛ أي وقت قبله يبقى بعد 12 بالليل\n  var c = created ? new Date(created) : null, ref = c ? c.getHours() * 60 + c.getMinutes() - 120 : null;\n  if (ref == null) rows.forEach(function (r) { var m = hm2m(r.exit) != null ? hm2m(r.exit) : hm2m(r.arrival); if (m != null && (ref == null || m < ref)) ref = m; });\n  if (ref != null && ref < 0) ref += 1440;\n  var cd = c ? dayNum(c.getFullYear() + '-' + (c.getMonth() + 1) + '-' + c.getDate()) : 0;\n  // اليوم لكل عربية: معروف (arrDate) — وإلا من أقرب عربية قبلها/بعدها معروف يومها — وإلا من وقت فتح الصبة\n  var day = rows.map(function (r) { return r.arrDate && hm2m(r.arrival) != null ? dayNum(r.arrDate) : null; });\n  rows.forEach(function (r, i) {\n    var m = hm2m(r.arrival); if (m == null || day[i] != null) return;\n    var j = i - 1, k = i + 1;\n    while (j >= 0 && !(rows[j].arrDate && hm2m(rows[j].arrival) != null)) j--;\n    while (k < rows.length && !(rows[k].arrDate && hm2m(rows[k].arrival) != null)) k++;\n    var hasP = j >= 0, hasN = k < rows.length;\n    if (hasP && (!hasN || i - j <= k - i)) { var pm = hm2m(rows[j].arrival); day[i] = dayNum(rows[j].arrDate) + (m < pm - 360 ? 1 : 0); }\n    else if (hasN) { var nm = hm2m(rows[k].arrival); day[i] = dayNum(rows[k].arrDate) - (m > nm + 360 ? 1 : 0); }\n    else day[i] = cd + (ref != null && m < ref ? 1 : 0);\n  });\n  function key(r, i) { var m = hm2m(r.arrival); return m == null ? Infinity : day[i] * 1440 + m; }\n  var a = rows.map(function (r, i) { return { r: r, i: i, k: key(r, i) }; });\n  a.sort(function (x, y) { return x.k - y.k || x.i - y.i; });\n  if (a.every(function (x, j) { return x.i === j; })) return false;\n  var ni = {}; a.forEach(function (x, j) { ni[x.i] = j; });\n  (d.events || []).forEach(function (e) { if (e.after_row && ni[e.after_row - 1] != null) e.after_row = ni[e.after_row - 1] + 1; });\n  d.rows = a.map(function (x) { return x.r; });\n  return true;\n}\nfunction stamp(i, k) { cur.data.rows[i][k] = nowHM(); if (k === 'arrival') { delete cur.data.rows[i].arrAt; cur.data.rows[i].arrDate = today(); } if (k === 'arrival') sortRows(cur.data, cur.created); touch(); renderReport(); }\n/* «اتحولت»: يختار العميل اللي راحتله + الساعة — بيروح للمشرف يوافق قبل ما الإنتاجية تتغيّر */\nfunction divert(i, el) {\n  var r = cur.data.rows[i];\n  if (!el.checked) { if (!confirm('تشيل علامة «اتحولت»؟ العربية هتتحسب إنها اتصبت هنا.')) { el.checked = true; return; } ['diverted', 'divert_note', 'divert_at', 'divert_to', 'divert_site'].forEach(function (k) { delete r[k]; }); touch(); renderReport(); return; }\n  el.checked = false;\n  var old = document.getElementById('noteEd'); if (old) old.remove();\n  var d = document.createElement('div'); d.id = 'noteEd';\n  d.innerHTML = '<div class=\"neTop\"><b>🔀 عربية ' + esc(r.truck || '') + ' اتحولت</b><div class=\"neBtns\"><button class=\"btn\" id=\"dvOk\">✅ ابعت للمشرف</button><button class=\"btn l\" id=\"dvNo\">إلغاء</button></div></div>' +\n    '<label>اتحولت لأنهي عميل؟</label><input id=\"dvC\" list=\"dvCl\" autocomplete=\"off\"><datalist id=\"dvCl\">' + (S.clients || []).map(function (c) { return '<option value=\"' + esc(c) + '\">'; }).join('') + '</datalist>' +\n    '<label>الموقع</label><input id=\"dvS\" list=\"dvSl\" autocomplete=\"off\"><datalist id=\"dvSl\"></datalist>' +\n    '<div class=\"tm\"><label>اتحولت الساعة كام؟</label><input id=\"dvT\" type=\"text\" inputmode=\"numeric\" maxlength=\"5\" data-t autocomplete=\"off\" value=\"' + nowHM() + '\"></div>' +\n    '<label>ملاحظة (مثلاً: اتصب منها 3 متر هنا والباقي اتحول)</label><textarea id=\"dvN\" rows=\"3\"></textarea>' +\n    '<p class=\"muted\" style=\"font-size:13px\">الطلب هيروح للمشرف يوافق عليه، وبعدها العربية تتحسب على العميل الجديد في الإنتاجية.</p>';\n  document.body.appendChild(d);\n  var cI = d.querySelector('#dvC'), sI = d.querySelector('#dvS');\n  cI.oninput = function () { var ss = (S.sites || {})[cI.value] || []; d.querySelector('#dvSl').innerHTML = ss.map(function (x) { return '<option value=\"' + esc(x) + '\">'; }).join(''); if (ss.length === 1 && !sI.value) sI.value = ss[0]; };\n  d.querySelector('#dvNo').onclick = function () { d.remove(); };\n  d.querySelector('#dvOk').onclick = function () {\n    var c = cI.value.trim(), t = fixT(d.querySelector('#dvT').value), n = d.querySelector('#dvN').value.trim();\n    if (!c) return alert('اختار العميل اللي العربية اتحولتله');\n    if ((S.clients || []).length && S.clients.indexOf(c) < 0 && !confirm('«' + c + '» مش في قايمة العملاء. تكمل كده؟')) return;\n    if (!t) return alert('اكتب الساعة اللي اتحولت فيها');\n    r.diverted = true; r.divert_to = c; r.divert_site = sI.value.trim(); r.divert_at = t; r.divert_note = n;\n    r.note = (r.note ? String(r.note).replace(/ — 🔀.*$/, '') + ' — ' : '') + '🔀 اتحولت ' + t + ' لـ ' + c + (n ? ': ' + n : '');\n    d.remove(); touch(); renderReport(); toast('🔀 اتبعت للمشرف يوافق');\n  };\n  setTimeout(function () { cI.focus(); }, 60);\n}\nfunction setT(i, k, v) {\n  var r = cur.data.rows[i];\n  if (v && ((k === 'exit' && r.arrival) || (k === 'arrival' && r.exit))) {   // مدة الطريق: أكتر من 4 ساعات = غالباً الوقت متكتب غلط\n    var ex0 = hm2m(k === 'exit' ? v : r.exit), ar0 = hm2m(k === 'arrival' ? v : r.arrival), trip = (ar0 - ex0 + 1440) % 1440;\n    if (trip > 240 && !confirm('خروج ' + (k === 'exit' ? v : r.exit) + ' ووصول ' + (k === 'arrival' ? v : r.arrival) + ' = العربية فضلت ' + Math.floor(trip / 60) + ' ساعة و' + (trip % 60) + ' دقيقة في الطريق!\\nغالباً الوقت متكتب غلط. متأكد؟')) { renderReport(); return; }\n  }\n  r[k] = v || null;\n  if (k === 'exit' && v && !r.dispatch_id && r.truck) {   // سطر متكتب بالإيد: لو العربية دي جاية من المحطة بنفس الوقت ناخد كميتها\n    var tk = String(r.truck).toUpperCase().replace(/[\\s\\-_.]/g, ''), x = (cur.incoming || []).filter(function (y) { var df = Math.abs(hm2m(y.exit) - hm2m(v)); return String(y.truck).toUpperCase().replace(/[\\s\\-_.]/g, '') === tk && Math.min(df, 1440 - df) <= 15; })[0];\n    if (x && x.qty_m3 && +x.qty_m3 !== +r.qty_m3) { r.qty_m3 = +x.qty_m3; toast('الكمية اتاخدت من خروج المحطة: ' + x.qty_m3 + ' م³'); setTimeout(renderReport, 50); }\n  }\n  if (k === 'arrival' && v && !cur.mgrSid) { r.arrAt = Date.now(); r.arrDate = hm2m(v) <= hm2m(nowHM()) + 10 ? today() : yday(); }\n  if (k === 'arrival' && sortRows(cur.data, cur.created)) { touch(); renderReport(); return; }\n  touch(); renderAlerts();\n}\nfunction brokenLocal(id) { var b = (cur.data.broken || []).filter(function (y) { return y.dispatch_id === id; })[0]; return b ? b.note : ''; }\nfunction broke(id) {\n  var x = (cur.incoming || []).filter(function (y) { return y.id === id; })[0]; if (!x) return;\n  noteEd('عربية ' + x.truck + ': إيه اللي حصل؟ (عطل / غرزت / مكانها فين)', '', function (note) {\n  note = note.trim() || 'عطلت/غرزت';\n  cur.data.broken = cur.data.broken || [];\n  cur.data.broken.push({ dispatch_id: id, truck: x.truck, note: note, time: nowHM() });\n  cur.data.events.push({ type: 'breakdown', type_ar: 'عربية عطلت/غرزت', from: nowHM(), to: null, after_row: cur.data.rows.length || null,\n    text: 'عربية ' + x.truck + ' (خرجت ' + x.exit + ') ' + note, cause: note });\n  touch(); renderReport();\n  });\n}\n/** العربية الجاية خلطتها غير رتبة الصبة (مثلاً 250 والصبة 300) */\nfunction mixWrong(x) {\n  var h0 = (cur && cur.data && cur.data.header) || {}, m = x.mix || (x.grade && mixBy(String(x.grade)));\n  var h = { grade_strength: h0.grade_strength, cement_content: h0.cement_content };   // آخر جهد بعد نقل المضخة وتغيير الجهد\n  ((cur && cur.data && cur.data.events) || []).forEach(function (e) { if (e.grade_strength) { h.grade_strength = e.grade_strength; h.cement_content = e.cement_content || ''; } });\n  if (!m || !h.grade_strength || !Number(m.g || m.grade)) return '';\n  var g = Number(m.g || m.grade), c = Number(m.c || m.cement);\n  if (g === Number(h.grade_strength) && (!h.cement_content || !c || c === Number(h.cement_content))) return '';\n  return 'خارجة ' + g + '/' + c + ' والصبة ' + h.grade_strength + '/' + (h.cement_content || '؟');\n}\nfunction arrived(id) {\n  if (isOldDay(cur)) return askRoll();\n  var x = (cur.incoming || []).filter(function (y) { return y.id === id; })[0]; if (!x) return;\n  var ag = since(x.exit);\n  if (ag != null && ag > 180 && !confirm('⚠️ العربية ' + (x.truck || '') + ' خرجت من المحطة ' + x.exit + ' (من ' + Math.floor(ag / 60) + ' ساعة و' + (ag % 60) + ' دقيقة).\\nمتأكد إنها وصلت عندك دلوقتي؟\\n\\nلو مش جاية عندك ادوس «إلغاء».')) return;\n  var mw = mixWrong(x);\n  if (x.nameDiff && !confirm('⚠️ العربية دي خارجة من المحطة باسم «' + x.nameDiff + '»\\nوالصبة متسجلة باسم «' + ((cur.data.header || {}).client || '') + '».\\n\\nالبون بيطلع باسم اللي بيحاسب — اتأكد من المشرف مين الصح.\\nتسجّل وصولها هنا؟')) return;\n  if (mw && !confirm('⚠️ ' + mw + '\\n\\nمتصبهاش قبل ما تكلم المحطة وتتأكد.\\nتسجّل وصولها؟')) return;\n  var br = x.broken || brokenLocal(id);\n  cur.data.rows.push({ truck: x.truck, driver: x.driver, qty_m3: Number(x.qty_m3) || x.qty_m3, exit: x.exit, arrival: nowHM(), dispatch_id: x.id, ticket: x.ticket || null, exit_slump: (x.exit_slump === '' || x.exit_slump == null) ? null : x.exit_slump,\n    breakdown: br || null, note: br ? 'كانت عطلانة: ' + br : null });\n  cur.data.rows[cur.data.rows.length - 1].arrDate = today();\n  sortRows(cur.data, cur.created);\n  touch(); renderReport();\n}\nfunction addTruck() {\n  if (isOldDay(cur)) return askRoll();\n  var rows = cur.data.rows, last = rows[rows.length - 1] || {};\n  rows.push({ qty_m3: last.qty_m3 || 9, slump: null, additive_l: null });\n  touch(); renderReport();\n  setTimeout(function () { window.scrollTo(0, document.body.scrollHeight); var t = document.querySelector('[data-p=\"rows.' + (rows.length - 1) + '.truck\"]'); if (t) t.focus(); }, 50);\n}\n/* الإجهاد الحالي: آخر نقل لعنصر قبل العربية دي، وإلا بتاع الصبة */\nfunction gradeAt(i) {\n  var h = cur.data.header, g = { gs: h.grade_strength || '', cc: h.cement_content || '' };\n  cur.data.events.forEach(function (e) { if ((e.type === 'element_move' || e.type === 'pump_move') && +e.after_row <= i + 1 && (e.grade_strength || e.cement_content)) g = { gs: e.grade_strength || '', cc: e.cement_content || '' }; });\n  return g;\n}\nvar moveForm = null;\nfunction moveLine(i) {\n  var g = gradeAt(i);\n  moveForm = { i: i, element: '', qty: '', grade_strength: g.gs, cement_content: g.cc, old: g };\n  view = 'move'; render(); window.scrollTo(0, 0);\n}\nfunction renderMove() {\n  var f = moveForm, r = cur.data.rows[f.i] || {};\n  function inp(k, lab, attrs) { return '<div><label>' + lab + '</label><input value=\"' + esc(f[k]) + '\" oninput=\"moveForm[\\'' + k + '\\']=this.value\" ' + (attrs || '') + '></div>'; }\n  document.getElementById('app').innerHTML = '<div class=\"card\"><h3>↪ الباقي من عربية ' + esc(r.truck || (f.i + 1)) + ' لعنصر تاني</h3>' +\n    '<p class=\"muted\">العربيات اللي بعدها هتتحسب على العنصر الجديد.</p>' +\n    '<div><label>العنصر الجديد</label><input list=\"els\" value=\"' + esc(f.element) + '\" oninput=\"moveForm.element=this.value\"><datalist id=\"els\">' +\n      elementsUsed().map(function (x) { return '<option value=\"' + esc(x) + '\">'; }).join('') + '</datalist></div>' +\n    '<div class=\"g2\" style=\"margin-top:8px\">' + inp('qty', 'كام م³ من العربية دي راحت له', 'inputmode=\"decimal\"') + '<div></div>' +\n      inp('grade_strength', 'الإجهاد', 'inputmode=\"numeric\"') + inp('cement_content', 'الأسمنت', 'inputmode=\"numeric\"') + '</div>' +\n    '<p class=\"muted\">الإجهاد مكتوب زي اللي قبله، غيّره لو العنصر الجديد ليه إجهاد تاني.</p></div>' +\n    '<div class=\"bar\"><button class=\"btn l\" style=\"width:32%\" onclick=\"moveForm=null;view=\\'rep\\';render()\">رجوع</button><button class=\"btn g\" onclick=\"saveMove()\">✅ سجّل</button></div>';\n}\nfunction saveMove() {\n  var f = moveForm, q = Number(String(f.qty).replace(',', '.')) || 0, el = String(f.element || '').trim();\n  if (!el) return toast('اكتب العنصر');\n  var gs = Number(f.grade_strength) || f.grade_strength || null, cc = Number(f.cement_content) || f.cement_content || null;\n  var changed = String(gs || '') !== String(f.old.gs || '') || String(cc || '') !== String(f.old.cc || '');\n  cur.data.events.push({ type: 'element_move', type_ar: 'نقل لعنصر تاني', element: el, qty_m3: q, grade_strength: gs, cement_content: cc,\n    from: nowHM(), to: null, after_row: f.i + 1,\n    text: 'الباقي اتنقل على ' + el + ' (' + q + ' م³)' + (changed ? ' — إجهاد ' + (gs || '؟') + (cc ? '/' + cc : '') : '') });\n  moveForm = null; touch(); view = 'rep'; render();\n}\n/* الباقي لعميل تاني: بيتسجل سطر في الصبة دي، وبيتفتح سايت شيت جديد للعميل التاني فيه العربية بالكمية الباقية */\nvar leftForm = null;\nfunction leftoverLine(i) {\n  var r = cur.data.rows[i];\n  leftForm = { i: i, client: '', site: '', element: '', qty: '', grade_strength: cur.data.header.grade_strength || '', cement_content: cur.data.header.cement_content || '' };\n  view = 'left'; render(); window.scrollTo(0, 0);\n}\nfunction pickLeft(k, v) { leftForm[k] = v;  renderLeft(); }\nfunction renderLeft() {\n  var f = leftForm, r = cur.data.rows[f.i] || {};\n  function inp(k, lab, attrs) { return '<div><label>' + lab + '</label><input value=\"' + esc(f[k]) + '\" oninput=\"leftForm[\\'' + k + '\\']=this.value\" ' + (attrs || '') + '></div>'; }\n  document.getElementById('app').innerHTML = '<div class=\"card\"><h3>↩ الباقي من عربية ' + esc(r.truck || (f.i + 1)) + ' لعميل تاني</h3>' +\n    '<p class=\"muted\">هيتسجل سطر هنا في صبة ' + esc(cur.data.header.client) + '، وهيتفتح سايت شيت جديد للعميل التاني فيه العربية دي.</p>' +\n    clientSelects(f.client, f.site, 'pickLeft') +\n    '<div class=\"g2\" style=\"margin-top:8px\">' + inp('qty', 'الكمية الباقية م³', 'inputmode=\"decimal\"') + inp('element', 'العنصر') +\n    inp('grade_strength', 'الإجهاد', 'inputmode=\"numeric\"') + inp('cement_content', 'الأسمنت', 'inputmode=\"numeric\"') + '</div></div>' +\n    '<div class=\"bar\"><button class=\"btn l\" style=\"width:32%\" onclick=\"leftForm=null;view=\\'rep\\';render()\">رجوع</button><button class=\"btn g\" onclick=\"saveLeft()\">✅ سجّل وافتح شيت جديد</button></div>';\n}\nfunction saveLeft() {\n  var f = leftForm, q = Number(String(f.qty).replace(',', '.')) || 0, r = cur.data.rows[f.i] || {}, src = cur.data.header;\n  if (!f.client) return toast('اختار العميل');\n  if (!q) return toast('اكتب الكمية الباقية');\n  var who = f.client + (f.site ? ' — ' + f.site : '');\n  cur.data.events.push({ type: 'leftover', type_ar: 'الباقي لعميل تاني', element: who, client: f.client, qty_m3: q,\n    from: nowHM(), to: null, after_row: f.i + 1, text: 'الباقي (' + q + ' م³) راح لـ ' + who + (f.element ? ' — ' + f.element : '') });\n  touch();\n  // سايت شيت جديد للعميل التاني\n  var id = uid(), now = Date.now();\n  S.reports[id] = { id: id, created: now, updatedAt: now, data: {\n    header: { date: today(), technician: S.name, pour_method: src.pour_method || 'مضخة', client: f.client, site: f.site || null, element: f.element || null,\n      grade_strength: Number(f.grade_strength) || f.grade_strength || null, cement_content: Number(f.cement_content) || f.cement_content || null },\n    rows: [{ truck: r.truck || null, driver: r.driver || null, qty_m3: q, exit: r.end || nowHM(), slump: null, additive_l: null,\n      note: 'باقي من صبة ' + (src.client || '') + (src.site ? ' — ' + src.site : '') }],\n    events: [], footer: {} } };\n  S.order.push(id); save();\n  var go = confirm('✅ اتسجل.\\nتفتح السايت شيت الجديد بتاع ' + f.client + ' دلوقتي؟\\n(لو لأ، هتلاقيه في الرئيسية)');\n  leftForm = null;\n  if (go) { cur = S.reports[id]; view = 'rep'; } else view = 'rep';\n  render(); window.scrollTo(0, 0); syncAll(false);\n}\nfunction elementsUsed() {\n  var d = cur.data, set = {};\n  if (d.header.element) set[d.header.element] = 1;\n  d.events.forEach(function (e) { if (e.element) set[e.element] = 1; });\n  return Object.keys(set);\n}\nfunction delTruck(i) { if (confirm('تمسح العربية دي؟')) { cur.data.rows.splice(i, 1); cur.data.events.forEach(function (e) { if (e.after_row > i) e.after_row--; }); touch(); renderReport(); } }\nfunction addEvent(type) {\n  var names = { pump_move: 'نقل المضخة', stop: 'وقفة', other: 'ملاحظة' };\n  var t0 = nowHM();\n  noteEd(type === 'other' ? 'اكتب الملاحظة' : 'السبب؟ (اختياري)', '', function (txt) {\n  txt = txt.trim();\n  if (type === 'other' && !txt) return;\n  cur.data.events.push({ type: type, type_ar: names[type], from: type === 'other' ? null : t0, to: null, after_row: cur.data.rows.length || null, text: txt || '', cause: txt || '' });\n  touch(); renderReport();\n  });\n}\nfunction endEvent(j) { cur.data.events[j].to = nowHM(); touch(); renderReport(); }\nfunction delEvent(j) { if (confirm('تمسح الحدث؟')) { cur.data.events.splice(j, 1); touch(); renderReport(); } }\n\nfunction renderReport() {\n  if (cur.handedTo && sameName(cur.handedTo, S.name)) { delete cur.handedTo; save(); }\n  var d = cur.data, h = d.header, ro = cur.final || !!cur.handedTo;\n  var html = '<div class=\"card\" onclick=\"' + (ro ? '' : 'view=\\'head\\';render()') + '\" style=\"cursor:pointer\"><h3><span>' + esc(h.client) + (h.site ? ' — ' + esc(h.site) : '') + '</span>' + (ro ? '' : '<span class=\"btn l mini\" style=\"white-space:nowrap\">✏️ تعديل البيانات</span>') + '</h3>' +\n    '<div class=\"muted\">' + esc(h.element || '') + ' · ' + esc(h.grade_strength || '') + (h.cement_content ? '/' + esc(h.cement_content) : '') + ' · ' + esc(h.date) + ' · ' + esc(h.pour_method || '') + ' ' + esc(h.pump_id || '') + '</div></div>';\n  html += '<datalist id=\"els\">' + elementsUsed().map(function (x) { return '<option value=\"' + esc(x) + '\">'; }).join('') + '</datalist>';\n  html += '<div id=\"alerts\"></div>';\n  var added = {}; d.rows.forEach(function (r) { if (r.dispatch_id) added[r.dispatch_id] = 1; });\n  var inc = (cur.incoming || []).filter(function (x) { return !added[x.id] && !typedAlready(d.rows, x); });\n  var incHtml = '';\n  if (!ro && !inc.length) incHtml += '<div class=\"muted\" style=\"margin:6px 12px\">🚚 مفيش عربيات متسجلة خارجة لـ «' + esc(h.client) + '» من المحطة لسه. <a href=\"#\" onclick=\"cur.lastPing=0;syncAll(true);toast(\\'⏳ بيدوّر…\\');return false\">🔄 دوّر تاني</a></div>';\n  if (inc.length && !ro) incHtml += '<div class=\"card\" style=\"border-right:5px solid var(--b)\"><h3>🚚 جاية من المحطة</h3>' + inc.map(function (x) {\n    var br = x.broken || brokenLocal(x.id);\n    return '<div class=\"row\" style=\"justify-content:space-between;padding:6px 0;border-bottom:1px solid #eee\"><div><b>' + esc(x.truck) + '</b> · ' + esc(x.qty_m3 || '') + ' م³' +\n      (br ? ' <span class=\"badge\">🛠 عطلانة</span>' : '') + (x.otherSite ? ' <span class=\"badge y\">لموقع: ' + esc(x.otherSite) + '</span>' : '') + (mixWrong(x) ? '<br><span class=\"badge\" style=\"background:#c0392b;color:#fff\">⚠️ ' + esc(mixWrong(x)) + '</span>' : '') + (x.nameDiff ? '<br><span class=\"badge\" style=\"background:#e67e22;color:#fff\">⚠️ خارجة باسم: ' + esc(x.nameDiff) + '</span>' : '') + '<br><span class=\"muted\">خرجت ' + esc(x.exit) + ' (' + since(x.exit) + ' د)' + ' · ' + esc(x.driver || '') + (br ? ' · ' + esc(br) : '') + '</span></div>' +\n      '<div style=\"display:flex;gap:4px\">' + (br ? '' : '<button class=\"btn l mini\" onclick=\"broke(\\'' + x.id + '\\')\">🛠</button>') +\n      '<button class=\"btn g mini\" onclick=\"arrived(\\'' + x.id + '\\')\">📍 وصلت</button></div></div>';\n  }).join('') + '</div>';\n  var srv = (liveMsgs[cur.id] || []); if (srv.length && !ro) html += '<div class=\"alert y\">📡 من السيرفر:<br>' + srv.map(esc).join('<br>') + '</div>';\n  if (cur.mgrSid) html += '<div class=\"alert y\">👔 <b>وضع المدير</b> — صبة #' + cur.mgrSid + ' بتاعة ' + esc(cur.mgrOwner || '') + (cur.mgrStatus === 'مأكد' ? ' (خلصت)' : ' (شغالة)') + '. ده نفس اللي الفني شايفه. أي تعديل مش بيتحفظ غير لما تدوس «💾 حفظ التعديل».' + (cur.mgrStatus !== 'مأكد' ? '<br>⚠️ الفني لسه شغال عليها — لو عدّل من موبايله بعدك، تعديله هو اللي هيفضل.' : '') + '</div>';\n  if (isOldDay(cur)) html += '<div class=\"alert r\">📅 الصبة دي بتاريخ ' + esc(cur.data.header.date) + '. الصبات بتتقفل كل يوم من 12 بالليل لـ 12 بالليل.<br><button class=\"btn g\" style=\"width:100%;margin-top:6px\" onclick=\"askRoll()\">✍️ اقفلها وافتح صبة النهارده لنفس الموقع</button></div>';\n  if (cur.handedTo) html += '<div class=\"alert y\">🔁 الصبة دي اتسلمت لـ <b>' + esc(cur.handedTo) + '</b> وهو اللي بيكمّلها.<br><button class=\"btn l mini\" style=\"margin-top:6px\" onclick=\"takeOver(\\'' + cur.id + '\\',\\'' + esc(cur.handedTo).replace(/'/g, '') + '\\')\">↩ أنا اللي هكمّل — استلمها تاني</button></div>';\n  else if (ro) html += '<div class=\"alert y\">' + (cur.closedSynced ? '✅ الصبة خلصت واتبعتت للمحطة.' : '⏳ الصبة خلصت وهتتبعت أول ما النت يرجع.') + '</div>';\n  var total = 0;\n  d.rows.forEach(function (r, i) {\n    if (!r.diverted && r.end) total += Number(r.qty_m3) || 0;\n    if (i === d.rows.length - 1) total -= splitPour(d).out;\n    var dis = ro ? ' disabled' : '';\n    var st = r.diverted ? '<span class=\"badge y\">اتحولت</span>' : r.end ? '<span class=\"badge g\">✓ خلصت</span>' : r.start ? '<span class=\"badge g\">▶ بتصب</span>' : r.arrival ? '<span class=\"badge\">⏳ ' + since(r.arrival) + ' د</span>' : '';\n    // أحداث بعد العربية اللي قبلها\n    var dupW = dupWarn(d.rows, i) + (lateMin(r) ? '<div style=\"margin:2px 0\">' + lateTag(r) + '</div>' : '');\n    if (r.end && !r.diverted && !expandedRows.has(r) && !dupW) {\n      html += '<div' + (i === d.rows.length - 1 ? ' id=\"lastRow\"' : '') + ' class=\"card done\" style=\"padding:8px 12px;display:flex;justify-content:space-between;align-items:center;gap:6px\"><div><b>✓ ' + (i + 1) + ' · ' + esc(r.truck || '؟') + '</b> · ' + esc(r.qty_m3 || '') + ' م³ · <span class=\"muted\">' +\n        esc(r.exit || '--') + ' ← ' + esc(r.arrival || '--') + ' ← ' + esc(r.start || '--') + ' ← ' + esc(r.end) + (r.slump != null ? ' · هبوط ' + esc(r.slump) : '') + '</span></div>' +\n        '<button class=\"btn l mini\" onclick=\"expandedRows.add(cur.data.rows[' + i + ']);renderReport()\">' + (ro ? '👁' : '✏️') + '</button></div>';\n      d.events.forEach(function (e, j) { if (+e.after_row === i + 1) html += evCard(e, j, ro); });\n      return;\n    }\n    html += '<div class=\"card' + (r.end ? ' done' : '') + '\"' + (i === d.rows.length - 1 ? ' id=\"lastRow\"' : '') + '><h3><span>🚛 عربية ' + (i + 1) + ' ' + st + '</span>' + (ro ? '' : '<button class=\"mini del\" onclick=\"delTruck(' + i + ')\">حذف</button>') + '</h3>' + dupW +\n      '<div class=\"g3\">' + selF('rows.' + i + '.truck', 'رقم العربية', r.truck, L('trucks'), dis) + selF('rows.' + i + '.driver', 'السائق', r.driver, L('drivers'), dis) + fld('rows.' + i + '.qty_m3', 'الكمية م³', r.qty_m3, 'inputmode=\"decimal\" data-n' + dis) + '</div>' +\n      '<div class=\"g4\" style=\"margin-top:8px\">' + timeCell(i, 'exit', 'خروج (من البون)', '🚚') + timeCell(i, 'arrival', 'وصول', '📍') + timeCell(i, 'start', 'بداية الصب', '▶️') + timeCell(i, 'end', 'نهاية الصب', '⏹') + '</div>' +\n      '<div class=\"g4\" style=\"margin-top:8px\">' + fld('rows.' + i + '.slump', 'الهبوط', r.slump, 'inputmode=\"decimal\" data-n' + dis) + fld('rows.' + i + '.temp', 'الحرارة', r.temp, 'inputmode=\"decimal\"' + dis) +\n      fld('rows.' + i + '.additive_l', 'إضافة (لتر)', r.additive_l, 'inputmode=\"decimal\" data-n' + dis) + fld('rows.' + i + '.note', 'ملاحظة', r.note, dis) + '</div>' +\n      (ro ? '' : '<div class=\"g2\" style=\"margin-top:8px\"><button class=\"btn l mini\" style=\"width:100%\" onclick=\"moveLine(' + i + ')\">↪ الباقي لعنصر تاني</button>' +\n        '<button class=\"btn l mini\" style=\"width:100%\" onclick=\"leftoverLine(' + i + ')\">↩ الباقي لعميل تاني</button></div>') +\n      '<label class=\"chk\"><input type=\"checkbox\" data-p=\"rows.' + i + '.diverted\" onchange=\"divert(' + i + ',this)\"' + (r.diverted ? ' checked' : '') + dis + '> العربية دي اتحولت / متصبتش</label></div>';\n    d.events.forEach(function (e, j) { if (+e.after_row === i + 1) html += evCard(e, j, ro); });\n  });\n  d.events.forEach(function (e, j) { if (!e.after_row) html += evCard(e, j, ro); });\n  html += incHtml;   // الجاية من المحطة تحت، جنب آخر عربية وزرار «عربية جديدة»\n  if (!ro) {\n    html += '<div style=\"padding:0 10px\"><button class=\"btn big\" onclick=\"addTruck()\">➕ عربية جديدة وصلت</button></div>';\n    html += '<div class=\"g3\" style=\"padding:10px\"><button class=\"btn l\" onclick=\"newPump()\">🔧 نقل مضخة</button><button class=\"btn l\" onclick=\"addEvent(\\'stop\\')\">⏸ وقفة / مشكلة</button><button class=\"btn l\" onclick=\"addEvent(\\'other\\')\">📝 ملاحظة</button></div>';\n  }\n  var f = d.footer, dis2 = ro ? ' disabled' : '';\n  html += '<div class=\"card\"><h3>آخر الشيت</h3><div class=\"g2\"><div><label>استخدام الهزاز</label><select data-p=\"footer.vibrator\" onchange=\"setP(this)\"' + dis2 + '>' +\n    [['', '—'], ['done', 'تم'], ['not_done', 'لم يتم'], ['poor', 'ليس بصورة جيدة'], ['other', 'أخرى']].map(function (o) { return '<option value=\"' + o[0] + '\"' + ((f.vibrator || '') === o[0] ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') + '</select></div>' +\n    fld('footer.returned_concrete', 'خرسانة راجعة', f.returned_concrete, dis2) + fld('footer.waste_estimate', 'الهالك التقديري', f.waste_estimate, dis2) + '</div>' +\n    '<div style=\"margin-top:8px\"><label>أي مشاكل حدثت بالموقع أثناء الصب</label><textarea rows=\"2\" data-p=\"footer.problems_text\" oninput=\"setP(this)\"' + dis2 + '>' + esc(f.problems_text) + '</textarea></div>' +\n    '<p class=\"muted\">إجمالي اللي اتصب: <b>' + total + ' م³</b>' + (h.qty_required_m3 ? ' من ' + esc(h.qty_required_m3) : '') + ' · ' + d.rows.length + ' عربية</p>' + byElement() + '</div>';\n  if (cur.mgrSid) html += '<div class=\"bar\"><button class=\"btn l\" style=\"width:35%\" onclick=\"var s=cur.mgrSid;delete S.reports[cur.id];cur=null;viewPour(s)\">✕ رجوع من غير حفظ</button><button class=\"btn g\" onclick=\"mgrSavePour()\">💾 حفظ التعديل</button></div>';\n  else html += '<div class=\"bar\"><button class=\"btn l\" style=\"width:35%\" onclick=\"goHome()\">🏠 الرئيسية</button>' +\n    (ro ? '' : '<button class=\"btn l\" style=\"width:30%\" onclick=\"handOver()\">🔁 تسليم</button><button class=\"btn g\" onclick=\"openSig()\">✍️ إنهاء الصبة</button>') + '</div>';\n  document.getElementById('app').innerHTML = html;\n  renderAlerts();\n}\n/** توزيع كل عربية على العناصر.\n *  «نقل لعنصر تاني» بعد عربية i بكمية q: آخر q م³ من العربية دي راحت للعنصر الجديد، والعربيات اللي بعدها بتصب فيه.\n *  «الباقي لعميل تاني»: آخر q م³ من العربية راحت برة الصبة (مش بتتحسب على أي عنصر). */\nfunction splitPour(d) {\n  var h = d.header || {}, rows = d.rows || [], ev = d.events || [], curEl = h.element || '؟', per = [], tot = {}, out = 0;\n  rows.forEach(function (r, i) {\n    var parts = [], q = Number(r.qty_m3) || 0, mine = ev.filter(function (e) { return +e.after_row === i + 1 && (e.type === 'element_move' || e.type === 'leftover'); });\n    if (r.diverted) { per.push({ parts: [], out: 0 }); return; }\n    var leftover = 0, moved = [];\n    mine.forEach(function (e) { var m = Math.min(Number(e.qty_m3) || 0, q); if (e.type === 'leftover') leftover += m; else moved.push({ el: e.element, q: m }); });\n    var rest = q - leftover - moved.reduce(function (s, x) { return s + x.q; }, 0);\n    if (rest < 0) rest = 0;\n    parts.push({ el: curEl, q: rest });\n    moved.forEach(function (x) { parts.push({ el: x.el, q: x.q }); });\n    mine.forEach(function (e) { if (e.type === 'element_move' && e.element) curEl = e.element; });\n    ev.forEach(function (e) { if (e.type === 'pump_move' && e.element && +e.after_row === i + 1) curEl = e.element; });\n    if (r.end) { parts.forEach(function (p) { if (p.q) tot[p.el] = (tot[p.el] || 0) + p.q; }); out += leftover; }\n    per.push({ parts: parts, out: leftover });\n  });\n  return { per: per, totals: tot, out: out };\n}\nfunction byElement() {\n  var sp = splitPour(cur.data), k = Object.keys(sp.totals);\n  if (k.length < 2 && !sp.out) return '';\n  return '<p class=\"muted\">' + k.map(function (x) { return esc(x) + ': <b>' + sp.totals[x] + ' م³</b>'; }).join(' · ') +\n    (sp.out ? ' · راح لعميل تاني: <b>' + sp.out + ' م³</b>' : '') + '</p>';\n}\n/* الحدث يتقفل سطر ملخص لما بياناته تكمل (زي العربيات) — ✏️ يفتحه */\nvar expandedEvs = new WeakSet();\nfunction evTimed(e) { return !(e.type === 'other' || e.type === 'element_move' || e.type === 'leftover' || e.type === 'breakdown' || e.type === 'handover'); }\nfunction evDone(e) { return evTimed(e) ? !!(e.from && e.to) : true; }\nfunction evSummary(e) {\n  var p = [];\n  if (evTimed(e)) p.push(esc(e.from || '--') + ' ← ' + esc(e.to || '--'));\n  if (e.element) p.push(esc(e.element));\n  if (e.client) p.push('لـ ' + esc(e.client));\n  if (e.qty_m3) p.push(esc(e.qty_m3) + ' م³');\n  if ((e.type === 'pump_move' || e.type === 'element_move') && (e.grade_strength || e.cement_content)) p.push('جهد ' + esc(e.grade_strength || '-') + ' / ' + esc(e.cement_content || '-'));\n  if (e.pump_id) p.push('مضخة ' + esc(e.pump_id));\n  if (e.text && !(e.element && String(e.text).indexOf(e.element) >= 0 && /اتنقل|النقل/.test(e.text))) p.push(esc(e.text));   // النص الأوتوماتيك مكرر\n  return p.join(' · ');\n}\nfunction evCard(e, j, ro) {\n  var dis = ro ? ' disabled' : '';\n  if (evDone(e) && !expandedEvs.has(e)) return '<div class=\"card ev\" style=\"padding:8px 12px;display:flex;justify-content:space-between;align-items:center;gap:6px\"><div><b>★ ' + esc(e.type_ar) + '</b> <span class=\"muted\">' + evSummary(e) + '</span></div>' +\n    '<button class=\"btn l mini\" onclick=\"expandedEvs.add(cur.data.events[' + j + ']);renderReport()\">' + (ro ? '👁' : '✏️') + '</button></div>';\n  return '<div class=\"card ev\"><h3><span>★ ' + esc(e.type_ar) + '</span><span>' + (evDone(e) ? '<button class=\"mini\" style=\"margin-left:6px\" onclick=\"expandedEvs.delete(cur.data.events[' + j + ']);renderReport()\">✓ تم</button>' : '') + (ro ? '' : '<button class=\"mini del\" onclick=\"delEvent(' + j + ')\">حذف</button>') + '</span></h3>' +\n    (e.type === 'other' || e.type === 'element_move' || e.type === 'leftover' || e.type === 'breakdown' || e.type === 'handover' ? '' : '<div class=\"g2\">' + '<div class=\"tm\"><label>من</label><input type=\"text\" inputmode=\"numeric\" maxlength=\"5\" placeholder=\"--:--\" data-t autocomplete=\"off\" value=\"' + esc(e.from) + '\" onchange=\"cur.data.events[' + j + '].from=this.value;touch()\"' + dis + '></div>' +\n      (e.to ? '<div class=\"tm\"><label>إلى</label><input type=\"text\" inputmode=\"numeric\" maxlength=\"5\" placeholder=\"--:--\" data-t autocomplete=\"off\" value=\"' + esc(e.to) + '\" onchange=\"cur.data.events[' + j + '].to=this.value;touch()\"' + dis + '></div>' :\n        '<div class=\"tm\"><label>إلى</label>' + (ro ? '' : '<button class=\"now\" onclick=\"endEvent(' + j + ')\">✅ خلص الآن</button>') + '</div>') + '</div>') +\n    '<div style=\"margin-top:6px\"><input value=\"' + esc(e.text) + '\" placeholder=\"السبب / التفاصيل\" oninput=\"cur.data.events[' + j + '].text=this.value;cur.data.events[' + j + '].cause=this.value;touch()\"' + dis + '></div>' +\n    (e.type === 'pump_move' && !e.client ? pumpElement(e, j, dis) : '') + '</div>';\n}\n/* نقل المضخة لعنصر تاني: العربيات اللي بعد النقل بتتحسب على العنصر الجديد */\nfunction pumpElement(e, j, dis) {\n  if (e.element === undefined && !e._askEl) {\n    return dis ? '' : '<button class=\"btn l mini\" style=\"width:100%;margin-top:6px\" onclick=\"cur.data.events[' + j + ']._askEl=1;renderReport()\">↪ النقل ده لعنصر تاني؟</button>';\n  }\n  if (e.grade_strength === undefined && e.cement_content === undefined) { var g = gradeAt(Math.max(0, (+e.after_row || 1) - 1)); e.grade_strength = g.gs; e.cement_content = g.cc; }\n  return '<div style=\"margin-top:6px;border-top:1px dashed #ccc;padding-top:6px\"><label>العنصر بعد النقل (العربيات الجاية هتتحسب عليه)</label>' +\n    '<input list=\"els\" value=\"' + esc(e.element || '') + '\" placeholder=\"مثلاً: سقف الدور التاني\" oninput=\"cur.data.events[' + j + '].element=this.value.trim()||null;touch()\"' + dis + '>' +\n    '<div class=\"g2\" style=\"margin-top:6px\"><div><label>الإجهاد</label><input inputmode=\"numeric\" value=\"' + esc(e.grade_strength) + '\" oninput=\"cur.data.events[' + j + '].grade_strength=Number(this.value)||this.value||null;touch()\"' + dis + '></div>' +\n    '<div><label>الأسمنت</label><input inputmode=\"numeric\" value=\"' + esc(e.cement_content) + '\" oninput=\"cur.data.events[' + j + '].cement_content=Number(this.value)||this.value||null;touch()\"' + dis + '></div></div></div>';\n}\n\n/* نقل المضخة: لعنصر تاني / نفس العنصر بجهد مختلف (نفس العميل) — أو لعميل تاني (شيت جديد) */\nvar pumpForm = null;\nfunction newPump() {\n  if (isOldDay(cur)) return askRoll();\n  var g = gradeAt(Math.max(0, cur.data.rows.length - 1)), h = cur.data.header;\n  pumpForm = { kind: 'same', cause: '', element: '', gs: g.gs, cc: g.cc, old: g, client: '', site: '', cElement: '', cgs: h.grade_strength || '', ccc: h.cement_content || '', pump: curPump(cur.data), oldPump: curPump(cur.data) };\n  view = 'pump'; render(); window.scrollTo(0, 0);\n}\nfunction pumpSel(k, lab, v, opts) {\n  v = v == null ? '' : String(v); var o = opts.slice(); if (v && o.indexOf(v) < 0) o.unshift(v);\n  return '<div><label>' + lab + '</label><select onchange=\"pumpForm.' + k + '=this.value;' + (k === 'gs' || k === 'cgs' ? 'pumpPair(\\'' + k + '\\');' : '') + 'renderPump()\"><option value=\"\">—</option>' +\n    o.map(function (x) { return '<option' + (x === v ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join('') + '</select></div>';\n}\nfunction pumpPair(k) { var v = pumpForm[k], pr = ((S.lists || {}).pairs || []).filter(function (x) { return x[0] === String(v); }); if (pr.length === 1) pumpForm[k === 'gs' ? 'cc' : 'ccc'] = pr[0][1]; }\nfunction pickPumpC(k, v) { pumpForm[k] = v; renderPump(); }\n/** المضخة الشغالة دلوقتي في الصبة: رقم المضخة في الشيت، وبعدها آخر «تغيير المضخة» */\nfunction curPump(d) { var p = ((d && d.header) || {}).pump_id || ''; ((d && d.events) || []).forEach(function (e) { if (e.pump_id) p = e.pump_id; }); return String(p || ''); }\nfunction renderPump() {\n  var f = pumpForm;\n  function inp(k, lab, attrs) { return '<div><label>' + lab + '</label><input value=\"' + esc(f[k]) + '\" oninput=\"pumpForm[\\'' + k + '\\']=this.value\" ' + (attrs || '') + '></div>'; }\n  var tab = function (k, t) { return '<button class=\"btn ' + (f.kind === k ? 'g' : 'l') + '\" onclick=\"pumpForm.kind=\\'' + k + '\\';renderPump()\">' + t + '</button>'; };\n  var html = '<div class=\"card\"><h3>🔧 نقل المضخة</h3><p class=\"muted\">المضخة اتنقلت فين؟</p><div class=\"g2\">' + tab('same', 'نفس العميل') + tab('client', 'عميل تاني') + '</div>' +\n    '<div style=\"margin-top:8px\">' + inp('cause', 'السبب / التفاصيل (اختياري)') + '</div>';\n  if (f.kind === 'same') {\n    var changed = String(f.gs || '') !== String(f.old.gs || '') || String(f.cc || '') !== String(f.old.cc || '');\n    html += '<datalist id=\"els\">' + elementsUsed().map(function (x) { return '<option value=\"' + esc(x) + '\">'; }).join('') + '</datalist>' +\n      '<div style=\"margin-top:8px\"><label>العنصر بعد النقل (فاضي = نفس العنصر)</label><input list=\"els\" value=\"' + esc(f.element) + '\" oninput=\"pumpForm.element=this.value\" placeholder=\"مثلاً: أعمدة الدور التاني\"></div>' +\n      '<div class=\"g2\" style=\"margin-top:8px\">' + pumpSel('gs', 'الإجهاد', f.gs, L('grades')) + pumpSel('cc', 'الأسمنت', f.cc, L('cements')) + '</div>' +\n      '<div class=\"g2\" style=\"margin-top:8px\">' + pumpSel('pump', 'رقم المضخة (لو اتغيرت)', f.pump, L('pumps')) + '<div></div></div>' +\n      (String(f.pump || '') !== String(f.oldPump || '') ? '<div class=\"alert y\" style=\"margin-top:8px\">🔧 هيتسجل إن المضخة اتغيرت من ' + esc(f.oldPump || '؟') + ' لـ ' + esc(f.pump || '؟') + ' — العربيات الجاية هتتحسب على المضخة الجديدة.</div>' : '') +\n      (changed ? '<div class=\"alert y\" style=\"margin-top:8px\">⚠️ هيتسجل إن الجهد اتغير من ' + esc(f.old.gs || '؟') + '/' + esc(f.old.cc || '؟') + ' لـ ' + esc(f.gs || '؟') + '/' + esc(f.cc || '؟') + ' — العربيات الجاية هتتحسب على الجهد الجديد.</div>' : '');\n  } else {\n    html += '<p class=\"muted\" style=\"margin-top:8px\">الصبة دي هتخلص هنا، وهيتفتح سايت شيت جديد للعميل التاني بنفس المضخة والمشغل.</p>' + clientSelects(f.client, f.site, 'pickPumpC') +\n      '<div class=\"g2\" style=\"margin-top:8px\">' + inp('cElement', 'العنصر') + '<div></div>' + pumpSel('cgs', 'الإجهاد', f.cgs, L('grades')) + pumpSel('ccc', 'الأسمنت', f.ccc, L('cements')) + '</div>';\n  }\n  html += '</div><div class=\"bar\"><button class=\"btn l\" style=\"width:32%\" onclick=\"pumpForm=null;view=\\'rep\\';render()\">رجوع</button><button class=\"btn g\" onclick=\"savePump()\">✅ سجّل النقل</button></div>';\n  document.getElementById('app').innerHTML = html;\n}\nfunction savePump() {\n  var f = pumpForm, d = cur.data, h = d.header, t = nowHM(), num = function (v) { return Number(v) || v || null; };\n  if (f.kind === 'same') {\n    var el = String(f.element || '').trim(), changed = String(f.gs || '') !== String(f.old.gs || '') || String(f.cc || '') !== String(f.old.cc || '');\n    var pch = String(f.pump || '') !== String(f.oldPump || '') && f.pump;\n    var txt = [f.cause, el ? 'النقل لـ ' + el : '', changed ? 'تم تغيير الجهد من ' + (f.old.gs || '؟') + '/' + (f.old.cc || '؟') + ' لـ ' + (f.gs || '؟') + '/' + (f.cc || '؟') : '', pch ? 'تغيير المضخة من ' + (f.oldPump || '؟') + ' لـ ' + f.pump : ''].filter(Boolean).join(' — ');\n    var ev = { type: 'pump_move', type_ar: pch && !el && !changed ? 'تغيير المضخة' : 'نقل المضخة', from: t, to: null, after_row: d.rows.length || null, text: txt, cause: f.cause || '', _askEl: 1 };\n    ev.element = el || null; if (pch) ev.pump_id = f.pump;\n    ev.grade_strength = num(f.gs); ev.cement_content = num(f.cc);\n    d.events.push(ev);\n    pumpForm = null; touch(); view = 'rep'; render(); return;\n  }\n  if (!f.client) return toast('اختار العميل');\n  // «عميل تاني» وهو نفس العميل ونفس الموقع: ده نقل داخل نفس الصبة (عنصر/جهد جديد)، مش شيت جديد\n  if (sameName(f.client, h.client) && (!f.site || !h.site || sameName(f.site, h.site))) {\n    f.kind = 'same'; f.element = f.cElement || f.element; if (f.cgs) f.gs = f.cgs; if (f.ccc) f.cc = f.ccc;\n    alert('ده نفس العميل ونفس الموقع (' + h.client + (h.site ? ' — ' + h.site : '') + ').\\nالنقل هيتسجل في نفس السايت شيت، ويتكتب العنصر الجديد وتغيير الجهد لو اتغير.\\n\\nراجع البيانات ودوس «سجّل النقل».');\n    return renderPump();\n  }\n  var who = f.client + (f.site ? ' — ' + f.site : '');\n  d.events.push({ type: 'pump_move', type_ar: 'نقل المضخة لعميل تاني', from: t, to: null, after_row: d.rows.length || null, client: f.client,\n    text: (f.cause ? f.cause + ' — ' : '') + 'المضخة اتنقلت لـ ' + who + (f.cElement ? ' (' + f.cElement + ')' : '') + ' — الصبة دي خلصت هنا', cause: f.cause || '' });\n  touch();\n  var id = uid(), now = Date.now();\n  S.reports[id] = { id: id, created: now, updatedAt: now, data: {\n    header: { date: today(), technician: S.name, pour_method: h.pour_method || 'مضخة', pump_id: curPump(cur.data) || h.pump_id || null, operator: h.operator || null,\n      client: f.client, site: f.site || null, element: f.cElement || null, grade_strength: num(f.cgs), cement_content: num(f.ccc) },\n    rows: [], events: [{ type: 'other', type_ar: 'ملاحظة', from: null, to: null, after_row: null, text: 'المضخة جاية من صبة ' + (h.client || '') + (h.site ? ' — ' + h.site : '') + ' الساعة ' + t }], footer: {} } };\n  S.order.push(id); save(); pumpForm = null;\n  if (confirm('✅ اتسجل النقل واتفتح سايت شيت جديد لـ ' + f.client + '.\\n\\nتنهي الصبة الحالية (' + (h.client || '') + ') وتمضي دلوقتي؟\\n(لو لأ، تقدر تنهيها بعدين من الرئيسية)')) { view = 'rep'; render(); openSig(); }\n  else { cur = S.reports[id]; view = 'rep'; render(); window.scrollTo(0, 0); }\n  syncAll(false);\n}\n\n// ===================== تسليم واستلام الصبة بين الفنيين =====================\nfunction handOver() {\n  if (!navigator.onLine) return alert('محتاج نت علشان تسلّم: الفني التاني لازم يلاقي آخر حاجة سجلتها. شغّل النت وجرب تاني.');\n  cur.updatedAt = Date.now(); save(); syncAll(true);\n  alert('✅ اتبعت. خلي الفني اللي هيستلم يفتح التطبيق ويدوس «🔁 استلام صبة شغالة» ويختار الصبة دي.\\nأول ما يستلمها، هتتقفل عندك.');\n}\nfunction showOpen() {\n  if (!navigator.onLine) return toast('محتاج نت علشان تستلم صبة');\n  toast('⏳ بيجيب الصبات الشغالة…');\n  api({ action: 'open', code: S.code }).then(function (r) {\n    if (!r.ok) return toast('❌ ' + (r.error || ''));\n    var list = r.open || []; openList = list;\n    var h = '<div class=\"card\"><h3>🔁 الصبات الشغالة دلوقتي</h3>' + (list.length ? '' : '<p class=\"muted\">مفيش صبات شغالة على السيرفر.<br>الصبة بتوصل للسيرفر بعد ما الفني يضيف أول عربية، وموبايله يكون عليه نت.</p>') + '</div><div class=\"card list\" style=\"padding:0\">' +\n      list.map(function (o) {\n        if (sameName(o.owner, S.name)) return '<div class=\"it\" onclick=\"restoreMine();toast(\\'⏳ …\\');setTimeout(goHome,2500)\"><div><b>' + esc(o.client) + '</b> · ' + esc(o.element) +\n          '<br><span class=\"muted\">صبتك أنت · ' + o.trucks + ' عربية</span></div><span class=\"st f\">رجّعها ←</span></div>';\n        return '<div class=\"it\" onclick=\"takeOver(\\'' + o.repId + '\\',\\'' + esc(o.owner).replace(/'/g, '') + '\\')\"><div><b>' + esc(o.client) + '</b> · ' + esc(o.element) +\n          '<br><span class=\"muted\">مع ' + esc(o.owner) + ' · ' + o.trucks + ' عربية' + (o.last ? ' · آخر تسجيل ' + esc(o.last) : '') + '</span></div><span class=\"st s\">استلام ←</span></div>';\n      }).join('') + '</div><div style=\"padding:10px\"><button class=\"btn l\" onclick=\"goHome()\">رجوع</button></div>';\n    view = 'open'; document.getElementById('app').innerHTML = h;\n  }).catch(function () { toast('❌ مقدرتش أوصل للسيرفر'); });\n}\nfunction sameName(a, b) { function n(x) { return String(x || '').replace(/[\\s\\u200f\\u200e\\u0640]+/g, '').replace(/[أإآ]/g, 'ا').replace(/ى/g, 'ي').replace(/ة/g, 'ه'); } return n(a) === n(b); }\nvar openList = [];\nfunction takeOver(repId, owner, silent) {\n  if (!silent && !confirm('تستلم الصبة دي من ' + owner + '؟ هتكمّل أنت عليها ومش هيقدر يعدّل فيها بعد كده.')) return;\n  return api({ action: 'takeover', code: S.code, repId: repId }).then(function (r) {\n    if (!r.ok) return toast('❌ ' + (r.error || ''));\n    var now = Date.now();\n    S.reports[repId] = { id: repId, created: r.created || now, sid: r.sid, data: r.data, updatedAt: now, syncedAt: now, lastPing: 0 };\n    if (S.order.indexOf(repId) < 0) S.order.push(repId);\n    save();\n    if (silent) return;\n    // عند الاستلام: المضخة اتغيرت؟ (بيحصل إن المضخة تتبدل مع الوردية)\n    var rp = S.reports[repId], pNow = curPump(rp.data), np = prompt('🔧 المضخة اللي شغالة دلوقتي في الصبة دي؟\\n(سيبها زي ما هي لو ما اتغيرتش)', pNow);\n    if (np !== null && String(np).trim() && String(np).trim() !== pNow) {\n      np = String(np).trim().toUpperCase();\n      rp.data.events = rp.data.events || [];\n      rp.data.events.push({ type: 'pump_move', type_ar: 'تغيير المضخة', from: nowHM(), to: null, after_row: (rp.data.rows || []).length || null, pump_id: np, text: 'تغيير المضخة من ' + (pNow || '؟') + ' لـ ' + np + ' عند الاستلام', cause: 'استلام' });\n      rp.updatedAt = Date.now(); save();\n    }\n    // الفني اللي بيسلّم عنده صبات تانية مفتوحة؟ (زي صبة قديمة نسي يقفلها) — يستلمها هي كمان عشان متفضلش على اسمه\n    var more = (openList || []).filter(function (o) { return o.repId !== repId && sameName(o.owner, owner); }), chain = Promise.resolve();\n    more.forEach(function (o) {\n      chain = chain.then(function () {\n        if (confirm('⚠️ ' + owner + ' عنده كمان صبة مفتوحة:\\n' + o.client + ' · ' + (o.element || '') + ' · ' + o.trucks + ' عربية' + (o.last ? ' · آخر تسجيل ' + o.last : '') +\n          '\\n\\nتستلمها هي كمان؟\\n(لو خلصت: استلمها وأنهيها، أو قول للمدير يقفلها)')) return takeOver(o.repId, owner, true);\n      });\n    });\n    chain.then(function () { openRep(repId); toast('✅ استلمت الصبة' + (more.length ? ' — شوف الصبات في الصفحة الرئيسية' : '')); });\n  }).catch(function () { toast('❌ مقدرتش أوصل للسيرفر'); });\n}\n\n// ===================== المشرف: سجل مراقبة الإنتاج =====================\nvar prodForm = null;\nfunction syncProd(force) {\n  var pend = (S.prod || []).filter(function (d) { return !d.synced; });\n  if (!pend.length && !force) return;\n  api({ action: 'prod', code: S.code, items: pend }).then(function (res) {\n    if (res && res.ok) {\n      pend.forEach(function (d) { d.synced = true; });\n      S.prodToday = res.today || []; if (res.silos) setSilos(res.silos); if (res.admix) S.admix = res.admix; if (res.admTypes) S.admTypes = res.admTypes; S.silos = S.silos || {}; S.prodToday.forEach(function (o) { if (!+o.adj && o.silo && o.cement_type) S.silos[String(o.silo).trim()] = { cement_type: o.cement_type, source: o.source || '' }; }); S.mixes = res.mixes || S.mixes || []; if (res.prodUrl) S.prodUrl = res.prodUrl;\n      if (res.clients) S.clients = res.clients; if (res.sites) S.sites = res.sites; if (res.lists) S.lists = res.lists; if (res.techs) S.techs = res.techs;\n      save(); setNet(); bg(function () { if (view === 'prod' && !prodForm) renderProd(); });\n    } else toast('⚠️ ' + ((res && res.error) || 'مشكلة في الإرسال'));\n  }).catch(function () { setNet(); });\n}\nfunction openProd() { view = 'prod'; prodForm = null; render(); syncProd(true); }\nfunction renderProd() {\n  if (prodForm) return renderProdForm();\n  var td = today(), local = (S.prod || []).filter(function (o) { return o.date === td; });\n  var srv = {}; (S.prodToday || []).forEach(function (o) { srv[o.id] = o; });\n  var all = local.slice(); (S.prodToday || []).forEach(function (o) { if (!local.some(function (x) { return x.id === o.id; })) all.push(o); });\n  var mains = all.filter(function (o) { return !+o.adj; });\n  var h = '<div style=\"padding:10px\"><button class=\"btn g big\" onclick=\"newProd()\">➕ خلطة لعميل</button></div>';\n  h += '<div class=\"card list\" style=\"padding:0\">' + (mains.map(function (m) {\n    var adjs = all.filter(function (o) { return o.parent === m.id; }).sort(function (a, b) { return a.adj - b.adj; });\n    var pend = !m.synced && !srv[m.id] ? ' <span class=\"st p\">⏳</span>' : '';\n    return '<div style=\"padding:12px;border-bottom:1px solid #eee\"><div class=\"row\" style=\"justify-content:space-between\"><div><b>' + esc(m.client) + '</b>' + (m.site ? ' — ' + esc(m.site) : '') + pend +\n      '<br><span class=\"muted\">' + esc(m.mix || '') + ' · مية ' + esc(m.water) + ' · ' + esc(m.admix_type || '') + ' ' + esc(m.admix || '') + ' · ' + esc(m.time || '') + '</span>' +\n      adjs.map(function (a) { return '<br><span class=\"muted\">↳ تعديل ' + a.adj + ' (' + esc(a.time || '') + '): مية ' + esc(a.water) + ' · إضافة ' + esc(a.admix) + (a.note ? ' · ' + esc(a.note) : '') + '</span>'; }).join('') +\n      '</div>' + (adjs.length < 3 ? '<button class=\"btn l mini\" onclick=\"newAdj(\\'' + m.id + '\\')\">✏️ تعديل</button>' : '') + '</div></div>';\n  }).join('') || '<p class=\"center muted\" style=\"padding:20px\">مفيش خلطات اتسجلت النهارده</p>') + '</div>';\n  h += '<div style=\"padding:10px\" class=\"g2\"><button class=\"btn l\" onclick=\"view=\\'home\\';render()\">رجوع</button>' +\n    (S.prodUrl ? '<a class=\"btn l\" style=\"text-align:center;text-decoration:none\" target=\"_blank\" href=\"' + esc(S.prodUrl) + '\">🖨 سجل النهارده</a>' : '<span></span>') + '</div><div style=\"padding:6px 10px 0\">' + xlsxBtn('prod', '', 'Excel سجل النهارده') + '</div>';\n  document.getElementById('app').innerHTML = h;\n}\nfunction mixLab(code) { var m = mixBy(code); return m ? 'جهد ' + m.grade + ' / محتوى ' + m.cement + '  (خلطة ' + code + ')' : code; }\n/** الخلطة اللي العميل ده (ونفس الموقع) خدها آخر مرة: من الخروجات اللي فاتت أو من QC-F-25 */\nfunction usualMix(client, site, exceptId) {\n  if (!client) return '';\n  var d = (S.disp || []).filter(function (x) { return x.id !== exceptId && !x.cancelled && x.client === client && (!site || !x.site || x.site === site) && x.grade; })\n    .sort(function (a, b) { return (b.ts || 0) - (a.ts || 0); })[0];\n  if (d) return String(d.grade);\n  var p = (S.prod || []).concat(S.prodToday || []).filter(function (x) { return x && x.client === client && x.mix; }).pop();\n  return p ? String(p.mix) : '';\n}\nfunction mixBy(code) { return (S.mixes || []).filter(function (m) { return m.code === code; })[0]; }\nfunction newProd() {\n  var last = (S.prod || [])[S.prod ? S.prod.length - 1 : 0] || {};\n  var sm = (S.silos || {})[last.silo] || {};\n  prodForm = { id: uid(), ts: Date.now(), date: today(), time: nowHM(), adj: 0, client: '', site: '', mix: '', cement_type: sm.cement_type || last.cement_type || '', silo: last.silo || '', source: sm.source || last.source || '', s_station: '', s_site: '', note: '' };\n  renderProd();\n}\nfunction newAdj(pid) {\n  var all = (S.prod || []).concat(S.prodToday || []), m = all.filter(function (o) { return o.id === pid; })[0]; if (!m) return;\n  var adjs = all.filter(function (o) { return o.parent === pid; }), prev = adjs.sort(function (a, b) { return b.adj - a.adj; })[0] || m, n = 1;\n  adjs.forEach(function (a) { if (+a.adj >= n) n = +a.adj + 1; });\n  prodForm = JSON.parse(JSON.stringify(m)); delete prodForm.synced; delete prodForm.row;\n  prodForm.id = uid(); prodForm.ts = Date.now(); prodForm.time = nowHM(); prodForm.adj = n; prodForm.parent = pid;\n  prodForm.water = prev.water; prodForm.admix = prev.admix; prodForm.note = ''; prodForm.s_station = ''; prodForm.s_site = '';\n  renderProd();\n}\nfunction pickProd(k, v) {\n  prodForm[k] = v;\n  if (k === 'mix') { var m = mixBy(v); if (m) { ['grade', 'cement', 'sand', 'agg1', 'agg2', 'water', 'admix_type', 'admix'].forEach(function (x) { prodForm[x] = m[x]; }); if (!prodForm.cement_type) prodForm.cement_type = m.cement_type; } }\n  if (k === 'silo') { var lc = siloLocal(String(v).trim()), cl = lc && lc.layers[0], sm = cl && (cl.type || cl.source) ? { cement_type: cl.type, source: cl.source } : (S.silos || {})[String(v).trim()]; if (sm) { prodForm.cement_type = sm.cement_type || ''; prodForm.source = sm.source || ''; } else { prodForm.cement_type = ''; prodForm.source = ''; } }\n  renderProdForm();\n}\nfunction renderProdForm() {\n  var f = prodForm, isAdj = +f.adj > 0, m = mixBy(f.mix) || {};\n  function inp(k, lab, attrs, hi) { return '<div><label>' + lab + '</label><input value=\"' + esc(f[k] == null ? '' : f[k]) + '\" oninput=\"prodForm[\\'' + k + '\\']=this.value\"' + (hi ? ' style=\"background:#fff8d6;border:2px solid #e0a800\"' : '') + ' ' + (attrs || '') + '></div>'; }\n  var h = '<div class=\"card\"><h3>' + (isAdj ? '✏️ تعديل ' + f.adj + ' — ' + esc(f.client) : '🧪 خلطة لعميل') + '</h3>';\n  if (!isAdj) {\n    h += clientSelects(f.client, f.site, 'pickProd');\n    h += '<div style=\"margin-top:8px\"><label>الخلطة</label><select onchange=\"pickProd(\\'mix\\',this.value)\"><option value=\"\">— اختار الخلطة —</option>' +\n      (S.mixes || []).map(function (x) { return '<option' + (x.code === f.mix ? ' selected' : '') + '>' + esc(x.code) + '</option>'; }).join('') + '</select>' +\n      ((S.mixes || []).length ? '' : '<div class=\"muted\">مفيش خلطات — المدير يضيفها في شيت «الخلطات»</div>') + '</div>';\n    if (f.mix) h += '<p class=\"muted\">أسمنت ' + esc(f.cement) + ' · رمل ' + esc(f.sand) + ' · سن1 ' + esc(f.agg1) + ' · سن2 ' + esc(f.agg2) + ' (ثابتة من الخلطة)</p>';\n    var sk = Object.keys(S.silos || {}).sort();\n    h += '<div class=\"g3\"><div><label>الخزان (السايلو)</label><input list=\"silos\" value=\"' + esc(f.silo || '') + '\" onchange=\"pickProd(\\'silo\\',this.value)\"><datalist id=\"silos\">' + sk.map(function (k) { return '<option value=\"' + esc(k) + '\">' + esc(S.silos[k].cement_type || '') + '</option>'; }).join('') + '</datalist></div>' +\n      inp('cement_type', 'نوع الأسمنت') + inp('source', 'المصدر') + '</div>' +\n      '<p class=\"muted\" style=\"margin:4px 0 0\">نوع الأسمنت والمصدر بيتملوا لوحدهم من رصيد السايلو (اللي دخل الأول بيتصرف الأول).</p>';\n  } else h += '<p class=\"muted\">الخلطة ' + esc(f.mix) + ' — غيّر المية أو الإضافة بس</p>';\n  h += '<div class=\"g2\" style=\"margin-top:8px\">' + inp('water', 'المياه لتر/م³' + (m.water ? ' (الخلطة ' + esc(m.water) + ')' : ''), 'inputmode=\"decimal\"', 1) +\n    inp('admix', 'الإضافة كجم/م³' + (m.admix ? ' (الخلطة ' + esc(m.admix) + ')' : ''), 'inputmode=\"decimal\"', 1) + '</div>';\n  if (!isAdj) h += '<div class=\"g3\" style=\"margin-top:8px\">' + inp('admix_type', 'نوع الإضافة') + inp('s_station', 'عينات محطة', 'inputmode=\"numeric\"') + inp('s_site', 'عينات موقع', 'inputmode=\"numeric\"') + '</div>' +\n    '<div style=\"margin-top:8px\"><label>فني الموقع</label><input list=\"techs\" value=\"' + esc(f.site_tech || '') + '\" oninput=\"prodForm.site_tech=this.value\"><datalist id=\"techs\">' + (S.techs || []).map(function (t) { return '<option value=\"' + esc(t) + '\">'; }).join('') + '</datalist></div>';\n  h += '<div style=\"margin-top:8px\">' + inp('note', isAdj ? 'سبب التعديل' : 'ملاحظات') + '</div></div>';\n  h += '<div class=\"bar\"><button class=\"btn l\" style=\"width:32%\" onclick=\"prodForm=null;renderProd()\">رجوع</button><button class=\"btn g\" onclick=\"saveProdForm()\">✅ حفظ</button></div>';\n  document.getElementById('app').innerHTML = h;\n}\nfunction saveProdForm() {\n  var f = prodForm;\n  if (!f.client) return toast('اختار العميل');\n  if (!f.mix) return toast('اختار الخلطة');\n  if (!+f.adj && !String(f.cement_type || '').trim()) return toast('اكتب نوع الأسمنت');\n  if (!+f.adj && f.silo) { S.silos = S.silos || {}; S.silos[String(f.silo).trim()] = { cement_type: f.cement_type, source: f.source }; }\n  ['water', 'admix', 'grade', 'cement', 'sand', 'agg1', 'agg2', 's_station', 's_site'].forEach(function (k) { if (f[k] !== '' && f[k] != null && !isNaN(Number(f[k]))) f[k] = Number(f[k]); });\n  f.synced = false; S.prod = S.prod || [];\n  S.prod.push(f); S.prod = S.prod.filter(function (d) { return Date.now() - d.ts < 3 * 86400000 || !d.synced; });\n  save(); prodForm = null; renderProd(); syncProd(false);\n  toast(navigator.onLine ? '✅ اتحفظ' : '📴 اتحفظ — هيتبعت أول ما النت يرجع');\n}\n\n\n// ===================== السايلوهات =====================\nvar siloForm = null, siloMoves = [];\nfunction kgOf(grade) { var m = mixBy(String(grade || '').trim()); if (m && +m.cement) return +m.cement; var p = String(grade || '').split('/'), n = +p[p.length - 1]; return n >= 150 && n <= 700 ? n : 400; }\n/** رصيد السايلو من السيرفر ناقص العربيات اللي لسه متبعتتش */\nfunction siloLocal(n) {\n  var st = (S.siloSt || []).filter(function (x) { return String(x.silo) === String(n); })[0]; if (!st) return null;\n  st = JSON.parse(JSON.stringify(st));\n  S.disp.filter(function (d) { return !d.synced && !d.cancelled && String(d.silo || '') === String(n); }).forEach(function (d) {\n    var t = (+d.qty_m3 || 0) * kgOf(d.grade) / 1000;\n    while (t > 1e-9 && st.layers.length) { var l = st.layers[0], x = Math.min(l.tons, t); l.tons -= x; t -= x; if (l.tons <= 1e-6) st.layers.shift(); }\n  });\n  st.layers.forEach(function (l) { l.tons = Math.round(l.tons * 10) / 10; l.m3 = Math.floor(l.tons * 1000 / (st.kg || 400)); });\n  st.total = Math.round(st.layers.reduce(function (a, l) { return a + l.tons; }, 0) * 10) / 10;\n  var c = st.layers[0], nx = st.layers[1]; st.change = !!(c && nx && (c.type !== nx.type || c.source !== nx.source));\n  return st;\n}\nfunction lname(l) { return esc((l.source || '') + (l.type ? ' ' + l.type : '')) || '؟'; }\nfunction siloLine(st) {\n  var c = st.layers[0], nx = st.layers[1], warn = +S.siloWarn || 5;\n  if (!c) return '<b>سايلو ' + esc(st.silo) + ':</b> <span style=\"color:#c0392b\">فاضي / مفيش رصيد متسجل</span>';\n  var hot = st.change && c.tons <= warn;\n  return '<div style=\"' + (hot ? 'background:#fdecea;border-right:5px solid #c0392b;padding:6px' : '') + '\"><b>سايلو ' + esc(st.silo) + ':</b> ' + lname(c) + ' — باقي ' + c.tons + ' طن (~' + c.m3 + ' م³)' +\n    (nx ? '<br><span class=\"muted\">بعده: ' + st.layers.slice(1).map(function (l) { return lname(l) + ' ' + l.tons + ' طن'; }).join(' ← ') + '</span>' : '') +\n    (hot ? '<br><b style=\"color:#c0392b\">⚠️ النوع هيتغير بعد حوالي ' + c.m3 + ' م³ — بلّغ الفني</b>' : '') + '</div>';\n}\nfunction siloCards(compact) {\n  var L = (S.siloSt || []).map(function (x) { return siloLocal(x.silo); }).filter(Boolean);\n  if (!L.length) return compact ? '' : '<p class=\"center muted\" style=\"padding:16px\">مفيش سايلوهات متسجلة — سجّل استلام أو جرد</p>';\n  return '<div class=\"card\" style=\"padding:8px 12px\">' + L.map(siloLine).join('<hr style=\"border:0;border-top:1px solid #eee;margin:6px 0\">') + '</div>';\n}\nfunction dispSiloNote(f) {\n  if (!f.silo) return '<p class=\"muted\" style=\"margin:4px 0\">اكتب رقم السايلو عشان التطبيق يحسب الأسمنت.</p>';\n  var st = siloLocal(f.silo); if (!st) return '<p class=\"muted\" style=\"margin:4px 0\">سايلو ' + esc(f.silo) + ' مفيهوش رصيد متسجل.</p>';\n  var editing = S.disp.some(function (x) { return x.id === f.id && !x.synced; });\n  var need = editing ? 0 : (+f.qty_m3 || 0) * kgOf(f.grade) / 1000, c = st.layers[0];\n  if (!c) return '<p style=\"color:#c0392b;margin:4px 0\">⚠️ سايلو ' + esc(f.silo) + ' رصيده خلص حسب الحساب — اعمل جرد.</p>';\n  if (st.change && need > c.tons + 0.05) return '<p style=\"background:#fdecea;padding:6px;margin:4px 0\"><b>🔄 العربية دي هتبقى خليط:</b> ' + c.tons + ' طن ' + lname(c) + ' + ' + Math.round((need - c.tons) * 10) / 10 + ' طن ' + lname(st.layers[1]) + '. بلّغ فني الموقع إن الأسمنت اتغير.</p>';\n  return '<p class=\"muted\" style=\"margin:4px 0\">الأسمنت: ' + lname(c) + ' — باقي بعد العربية دي ~' + Math.max(0, Math.round((c.tons - need) * 10) / 10) + ' طن' + (st.change ? ' وبعدها ' + lname(st.layers[1]) : '') + '</p>';\n}\n\n// ===================== تقرير الإنتاجية F-01-13 =====================\nvar repData = null, repDate = null, repReq = 0;\nfunction yday() { var d = new Date(Date.now() - 86400000); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }\n// بعد 12 بالليل لحد 8 الصبح: الافتراضي تقرير امبارح (اليوم اللي خلص) عشان إضافات الموقع\nfunction openProdRep() { view = 'rep13'; repDate = repDate || (new Date().getHours() < 8 ? yday() : today()); repData = null; sadmEdit = {}; renderProdRep(); loadProdRep(); }\nvar sadmEdit = {};\nfunction sadmSet(k, f, v) { sadmEdit[k] = sadmEdit[k] || {}; sadmEdit[k][f] = v; }\nfunction sadmHtml(R) {\n  var G = R.rows.filter(function (g) { return g.sadmFirst !== false && g.akey; });\n  if (!G.length) return '';\n  if (repDate >= today()) return '<div class=\"card\"><h3>🧴 إضافات الموقع</h3><p class=\"muted\">بتتكتب بعد 12 بالليل لما اليوم يخلص — اختار تاريخ امبارح من فوق.</p></div>';\n  var types = admTypeList();\n  return '<div class=\"card\"><h3>🧴 إضافات الموقع — للصبة كلها</h3><p class=\"muted\" style=\"margin-top:0\">لكل عميل وخلطة: إجمالي الإضافة اللي اتحطت في الموقع اليوم ده (لتر). فاضي أو 0 = مفيش.</p>' +\n    G.map(function (g, i) {\n      var e = sadmEdit[g.akey] || {}, t = e.t !== undefined ? e.t : (g.sadmT || ''), l = e.l !== undefined ? e.l : (g.sadmL || '');\n      var o = types.slice(); if (t && o.indexOf(t) < 0) o.unshift(t);\n      var m = mixBy(String(g.mix));\n      return '<div style=\"border-bottom:1px solid #eee;padding:8px 0\"><b>' + esc(g.fullClient || g.client) + '</b>' + (g.site ? ' — ' + esc(g.site) : '') +\n        '<br><span class=\"muted\">' + (m ? 'جهد ' + esc(m.grade) + ' / محتوى ' + esc(m.cement) : 'خلطة ' + esc(g.mix || '؟')) + ' · ' + g.qty + ' م³' + (g.sadmBy ? ' · كتبها ' + esc(g.sadmBy) : '') + '</span>' +\n        '<div class=\"g2\" style=\"margin-top:4px\"><div><label>نوع الإضافة</label><select onchange=\"sadmSet(\\'' + esc(g.akey) + '\\',\\'t\\',this.value)\"><option value=\"\">—</option>' +\n        o.map(function (x) { return '<option' + (x === t ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join('') + '</select></div>' +\n        '<div><label>الكمية (لتر)</label><input inputmode=\"decimal\" value=\"' + esc(l) + '\" oninput=\"sadmSet(\\'' + esc(g.akey) + '\\',\\'l\\',this.value)\" placeholder=\"0\"></div></div></div>';\n    }).join('') + '<button class=\"btn g\" style=\"width:100%;margin-top:8px\" onclick=\"saveSadm()\">💾 حفظ إضافات الموقع</button></div>';\n}\nfunction saveSadm() {\n  var R = repData && repData.rep; if (!R) return;\n  var items = [];\n  R.rows.forEach(function (g) {\n    if (g.sadmFirst === false || !sadmEdit[g.akey]) return;\n    var e = sadmEdit[g.akey], t = e.t !== undefined ? e.t : (g.sadmT || ''), l = String(e.l !== undefined ? e.l : (g.sadmL || '')).replace(',', '.').trim();\n    if (l && isNaN(Number(l))) { items = null; return toast('الكمية لازم تبقى رقم: ' + (g.fullClient || g.client)); }\n    if (Number(l) > 0 && !t) { items = null; return toast('اختار نوع الإضافة لـ ' + (g.fullClient || g.client)); }\n    if (items) items.push({ client: g.fullClient || g.client, site: g.site, mix: g.mix, t: t, l: l === '' ? 0 : Number(l) });\n  });\n  if (!items) return; if (!items.length) return toast('مفيش تغيير');\n  if (!navigator.onLine) return toast('محتاج نت');\n  toast('⏳ بيحفظ…');\n  api({ action: 'sadm', code: S.code, date: repDate, items: items }).then(function (r) {\n    if (!r || !r.ok) return alert('⚠️ ' + ((r && r.error) || 'السيرفر رجّع رد غلط — اتأكد إن Code.gs الجديد اتنشر'));\n    sadmEdit = {}; repData = r; if (r.admix) { S.admix = r.admix; save(); } toast('✅ اتحفظت إضافات الموقع (' + r.n + ')'); renderProdRep();\n  }).catch(function () { toast('❌ محتاج نت'); });\n}\nfunction loadProdRep() {\n  if (!navigator.onLine) { repData = { err: 'محتاج نت' }; return renderProdRep(); }\n  var my = repReq = Date.now(), done = false;\n  setTimeout(function () { if (!done && repReq === my && view === 'rep13') { repData = { err: 'السيرفر اتأخر أكتر من دقيقة — دوس «جرّب تاني»' }; renderProdRep(); } }, 60000);\n  api({ action: 'prodrep', code: S.code, date: repDate }).then(function (r) { done = true; if (repReq !== my) return; repData = r && r.ok ? r : { err: (r && r.error) || 'السيرفر رجّع رد غلط — اتأكد إن Code.gs الجديد اتنشر (إصدار جديد)' }; if (view === 'rep13') renderProdRep(); })\n    .catch(function () { done = true; if (repReq !== my) return; repData = { err: 'مشكلة في النت أو السيرفر — اتأكد إن Code.gs الجديد اتنشر' }; if (view === 'rep13') renderProdRep(); });\n}\nfunction renderProdRep() {\n  var h = '<div class=\"card\"><h3>📊 الإنتاجية والاستهلاك</h3><div class=\"g2\"><div><label>اليوم (من 12 بالليل لـ 12 بالليل)</label><input type=\"date\" value=\"' + esc(repDate) + '\" onchange=\"repDate=this.value;repData=null;sadmEdit={};renderProdRep();loadProdRep()\"></div><div></div></div></div>';\n  if (!repData) h += '<p class=\"center muted\">… بيحسب (ممكن ياخد لحد نص دقيقة)</p>';\n  else if (repData.err) h += '<p class=\"center\" style=\"color:#c0392b\">⚠️ ' + esc(repData.err) + '</p><div style=\"padding:0 10px\"><button class=\"btn l\" style=\"width:100%\" onclick=\"repData=null;renderProdRep();loadProdRep()\">🔄 جرّب تاني</button></div>';\n  else {\n    var R = repData.rep;\n    h += '<div class=\"card\"><div class=\"g3\" style=\"text-align:center\"><div><div class=\"muted\">إنتاج اليوم</div><b style=\"font-size:1.6em\">' + R.total + '</b> م³</div><div><div class=\"muted\">تراكمي الشهر</div><b style=\"font-size:1.6em\">' + R.cum + '</b></div><div><div class=\"muted\">متوسط اليوم</div><b style=\"font-size:1.6em\">' + R.avg + '</b>' + (R.days ? '<div class=\"muted\">÷ ' + R.days + ' يوم من الشهر</div>' : '') + '</div></div></div>' +\n      '<div class=\"card\"><table style=\"width:100%;border-collapse:collapse;font-size:.9em\"><tr style=\"background:#eef1f4\"><th>العميل</th><th>الموقع</th><th>الخلطة</th><th>م³</th><th>إضافة</th><th>المضخات</th></tr>' +\n      R.rows.map(function (g) {\n        return '<tr style=\"border-bottom:1px solid #eee\"><td>' + esc(g.client) + (g.sub ? '<br><span class=\"muted\">' + esc(g.sub) + '</span>' : '') + '</td><td>' + esc(g.site || '') + '</td><td>' + esc(g.mix || '') + '</td><td><b>' + g.qty + '</b></td><td>' + esc(g.adm) + (g.siteL ? '<br><span class=\"muted\">موقع ' + g.siteL + ' L</span>' : '') + ((g.warn || []).length ? '<br><span style=\"color:#c0392b;font-size:.85em\">⚠️ ' + esc(g.warn.join(' · ')) + '</span>' : '') + '</td><td>' +\n          Object.keys(g.pumps).map(function (p) { return esc(p) + ': ' + g.pumps[p]; }).join('<br>') + '</td></tr>';\n      }).join('') + '</table>' + (R.rows.length ? '' : '<p class=\"center muted\">مفيش عربيات اليوم ده</p>') +\n      (R.hasUnknown ? '<p class=\"muted\">؟ = عربيات مش مربوطة بسايت شيت، فمش معروف اتصبت بأنهي مضخة.</p>' : '') + '</div>' + sadmHtml(R) +\n      (repData.url ? '<div style=\"padding:0 10px\"><a class=\"btn g big\" style=\"display:block;text-align:center;text-decoration:none;padding:12px\" target=\"_blank\" href=\"' + esc(repData.url) + '\">🖨 طباعة التقرير (F-01-13)</a></div>' : '') +\n      '<div class=\"g2\" style=\"padding:6px 10px 0\">' + xlsxBtn('prodrep', repDate, 'Excel التقرير') + xlsxBtn('day', repDate, 'كل تقارير اليوم') + '</div>';\n  }\n  h += '<div style=\"padding:10px\"><button class=\"btn l\" style=\"width:100%\" onclick=\"view=\\'home\\';render()\">رجوع</button></div>';\n  document.getElementById('app').innerHTML = h;\n}\n// ===================== تصدير Excel =====================\nfunction xlsxBtn(kind, a, lab) { return '<button class=\"btn l\" style=\"background:#e8f5e9\" onclick=\"dlXlsx(\\'' + kind + '\\',\\'' + esc(String(a || '')) + '\\')\">📥 ' + (lab || 'Excel') + '</button>'; }\nvar xlsxBusy = false;\nfunction dlXlsx(kind, a) {\n  if (xlsxBusy) return toast('⏳ لسه بيجهز الملف اللي قبله');\n  if (!navigator.onLine) return toast('محتاج نت');\n  xlsxBusy = true; toast('⏳ بيجهز ملف الإكسل… (ممكن ياخد دقيقة)');\n  var b = { action: 'xlsx', code: S.code, kind: kind }; if (kind === 'site') b.sid = a; else b.date = a || today();\n  api(b).then(function (r) {\n    xlsxBusy = false;\n    if (!r || !r.ok) return alert('⚠️ ' + ((r && r.error) || 'السيرفر رجّع رد غلط — اتأكد إن Code.gs الجديد اتنشر'));\n    var bin = atob(r.b64), u8 = new Uint8Array(bin.length); for (var i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);\n    var url = URL.createObjectURL(new Blob([u8], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }));\n    var l = document.createElement('a'); l.href = url; l.download = r.name || 'report.xlsx'; document.body.appendChild(l); l.click(); l.remove();\n    setTimeout(function () { URL.revokeObjectURL(url); }, 60000); toast('✅ اتنزل: ' + (r.name || ''));\n  }).catch(function () { xlsxBusy = false; alert('⚠️ مشكلة في النت أو السيرفر'); });\n}\n// ===================== المدير =====================\nvar actItems = null, mdispItems = null, mdispDate = null;\nfunction mgrBar() {\n  return '<div style=\"padding:8px 10px 0\" class=\"g2\"><button class=\"btn l\" style=\"background:#efe7fb\" onclick=\"openAct()\">📜 سجل النشاط</button><button class=\"btn l\" style=\"background:#efe7fb\" onclick=\"openMDisp()\">🚚 كل خروج اليوم</button></div><div style=\"padding:8px 10px 0\"><button class=\"btn l\" style=\"background:#e3f1e6;width:100%\" onclick=\"openAdmin()\">👥 الفنيين والأكواد · العربيات والسواقين والمضخات</button></div>';\n}\nfunction openAct() { view = 'act'; actItems = null; renderAct(); api({ action: 'activity', code: S.code }).then(function (r) { actItems = r && r.ok ? r.items : { err: (r && r.error) || 'مشكلة' }; if (view === 'act') renderAct(); }).catch(function () { actItems = { err: 'مشكلة في النت' }; renderAct(); }); }\nfunction renderAct() {\n  var h = '<div class=\"card\"><h3>📜 سجل النشاط (آخر 400 عملية)</h3><p class=\"muted\">كل اللي عمله الفنيين والمشرفين: فتح وإنهاء صبات، خروج عربيات، خلطات، مخزون، جرد، وتعديلاتك.</p></div>';\n  if (!actItems) h += '<p class=\"center muted\">…</p>';\n  else if (actItems.err) h += '<p class=\"center\" style=\"color:#c0392b\">⚠️ ' + esc(actItems.err) + '</p>';\n  else {\n    var day = '';\n    h += '<div class=\"card\" style=\"padding:4px 10px\">' + actItems.map(function (a) {\n      var hd = a.date !== day ? '<div style=\"background:#eef1f4;padding:4px 6px;margin:6px -10px;font-weight:bold\">📅 ' + esc(a.date) + '</div>' : ''; day = a.date;\n      var cl = /^\\d+$/.test(a.ref) && /صبة|اعتماد/.test(a.act) ? ' onclick=\"viewPour(' + a.ref + ')\" style=\"cursor:pointer;border-bottom:1px solid #eee;padding:5px 0\"' : ' style=\"border-bottom:1px solid #eee;padding:5px 0\"';\n      return hd + '<div' + cl + '><b>' + esc(a.time) + '</b> ' + esc(a.act) + ' — <span style=\"color:#1f4e78\">' + esc(a.who) + '</span> <span class=\"muted\">(' + esc(a.role) + ')</span><br><span class=\"muted\">' + esc(a.details) + '</span></div>';\n    }).join('') + (actItems.length ? '' : '<p class=\"muted\">لسه مفيش نشاط متسجل</p>') + '</div>';\n  }\n  h += '<div style=\"padding:10px\" class=\"g2\"><button class=\"btn l\" onclick=\"openAct()\">🔄 تحديث</button><button class=\"btn l\" onclick=\"view=\\'home\\';render()\">رجوع</button></div>';\n  document.getElementById('app').innerHTML = h;\n}\n// ===================== شاشة المدير: الأكواد والقوايم =====================\nvar admD = null, admShow = {}, admTab = 'users';\nfunction openAdmin() { view = 'admin'; admD = null; renderAdmin(); admCall({ op: 'get' }); }\nfunction admCall(b, msg) {\n  b.action = 'admin'; b.code = S.code;\n  if (msg) toast('⏳ …');\n  return api(b).then(function (r) {\n    if (!r || !r.ok) { toast('❌ ' + ((r && r.error) || 'مشكلة')); return null; }\n    admD = r.data; if (r.data) { S.lists = S.lists || {}; S.lists.trucks = r.data.trucks; S.lists.drivers = r.data.drivers; S.lists.pumps = r.data.pumps; S.lists.operators = r.data.operators; save(); }\n    if (msg) toast('✅ ' + msg); if (view === 'admin') renderAdmin(); return r;\n  }).catch(function () { toast('❌ مشكلة في النت'); return null; });\n}\nfunction renderAdmin() {\n  var h = '<div class=\"card\"><h3>👥 الأكواد والقوايم</h3><div class=\"g2\">' +\n    '<button class=\"btn ' + (admTab === 'users' ? '' : 'l') + '\" onclick=\"admTab=\\'users\\';renderAdmin()\">الفنيين والمشرفين</button>' +\n    '<button class=\"btn ' + (admTab === 'lists' ? '' : 'l') + '\" onclick=\"admTab=\\'lists\\';renderAdmin()\">العربيات والمضخات</button></div></div>';\n  if (!admD) h += '<p class=\"center muted\">…</p>';\n  else if (admTab === 'users') {\n    h += '<div class=\"card\"><h3>➕ فني / مشرف جديد</h3><label>الاسم</label><input id=\"auName\" placeholder=\"الاسم بالكامل\">' +\n      '<div class=\"g2\"><div><label>الدور</label><select id=\"auRole\"><option>فني</option><option>مشرف</option></select></div>' +\n      '<div><label>الكود (اختياري)</label><input id=\"auCode\" inputmode=\"numeric\" placeholder=\"سيبه فاضي = يتعمل لوحده\"></div></div>' +\n      '<div style=\"height:8px\"></div><button class=\"btn\" onclick=\"admAddUser()\">➕ إضافة</button></div>';\n    var grp = { 'مشرف': [], 'فني': [], 'مدير': [] };\n    admD.users.forEach(function (x) { (grp[x.role] || grp['فني']).push(x); });\n    ['مشرف', 'فني'].forEach(function (g) {\n      h += '<div class=\"card list\" style=\"padding:0\"><h3 style=\"padding:10px 10px 0\">' + (g === 'مشرف' ? '🧑‍💼 المشرفين' : '👷 الفنيين') + ' (' + grp[g].filter(function (x) { return x.status === 'فعال'; }).length + ' فعال)</h3>' +\n        grp[g].map(function (x) {\n          var off = x.status === 'موقوف', k = esc(x.name);\n          return '<div class=\"it\" style=\"' + (off ? 'opacity:.55' : '') + '\"><div><b>' + k + '</b>' + (off ? ' <span style=\"color:#c0392b\">⛔ موقوف</span>' : '') +\n            '<br><span class=\"muted\">الكود: <span dir=\"ltr\">' + (admShow[x.name] ? esc(x.code) : '••••••') + '</span></span> <button class=\"btn l mini\" onclick=\"admShow[this.dataset.n]=!admShow[this.dataset.n];renderAdmin()\" data-n=\"' + k + '\">👁</button></div>' +\n            '<div style=\"display:flex;gap:4px;flex-wrap:wrap;justify-content:flex-end\">' +\n            '<button class=\"btn l mini\" data-n=\"' + k + '\" onclick=\"admNewCode(this.dataset.n)\">🔑 كود جديد</button>' +\n            '<button class=\"btn l mini\" data-n=\"' + k + '\" onclick=\"admToggle(this.dataset.n,' + (off ? \"'فعال'\" : \"'موقوف'\") + ')\">' + (off ? '✅ تفعيل' : '⛔ إيقاف') + '</button></div></div>';\n        }).join('') + (grp[g].length ? '' : '<p class=\"muted\" style=\"padding:10px\">مفيش</p>') + '</div>';\n    });\n    h += '<p class=\"muted center\" style=\"padding:0 10px\">⚠️ متصوّرش الشاشة دي والأكواد ظاهرة. لما فني يمشي: «⛔ إيقاف» — كوده يبطل على طول.</p>';\n  } else {\n    var sec = function (kind, title, items, extra) {\n      return '<div class=\"card\"><h3>' + title + ' (' + items.length + ')</h3><div class=\"g2\"><input id=\"al_' + kind + '\" placeholder=\"' + (kind === 'truck' ? 'رقم العربية (مثلاً T130)' : 'اكتب هنا') + '\">' + (extra || '<div></div>') + '</div>' +\n        '<div style=\"height:6px\"></div><button class=\"btn l\" onclick=\"admAddList(\\'' + kind + '\\')\">➕ إضافة</button><div style=\"margin-top:8px;display:flex;flex-wrap:wrap;gap:6px\">' +\n        items.map(function (v) { var t = typeof v === 'object' ? v.t : v, lab = typeof v === 'object' ? (v.t + (v.d ? ' — ' + v.d : '')) : v;\n          return '<span style=\"background:#f2f4f7;border-radius:14px;padding:5px 10px;font-size:14px\">' + esc(lab) + ' <a href=\"javascript:void 0\" style=\"color:#c0392b;text-decoration:none\" data-v=\"' + esc(t) + '\" onclick=\"admDelList(\\'' + kind + '\\',this.dataset.v)\">✕</a></span>'; }).join('') + '</div></div>';\n    };\n    h += sec('truck', '🚚 العربيات (والسواق بتاعها)', admD.trucks, '<input id=\"al_truckd\" placeholder=\"السواق (اختياري)\" list=\"al_dl\"><datalist id=\"al_dl\">' + admD.drivers.map(function (d) { return '<option value=\"' + esc(d) + '\">'; }).join('') + '</datalist>') +\n      sec('driver', '🧑‍✈️ السواقين', admD.drivers) + sec('pump', '🏗 المضخات', admD.pumps) + sec('operator', '👨‍🔧 المشغلين', admD.operators);\n    h += '<p class=\"muted center\" style=\"padding:0 10px\">عشان تغيّر سواق عربية: اكتب رقم العربية واسم السواق الجديد ودوس إضافة.</p>';\n  }\n  h += '<div style=\"padding:10px\" class=\"g2\"><button class=\"btn l\" onclick=\"admCall({op:\\'get\\'})\">🔄 تحديث</button><button class=\"btn l\" onclick=\"view=\\'home\\';render()\">رجوع</button></div>';\n  document.getElementById('app').innerHTML = h;\n}\nfunction admAddUser() {\n  var n = document.getElementById('auName').value.trim(), r = document.getElementById('auRole').value, c = document.getElementById('auCode').value.trim();\n  if (n.length < 3) return toast('اكتب الاسم');\n  admCall({ op: 'useradd', name: n, role: r, ucode: c }).then(function (x) {\n    if (x && x.code) { admShow[x.name] = true; renderAdmin(); alert('✅ اتضاف ' + x.name + '\\n\\nالكود بتاعه: ' + x.code + '\\n\\nابعتهوله في رسالة خاصة — متبعتوش في جروب.'); }\n  });\n}\nfunction admNewCode(n) {\n  if (!confirm('تعمل كود جديد لـ ' + n + '؟\\nالكود القديم هيبطل على طول، ولازم تبعتله الجديد.')) return;\n  admCall({ op: 'userset', name: n, newCode: 1 }).then(function (x) { if (x && x.code) { admShow[n] = true; renderAdmin(); alert('🔑 الكود الجديد لـ ' + n + ': ' + x.code); } });\n}\nfunction admToggle(n, st) {\n  if (st === 'موقوف' && !confirm('توقف ' + n + '؟ مش هيقدر يدخل التطبيق خالص.')) return;\n  admCall({ op: 'userset', name: n, status: st }, st === 'موقوف' ? 'اتوقف' : 'اتفعّل');\n}\nfunction admAddList(kind) {\n  var el = document.getElementById('al_' + kind), v = el.value.trim(); if (!v) return toast('اكتب الأول');\n  var b = { op: 'listadd', kind: kind, value: v };\n  if (kind === 'truck') b.driver = document.getElementById('al_truckd').value.trim();\n  admCall(b, 'اتضاف');\n}\nfunction admDelList(kind, v) { if (!confirm('تشيل «' + v + '» من القايمة؟')) return; admCall({ op: 'listdel', kind: kind, value: v }, 'اتشال'); }\nfunction openMDisp() { view = 'mdisp'; mdispDate = mdispDate || today(); loadMDisp(); }\nfunction loadMDisp() {\n  mdispItems = null; renderMDisp();\n  api({ action: 'mgrdisp', code: S.code, date: mdispDate }).then(function (r) { mdispItems = r && r.ok ? r.items : { err: (r && r.error) || 'مشكلة' }; if (view === 'mdisp') renderMDisp(); }).catch(function () { mdispItems = { err: 'مشكلة في النت' }; renderMDisp(); });\n}\nfunction renderMDisp() {\n  var h = '<div class=\"card\"><h3>🚚 كل خروج العربيات</h3><input type=\"date\" value=\"' + esc(mdispDate) + '\" onchange=\"mdispDate=this.value;loadMDisp()\"></div>';\n  if (!mdispItems) h += '<p class=\"center muted\">…</p>';\n  else if (mdispItems.err) h += '<p class=\"center\" style=\"color:#c0392b\">⚠️ ' + esc(mdispItems.err) + '</p>';\n  else h += '<div class=\"card list\" style=\"padding:0\">' + mdispItems.map(function (d, i) {\n    return '<div class=\"it\"><div><b>' + esc(d.exit) + ' · ' + esc(d.truck) + '</b> → ' + esc(d.client) + (d.site ? ' — ' + esc(d.site) : '') +\n      '<br><span class=\"muted\">' + esc(d.qty_m3) + ' م³ · ' + esc(d.grade || '') + ' · ' + esc(d.status) + (d.notech ? ' (بدون فني)' : '') + ' · المشرف: ' + esc(d.by) + (d.site_tech ? ' · الفني: ' + esc(d.site_tech) : '') + '</span></div>' +\n      '<button class=\"btn l mini\" onclick=\"mgrEditDisp(' + i + ')\">✏️</button></div>';\n  }).join('') + (mdispItems.length ? '' : '<p class=\"muted\" style=\"padding:10px\">مفيش عربيات اليوم ده</p>') + '</div>';\n  h += '<div style=\"padding:10px\" class=\"g2\"><button class=\"btn l\" onclick=\"loadMDisp()\">🔄 تحديث</button><button class=\"btn l\" onclick=\"view=\\'home\\';render()\">رجوع</button></div>';\n  document.getElementById('app').innerHTML = h;\n}\nfunction mgrEditDisp(i) {\n  var d = JSON.parse(JSON.stringify(mdispItems[i])); d.ts = Date.now(); d.synced = false; d.breakdown = d.status === 'عطلانة' ? (d.breakdown || 'عطلانة') : null;\n  supForm = d; view = 'home'; renderSupForm(); window.scrollTo(0, 0);\n  toast('✏️ بتعدّل خروج ' + (d.truck || '') + ' — بعد الحفظ هيتعدل في الشيت');\n}\n/* افتح صبة الفني زي ما هو شايفها بالظبط — وتقدر تعدّل وتحفظ */\nfunction mgrOpenPour(sid) {\n  toast('⏳ …');\n  api({ action: 'pour', code: S.code, sid: sid }).then(function (r) {\n    if (!r.ok) return toast('❌ ' + (r.error || ''));\n    var id = 'mgr_' + sid, d = r.data || {}; d.header = d.header || {}; d.rows = d.rows || []; d.events = d.events || []; d.footer = d.footer || {};\n    var dd = r.ddates || {}; d.rows.forEach(function (x) { if (!x.arrDate && x.dispatch_id && dd[x.dispatch_id] && x.arrival) { var dt = dd[x.dispatch_id]; if (hm2m(x.arrival) < hm2m(x.exit || '00:00') - 60) { var q = new Date(Date.UTC(+dt.slice(0, 4), +dt.slice(5, 7) - 1, +dt.slice(8, 10)) + 864e5); dt = q.toISOString().slice(0, 10); } x.arrDate = dt; } });\n    var cr = d.header.date ? new Date(+d.header.date.slice(0, 4), +d.header.date.slice(5, 7) - 1, +d.header.date.slice(8, 10), 6, 0).getTime() : Date.now() - 6 * 3600000;\n    S.reports[id] = { id: id, mgrSid: sid, mgrStatus: r.status, mgrOwner: r.owner, created: cr, updatedAt: 0, data: d, mgrBase: d.rows.map(rowKeyJ) };\n    var moved = sortRows(d, cr);\n    cur = S.reports[id]; view = 'rep'; render(); window.scrollTo(0, 0); if (moved) toast('ℹ️ رتّبت العربيات بوقت الوصول — ادوس «💾 حفظ التعديل» لو موافق');\n    if (d.header.client && r.status !== 'مأكد') api({ action: 'incoming', code: S.code, client: d.header.client, site: d.header.site, since: 0 }).then(function (x) { if (x && x.ok && cur === S.reports[id]) { cur.incoming = x.incoming || []; bg(function () { if (cur === S.reports[id] && view === 'rep') renderReport(); }); } });\n  }).catch(function () { toast('❌ مقدرتش أوصل للسيرفر'); });\n}\nfunction mgrSavePour() {\n  if (!cur || !cur.mgrSid) return;\n  if (!confirm('تحفظ التعديل على صبة #' + cur.mgrSid + '؟ هيتسجل باسمك في سجل النشاط.')) return;\n  api({ action: 'mgrsave', code: S.code, sid: cur.mgrSid, data: cur.data, base: cur.mgrBase || [] }).then(function (r) {\n    if (!r || !r.ok) return toast('❌ ' + ((r && r.error) || 'مشكلة'));\n    toast('✅ اتحفظ' + (r.diff && r.diff.length ? ': ' + r.diff.join(' · ') : '')); var sid = cur.mgrSid; delete S.reports[cur.id]; cur = null; viewPour(sid);\n  }).catch(function () { toast('❌ محتاج نت'); });\n}\n/* نفس مفاتيح السيرفر (rowKey_/evKey_) */\nfunction rowKeyJ(r) { return String(r.truck || '').toUpperCase().replace(/[\\s\\-_.]/g, '').replace(/^T(?=\\d)/, '') + '|' + (r.exit || '') + '|' + (r.arrival || ''); }\nfunction evKeyJ(e) { return (e.type || '') + '|' + (e.from || '') + '|' + (e.pump_id || '') + '|' + String(e.text || '').slice(0, 40); }\nfunction applyDrop(d, del) {\n  var rk = {}, ek = {}; (del.rows || []).forEach(function (k) { rk[k] = 1; }); (del.events || []).forEach(function (k) { ek[k] = 1; });\n  var rows = d.rows || [], map = [], n = 0, out = [], ev0 = (d.events || []).length;\n  rows.forEach(function (r) { if (!rk[rowKeyJ(r)]) { n++; out.push(r); } map.push(n); });\n  d.events = (d.events || []).filter(function (e) { return !ek[evKeyJ(e)]; });\n  if (out.length === rows.length && d.events.length === ev0) return false;\n  if (out.length !== rows.length) { d.events.forEach(function (e) { var ar = +e.after_row || 0; if (ar) e.after_row = map[ar - 1] || null; }); d.rows = out; }\n  return true;\n}\n/* المدير: عربيات اتسجلت هنا وهي لعميل تاني (نفس المضخة) → شيت جديد */\nvar splitData = null;\nfunction mgrSplit(sid) {\n  var d = splitData; if (!d) return;\n  var rows = d.rows || [], lo = (d.events || []).filter(function (e) { return e.type === 'leftover' && e.client; }).slice(-1)[0];\n  var h = '<div class=\"card\"><h3>✂️ فصل عربيات لشيت عميل تاني (#' + sid + ')</h3><p class=\"muted\">علّم العربيات اللي اتصبت للعميل التاني بنفس المضخة. هيتعملها شيت جديد مقفول باسم العميل ده، وتتشال من الشيت ده (ومن موبايل الفني).</p>' +\n    rows.map(function (x, i) { return '<label class=\"chk\" style=\"display:block;padding:6px 0;border-bottom:1px solid #eee\"><input type=\"checkbox\" class=\"spl\" value=\"' + i + '\"' + (x.diverted ? ' checked' : '') + '> ' + (i + 1) + ' · <b>' + esc(x.truck || '') + '</b> · ' + esc(x.qty_m3 || '') + ' م³ · ' + esc(x.exit || '--') + ' ← ' + esc(x.end || '--') + (x.diverted ? ' <span class=\"badge y\">اتحولت</span>' : '') + (x.note ? ' <span class=\"muted\">' + esc(x.note) + '</span>' : '') + '</label>'; }).join('') +\n    '<label style=\"margin-top:8px\">العميل</label><input id=\"spC\" list=\"spCl\" value=\"' + esc(lo ? lo.client : '') + '\"><datalist id=\"spCl\">' + (S.clients || []).map(function (c) { return '<option value=\"' + esc(c) + '\">'; }).join('') + '</datalist>' +\n    '<div class=\"g2\" style=\"margin-top:6px\"><div><label>الموقع</label><input id=\"spS\" value=\"' + esc((d.header || {}).site || '') + '\"></div><div><label>العنصر</label><input id=\"spE\" value=\"\"></div></div>' +\n    '<div class=\"g2\" style=\"margin-top:10px\"><button class=\"btn g\" onclick=\"mgrSplitGo(' + sid + ')\">✂️ اعمل الشيت</button><button class=\"btn l\" onclick=\"viewPour(' + sid + ')\">إلغاء</button></div></div>';\n  document.getElementById('app').innerHTML = h; window.scrollTo(0, 0);\n}\nfunction mgrSplitGo(sid) {\n  var idx = [].slice.call(document.querySelectorAll('.spl:checked')).map(function (x) { return +x.value; });\n  var c = document.getElementById('spC').value.trim(), st = document.getElementById('spS').value.trim(), el = document.getElementById('spE').value.trim();\n  if (!idx.length) return alert('علّم العربيات');\n  if (!c) return alert('اكتب العميل');\n  if (!confirm(idx.length + ' عربية هتتنقل من #' + sid + ' لشيت جديد باسم «' + c + '»' + (st ? ' — ' + st : '') + '.\\nتكمل؟')) return;\n  toast('⏳ بيعمل الشيت…');\n  api({ action: 'mgrsplit', code: S.code, sid: sid, rows: idx, client: c, site: st, element: el }).then(function (r) {\n    if (!r || !r.ok) return alert('⚠️ ' + ((r && r.error) || 'السيرفر رجّع رد غلط — اتأكد إن Code.gs الجديد اتنشر'));\n    toast('✅ اتعمل شيت #' + r.sid); viewPour(r.sid);\n  }).catch(function () { toast('❌ محتاج نت'); });\n}\nfunction mgrClose(sid) {\n  var why = prompt('الصبة #' + sid + ' هتتقفل على إنها خلصت (الفني مقفلهاش).\\nاكتب السبب:', 'الصبة خلصت والفني مقفلهاش');\n  if (why === null) return;\n  api({ action: 'mgrclose', code: S.code, sid: sid, why: why }).then(function (r) { if (!r || !r.ok) return alert('⚠️ ' + ((r && r.error) || 'السيرفر رجّع رد غلط — اتأكد إن Code.gs الجديد اتنشر')); toast('🔒 اتقفلت'); viewPour(sid); }).catch(function () { toast('❌ محتاج نت'); });\n}\nfunction mgrApprove(sid) {\n  if (!confirm('تعتمد السايت شيت #' + sid + '؟')) return;\n  api({ action: 'mgrapprove', code: S.code, sid: sid }).then(function (r) { if (!r || !r.ok) return toast('❌ ' + ((r && r.error) || '')); toast('✅ اتعتمد'); viewPour(sid); }).catch(function () { toast('❌ محتاج نت'); });\n}\n// ===================== الإضافات + الجرد اليومي =====================\nvar admForm = null, countForm = null, countResult = null;\nfunction admTypeList() { var o = Object.keys(S.admTypes || {}); (S.admix || []).forEach(function (a) { if (o.indexOf(a.type) < 0) o.push(a.type); }); return o; }\nfunction dens(t) { return +((S.admTypes || {})[t]) || +(((S.admix || []).filter(function (a) { return a.type === t; })[0] || {}).dens) || 1; }\n/** جرعة إضافة المحطة: من سجل QC-F-25 للعميل النهارده (آخر تعديل)، وإلا من الخلطة */\nfunction admAuto(f, force) {\n  var m = mixBy(String(f.grade || '').trim()), dose = null, typ = m ? m.admix_type : '';\n  (S.prodToday || []).forEach(function (o) { if (o.client === f.client && (!f.grade || o.mix === f.grade) && o.admix !== '' && o.admix != null) { dose = o.admix; if (o.admix_type) typ = o.admix_type; } });\n  (S.prod || []).forEach(function (o) { if (o.date === today() && o.client === f.client && (!f.grade || o.mix === f.grade) && o.admix !== '' && o.admix != null) { dose = o.admix; if (o.admix_type) typ = o.admix_type; } });\n  if (dose == null && m) dose = m.admix;\n  if (force || f.adm_kg === undefined || f.adm_kg === '') { f.adm_kg = dose == null ? '' : dose; }\n  if (force || !f.adm_t) f.adm_t = typ || f.adm_t || '';\n}\nfunction admFields(f) {\n  if (f.adm_kg === undefined) admAuto(f, false);\n  var types = admTypeList();\n  function sel(k, v) { var o = types.slice(); if (v && o.indexOf(v) < 0) o.unshift(v); return '<select onchange=\"sf(\\'' + k + '\\',this.value);renderSupForm()\"><option value=\"\">—</option>' + o.map(function (x) { return '<option' + (x === v ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join('') + '</select>'; }\n  var kg = (+f.adm_kg || 0) * (+f.qty_m3 || 0);\n  return '<p class=\"muted\" style=\"margin:8px 0 4px;background:#f4f8fb;padding:6px;border-radius:8px\">إضافات الموقع بتتكتب للصبة كلها من «📊 الإنتاجية» بعد 12 بالليل. إضافة المحطة بتتخصم لوحدها من سجل مراقبة الإنتاج (QC-F-25) للعميل ده — ولو فيه تعديل بتتحسب من العربيات اللي خرجت بعد وقته.' + (kg ? ' (حالياً ~' + Math.round(kg * 10) / 10 + ' كجم ' + esc(f.adm_t || '') + ')' : '') + '</p>';\n}\nfunction admCards() {\n  var A = S.admix || [];\n  if (!A.length) return '<p class=\"center muted\">مفيش إضافات متسجلة — اكتب الأنواع والكثافة في شيت «الإضافات»</p>';\n  return '<div class=\"card\" style=\"padding:8px 12px\"><h3 style=\"margin:4px 0\">🧴 الإضافات (دفتري)</h3>' + A.map(function (a) {\n    return '<div style=\"border-bottom:1px solid #eee;padding:5px 0\"><b>' + esc(a.type) + ':</b> ' + a.l + ' لتر (' + a.kg + ' كجم)' +\n      '<br><span class=\"muted\">النهارده: توريد ' + a.inToday + ' كجم · صرف ' + a.outToday + ' كجم' + (a.siteToday ? ' (منها للموقع ' + a.siteToday + ')' : '') + ' · كثافة ' + a.dens + (a.last ? ' · آخر جرد ' + esc(a.last) : '') + '</span></div>';\n  }).join('') + '</div>';\n}\nfunction newAdm(kind) { var t = admTypeList(); kind = kind || 'توريد'; admForm = { id: uid(), ts: Date.now(), kind: kind, date: today(), time: nowHM(), type: t[0] || '', qty: '', unit: kind === 'جرد' ? 'لتر' : 'كجم', note: '' }; renderSilo(); }\nfunction admType(v) {\n  if (v === '__new') {\n    var n = prompt('اسم نوع الإضافة الجديد:'); if (!n || !n.trim()) return renderAdmForm();\n    var d = prompt('الكثافة (كجم/لتر) من الداتا شيت — مثلاً 1.2:', '1.2'); d = Number(String(d || '').replace(',', '.'));\n    if (!d || d < 0.5 || d > 2.5) { toast('⚠️ الكثافة غلط — اكتبها زي 1.2'); return renderAdmForm(); }\n    v = n.trim(); S.admTypes = S.admTypes || {}; S.admTypes[v] = d; admForm.newDens = d; save();\n  }\n  admForm.type = v; renderAdmForm();\n}\nfunction renderAdmForm() {\n  var f = admForm, t = admTypeList(); if (f.type && t.indexOf(f.type) < 0) t.unshift(f.type);\n  var conv = +f.qty ? (f.unit === 'كجم' ? ' = ' + Math.round(+f.qty / dens(f.type) * 10) / 10 + ' لتر' : ' = ' + Math.round(+f.qty * dens(f.type) * 10) / 10 + ' كجم') : '';\n  var jard = f.kind === 'جرد', book = ((S.admix || []).filter(function (a) { return a.type === f.type; })[0] || {});\n  document.getElementById('app').innerHTML = '<div class=\"card\"><h3>' + (jard ? '📏 تصحيح رصيد إضافة' : '🧴 توريد إضافات') + '</h3>' +\n    (jard ? '<p class=\"muted\">اكتب الموجود فعلاً في التنك. الدفتري دلوقتي: <b>' + (book.l != null ? book.l + ' لتر (' + book.kg + ' كجم)' : '—') + '</b></p>' : '') + '<div class=\"g2\">' +\n    '<div><label>نوع الإضافة</label><select onchange=\"admType(this.value)\">' + t.map(function (x) { return '<option' + (x === f.type ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join('') + '<option value=\"__new\">➕ نوع جديد…</option></select></div>' +\n    '<div><label>الوحدة</label><select onchange=\"admForm.unit=this.value;renderAdmForm()\"><option' + (f.unit === 'كجم' ? ' selected' : '') + '>كجم</option><option' + (f.unit === 'لتر' ? ' selected' : '') + '>لتر</option></select></div>' +\n    '<div><label>' + (jard ? 'الموجود فعلاً' : 'الكمية') + '</label><input inputmode=\"decimal\" value=\"' + esc(f.qty) + '\" onchange=\"admForm.qty=this.value;renderAdmForm()\"></div>' +\n    '<div><label>الوقت</label><input type=\"text\" inputmode=\"numeric\" maxlength=\"5\" placeholder=\"--:--\" data-t value=\"' + esc(f.time) + '\" onchange=\"admForm.time=this.value\"></div></div>' +\n    '<p class=\"muted\">الكثافة ' + dens(f.type) + ' كجم/لتر' + conv + '</p><div><label>ملاحظات / رقم الفاتورة</label><input value=\"' + esc(f.note) + '\" oninput=\"admForm.note=this.value\"></div></div>' +\n    '<div class=\"bar\"><button class=\"btn l\" style=\"width:32%\" onclick=\"admForm=null;renderSilo()\">رجوع</button><button class=\"btn g\" onclick=\"saveAdmForm()\">✅ حفظ</button></div>';\n}\nfunction saveAdmForm() {\n  var f = admForm, q = Number(String(f.qty).replace(',', '.'));\n  if (!f.type) return toast('اختار نوع الإضافة');\n  if (isNaN(q) || String(f.qty).trim() === '' || q < 0 || (!q && f.kind !== 'جرد')) return toast('اكتب الكمية');\n  f.qty = q; admForm = null; renderSilo();\n  api({ action: 'admix', code: S.code, items: [f] }).then(function (r) {\n    if (!r || !r.ok) return toast('⚠️ ' + ((r && r.error) || 'مشكلة'));\n    S.siloSt = r.silos || S.siloSt; S.admix = r.admix || S.admix; if (r.admTypes) S.admTypes = r.admTypes; save(); toast(f.kind === 'جرد' ? '✅ الرصيد اتصحح' : '✅ اتسجل التوريد'); syncSilo(true);\n  }).catch(function () { toast('⚠️ محتاج نت عشان التوريد يتسجل'); });\n}\nfunction newCount(kind) {\n  countForm = { kind: kind || 'جرد', date: today(), time: nowHM(), silos: (S.siloSt || []).map(function (x) { return { silo: x.silo, book: x.total, tons: '' }; }),\n    admix: (S.admix || []).map(function (a) { return { type: a.type, book: a.l, l: '' }; }) };\n  renderSilo(); syncSilo(true);\n  if (countForm.kind === 'جرد' && navigator.onLine) api({ action: 'book', code: S.code }).then(function (r) {   // الدفتري من بداية المدة\n    if (!r || !r.ok || !countForm) return; var L = {}; (r.items || []).forEach(function (x) { if (x.opened) L[x.cat + '|' + x.name] = x.book; });\n    countForm.silos.forEach(function (x) { var b = L['s|' + x.silo]; if (b !== undefined) x.book = b; }); countForm.admix.forEach(function (x) { var b = L['a|' + x.type]; if (b !== undefined) x.book = b; });\n    if (view === 'silo' && countForm) renderCount();\n  }).catch(function () {});\n}\nfunction renderCount() {\n  var f = countForm;\n  function row(lab, book, unit, path, v) {\n    var d = v !== '' && !isNaN(+v) ? Math.round((+v - book) * 10) / 10 : null, p = d !== null && book ? Math.abs(d) / Math.abs(book) * 100 : 0;\n    return '<div style=\"display:grid;grid-template-columns:1.3fr 1fr 1fr;gap:6px;align-items:center;border-bottom:1px solid #eee;padding:5px 0\"><b>' + lab + '</b>' +\n      '<span class=\"muted\">دفتري ' + book + ' ' + unit + (d !== null ? '<br><span style=\"color:' + (p > 3 ? '#c0392b' : '#1e7d32') + '\">فرق ' + (d > 0 ? '+' : '') + d + '</span>' : '') + '</span>' +\n      '<input inputmode=\"decimal\" placeholder=\"الفعلي\" value=\"' + esc(v) + '\" onchange=\"' + path + '=this.value;renderCount()\"></div>';\n  }\n  var op = f.kind === 'بداية';\n  if (op) row = function (lab, book, unit, path, v) { return '<div style=\"display:grid;grid-template-columns:1.3fr 1.6fr;gap:6px;align-items:center;border-bottom:1px solid #eee;padding:5px 0\"><b>' + lab + '</b><input inputmode=\"decimal\" placeholder=\"الرصيد بال' + unit + '\" value=\"' + esc(v) + '\" onchange=\"' + path + '=this.value;renderCount()\"></div>'; };\n  document.getElementById('app').innerHTML = '<div class=\"card\"><h3>' + (op ? '📌 بداية المدة' : '📋 الجرد (الفعلي)') + '</h3><p class=\"muted\">' + (op ? 'اكتب الرصيد اللي هتبدأ منه المدة (عادة أول الشهر). الدفتري هيتحسب من هنا: + التوريد − استهلاك العربيات.' : 'اكتب الموجود فعلاً. اللي تسيبه فاضي مش بيتجرد. الدفتري محسوب من بداية المدة ومش بيتغيّر بالجرد — الفرق بيبان عجز أو زيادة.') + '</p>' +\n    (op ? '<div class=\"g2\"><div><label>التاريخ</label><input type=\"date\" value=\"' + esc(f.date) + '\" onchange=\"countForm.date=this.value\"></div><div class=\"tm\"><label>الساعة</label><input type=\"text\" inputmode=\"numeric\" maxlength=\"5\" data-t value=\"' + esc(f.time) + '\" onchange=\"countForm.time=this.value\"></div></div>' : '') +\n    '<h4 style=\"margin:8px 0 2px\">الأسمنت (طن)</h4>' + (f.silos.length ? f.silos.map(function (x, i) { return row('سايلو ' + esc(x.silo), x.book, 'طن', 'countForm.silos[' + i + '].tons', x.tons); }).join('') : '<p class=\"muted\">مفيش سايلوهات</p>') +\n    '<h4 style=\"margin:10px 0 2px\">الإضافات (لتر)</h4>' + (f.admix.length ? f.admix.map(function (x, i) { return row(esc(x.type), x.book, 'لتر', 'countForm.admix[' + i + '].l', x.l); }).join('') : '<p class=\"muted\">مفيش إضافات</p>') +\n    '</div><div class=\"bar\"><button class=\"btn l\" style=\"width:32%\" onclick=\"countForm=null;renderSilo()\">رجوع</button><button class=\"btn g\" onclick=\"saveCount()\">' + (op ? '✅ حفظ بداية المدة' : '✅ حفظ الجرد') + '</button></div>';\n}\nfunction saveCount() {\n  var f = countForm;\n  if (!f.silos.some(function (x) { return x.tons !== ''; }) && !f.admix.some(function (x) { return x.l !== ''; })) return toast('اكتب رقم واحد على الأقل');\n  if (!navigator.onLine) return toast('⚠️ الجرد محتاج نت');\n  S.siloLock = Date.now(); toast('⏳ بيتحفظ…');\n  if (f.kind === 'بداية') {\n    if (!confirm('بداية مدة جديدة من ' + f.date + ' ' + f.time + '؟ الدفتري هيبدأ من الأرقام دي.')) return;\n    return api({ action: 'opening', code: S.code, count: { date: f.date, time: fixT(f.time) || nowHM(), silos: f.silos, admix: f.admix } }).then(function (r) {\n      if (!r || !r.ok) return toast('⚠️ ' + ((r && r.error) || 'مشكلة'));\n      if (r.silos) S.siloSt = r.silos; if (r.admix) S.admix = r.admix; save(); countForm = null; bookData = r.items; showBook();\n      toast('✅ بداية المدة اتسجلت');\n    }).catch(function () { toast('⚠️ مشكلة في النت'); });\n  }\n  api({ action: 'count', code: S.code, count: { date: f.date, time: nowHM(), silos: f.silos, admix: f.admix } }).then(function (r) {\n    if (!r || !r.ok) return toast('⚠️ ' + ((r && r.error) || 'مشكلة'));\n    S.siloSt = r.silos || S.siloSt; S.siloLock = Date.now(); S.admix = r.admix || S.admix; save(); countForm = null;\n    countResult = { at: Date.now(), html: '<div class=\"card\" style=\"border:2px solid #1e7d32\"><h3>✅ الجرد اتسجل واتبعتلك</h3>' + (r.report || []).map(function (x) {\n      return '<div style=\"padding:4px 0;color:' + (x.red ? '#c0392b' : 'inherit') + '\">' + (x.red ? '🔴 ' : '✅ ') + esc(x.name) + ': دفتري ' + x.book + ' · فعلي ' + x.act + ' ' + x.unit + ' ← <b>' + esc(x.word || ((x.diff > 0 ? '+' : '') + x.diff)) + '</b>' + (x.pct && Math.abs(x.diff) >= 0.05 ? ' (' + x.pct + '%)' : '') + '</div>';\n    }).join('') + '</div>' };\n    renderSilo(); window.scrollTo(0, 0); syncSilo(true);\n  }).catch(function () { toast('⚠️ مشكلة في النت'); });\n}\n/* أرصدة السايلوهات: رد «خروج/خلطات» ممكن يكون اتحسب قبل الجرد — ما يكتبش فوق جرد لسه متسجل */\nfunction setSilos(arr) {\n  if (!arr) return;\n  if (Date.now() - (S.siloLock || 0) < 3 * 60000 || (S.siloQ || []).some(function (d) { return !d.synced; })) return;\n  S.siloSt = arr;\n}\n/* ===== تقرير الدفتري والفعلي ===== */\nvar bookData = null;\nfunction showBook() {\n  view = 'book'; render(); window.scrollTo(0, 0);\n  if (!navigator.onLine) return;\n  api({ action: 'book', code: S.code }).then(function (r) { if (r && r.ok) { bookData = r.items || []; if (view === 'book') renderBook(); } else toast('⚠️ ' + ((r && r.error) || '')); }).catch(function () { toast('⚠️ مشكلة في النت'); });\n}\nfunction renderBook() {\n  var L = bookData;\n  var h = '<div class=\"card\"><h3>📊 الدفتري والفعلي</h3><p class=\"muted\">الدفتري = بداية المدة + التوريد − استهلاك العربيات. الفعلي = الجرد. الفرق = الفعلي − الدفتري.</p>' +\n    '<div class=\"g2\"><button class=\"btn l\" onclick=\"newCount(\\'بداية\\');view=\\'silo\\';render()\">📌 بداية مدة جديدة</button><button class=\"btn g\" onclick=\"newCount();view=\\'silo\\';render()\">📋 جرد (فعلي)</button></div></div>';\n  if (!L) h += '<p class=\"center muted\">⏳ بيحسب…</p>';\n  else if (!L.length) h += '<p class=\"center muted\">مفيش بيانات — ابدأ بـ «بداية مدة»</p>';\n  else L.forEach(function (x) {\n    var nm = (x.cat === 's' ? '🏭 سايلو ' : '🧴 ') + esc(x.name), u = esc(x.unit);\n    if (!x.opened) { h += '<div class=\"card\"><h3>' + nm + '</h3><p class=\"muted\">مفيش بداية مدة ولا جرد لسه.</p></div>'; return; }\n    var lst = x.last, w = lst ? (Math.abs(lst.diff) < 0.05 ? '<span style=\"color:#1e7d32\">✅ مطابق</span>' : lst.diff < 0 ? '<span style=\"color:#c0392b\">🔻 عجز ' + (-lst.diff) + ' ' + u + ' (' + lst.pct + '%)</span>' : '<span style=\"color:#b9770e\">🔺 زيادة ' + lst.diff + ' ' + u + ' (' + lst.pct + '%)</span>') : '<span class=\"muted\">مفيش جرد بعد بداية المدة</span>';\n    h += '<div class=\"card\"' + (lst && lst.red ? ' style=\"border:2px solid #c0392b\"' : '') + '><h3>' + nm + '</h3>' +\n      '<div style=\"line-height:1.9\">بداية المدة (' + esc(x.open.at) + (x.open.auto ? ' — أول جرد' : '') + '): <b>' + x.open.q + '</b> ' + u + '<br>+ توريد: <b>' + x.inQ + '</b> · − استهلاك: <b>' + x.outQ + '</b><br>= الدفتري دلوقتي: <b>' + x.book + '</b> ' + u +\n      (lst ? '<br>آخر جرد (' + esc(lst.at) + '): فعلي <b>' + lst.act + '</b> · دفتري وقتها ' + lst.book : '') + '<br><b>' + w + '</b></div>' +\n      (x.counts.length ? '<table style=\"width:100%;font-size:13px;margin-top:6px;border-collapse:collapse\"><tr style=\"background:#f0f3f7\"><th>الجرد</th><th>توريد</th><th>صرف</th><th>دفتري</th><th>فعلي</th><th>الفرق</th></tr>' +\n        x.counts.slice().reverse().map(function (c) { return '<tr style=\"border-top:1px solid #eee' + (c.red ? ';color:#c0392b' : '') + '\"><td>' + esc(c.at) + '</td><td>' + c.inS + '</td><td>' + c.outS + '</td><td>' + c.book + '</td><td>' + c.act + '</td><td><b>' + (Math.abs(c.diff) < 0.05 ? '0' : (c.diff < 0 ? 'عجز ' + (-c.diff) : 'زيادة ' + c.diff)) + '</b></td></tr>'; }).join('') + '</table>' : '') + '</div>';\n  });\n  h += '<div style=\"padding:10px\"><button class=\"btn l\" onclick=\"openSilo()\">رجوع</button></div>';\n  document.getElementById('app').innerHTML = h;\n}\nfunction openSilo() { view = 'silo'; siloForm = null; render(); syncSilo(true); }\nfunction syncSilo(force) {\n  var pend = (S.siloQ || []).filter(function (d) { return !d.synced; });\n  if (!pend.length && !force) return;\n  if (!navigator.onLine) return;\n  api({ action: 'silo', code: S.code, items: pend }).then(function (r) {\n    if (!r || !r.ok) return toast('⚠️ ' + ((r && r.error) || 'مشكلة'));\n    pend.forEach(function (d) { d.synced = true; }); S.siloQ = (S.siloQ || []).filter(function (d) { return !d.synced; });\n    if (pend.length) { S.siloLock = Date.now(); toast('✅ اتحفظ على السيرفر: ' + pend.map(function (d) { var x = (r.silos || []).filter(function (y) { return String(y.silo) === String(d.silo); })[0]; return 'سايلو ' + d.silo + (x ? ' = ' + x.total + ' طن' : ''); }).join(' · ')); }\n    S.siloSt = r.silos || []; if (r.admix) S.admix = r.admix; if (r.admTypes) S.admTypes = r.admTypes; siloMoves = r.moves || []; if (r.siloWarn) S.siloWarn = r.siloWarn; save();\n    if (view === 'silo' && !siloForm) renderSilo(); else if (view === 'home') render();\n  }).catch(function () { setNet(); });\n}\nfunction renderSilo() {\n  if (admForm) return renderAdmForm();\n  if (countForm) return renderCount();\n  if (siloForm) return renderSiloForm();\n  var pend = (S.siloQ || []).filter(function (d) { return !d.synced; });\n  var h = (countResult && Date.now() - countResult.at < 15 * 60000 ? countResult.html : '') + '<div style=\"padding:10px 10px 0\"><button class=\"btn g big\" style=\"width:100%\" onclick=\"newCount()\">📋 الجرد اليومي (كل الخامات)</button></div>' +\n    '<div style=\"padding:8px 10px 0\" class=\"g2\"><button class=\"btn\" style=\"background:#5b2c83\" onclick=\"showBook()\">📊 الدفتري والفعلي</button><button class=\"btn l\" onclick=\"newCount(\\'بداية\\')\">📌 بداية المدة</button></div>' +\n    '<div style=\"padding:8px 10px\" class=\"g2\"><button class=\"btn l\" onclick=\"newSilo(\\'استلام\\')\">🚛 استلام أسمنت</button><button class=\"btn l\" onclick=\"newSilo(\\'جرد\\')\">📏 تصحيح سايلو</button><button class=\"btn l\" onclick=\"newAdm(\\'توريد\\')\">🧴 توريد إضافات</button><button class=\"btn l\" onclick=\"newAdm(\\'جرد\\')\">📏 تصحيح إضافة</button></div>' +\n    siloCards(false) + admCards() + (pend.length ? '<p class=\"center muted\">⏳ ' + pend.length + ' حركة مستنية نت</p>' : '') +\n    '<div class=\"card\"><h3>آخر الحركات</h3>' + (siloMoves.length ? siloMoves.map(function (m) {\n      return '<div style=\"border-bottom:1px solid #eee;padding:6px 0\">' + (m.kind === 'بداية' ? '📌 بداية مدة' : m.kind === 'جرد' ? '📏 جرد' : (m.adm ? '🧴 توريد' : '🚛 استلام')) + ' — ' + (m.adm ? '' : 'سايلو ') + esc(m.silo) + ': <b>' + m.tons + ' ' + (m.unit || 'طن') + '</b> ' + esc((m.source || '') + ' ' + (m.type || '')) +\n        '<br><span class=\"muted\">' + esc(m.date + ' ' + m.time) + ' · ' + esc(m.by) + (m.bill ? ' · بوليصة ' + esc(m.bill) : '') + (m.note ? ' · ' + esc(m.note) : '') + '</span></div>';\n    }).join('') : '<p class=\"muted\">' + (navigator.onLine ? '…' : 'محتاج نت') + '</p>') + '</div>' +\n    '<p class=\"muted\" style=\"padding:0 14px\">الحساب: كل عربية بتخصم (الكمية × أسمنت الرتبة) من السايلو اللي اتكتب في خروجها، واللي دخل الأول بيتصرف الأول. ده تقدير — اعمل جرد كل فترة (أو لما السايلو يفضى) عشان يتظبط.</p>' +\n    '<div style=\"padding:10px\"><button class=\"btn l\" style=\"width:100%\" onclick=\"view=\\'home\\';render()\">رجوع</button></div>';\n  document.getElementById('app').innerHTML = h;\n}\nfunction newSilo(kind) {\n  var st = (S.siloSt || [])[0];\n  siloForm = { id: uid(), ts: Date.now(), kind: kind, date: today(), time: nowHM(), silo: st ? st.silo : '', type: '', source: '', tons: '', bill: '', note: '' };\n  renderSilo();\n}\nfunction renderSiloForm() {\n  var f = siloForm, jard = f.kind === 'جرد';\n  function inp(k, lab, attrs) { return '<div><label>' + lab + '</label><input value=\"' + esc(f[k] == null ? '' : f[k]) + '\" oninput=\"siloForm[\\'' + k + '\\']=this.value\" ' + (attrs || '') + '></div>'; }\n  var types = {}, srcs = {}; (S.siloSt || []).forEach(function (s) { s.layers.forEach(function (l) { if (l.type) types[l.type] = 1; if (l.source) srcs[l.source] = 1; }); });\n  var h = '<div class=\"card\"><h3>' + (jard ? '📏 جرد / تصحيح رصيد' : '🚛 استلام أسمنت') + '</h3>' +\n    (jard ? '<p class=\"muted\">اكتب الموجود فعلاً في السايلو بالطن (من المقياس أو بعد ما يفضى = 0). التطبيق بيظبط الحساب على الرقم ده.</p>' : '') +\n    '<div class=\"g2\"><div><label>السايلو</label><input list=\"silosF\" value=\"' + esc(f.silo) + '\" oninput=\"siloForm.silo=this.value.trim()\"><datalist id=\"silosF\">' + (S.siloSt || []).map(function (x) { return '<option value=\"' + esc(x.silo) + '\">'; }).join('') + '</datalist></div>' +\n    inp('tons', jard ? 'الموجود فعلاً (طن)' : 'الكمية (طن)', 'inputmode=\"decimal\"') +\n    '<div><label>المصنع</label><input list=\"srcs\" value=\"' + esc(f.source) + '\" oninput=\"siloForm.source=this.value\" placeholder=\"سينا / العريش\"><datalist id=\"srcs\">' + Object.keys(srcs).map(function (k) { return '<option value=\"' + esc(k) + '\">'; }).join('') + '</datalist></div>' +\n    '<div><label>نوع الأسمنت</label><input list=\"ctypes\" value=\"' + esc(f.type) + '\" oninput=\"siloForm.type=this.value\" placeholder=\"OPC / SRC\"><datalist id=\"ctypes\">' + Object.keys(types).concat(['OPC', 'SRC']).filter(function (v, i, a) { return a.indexOf(v) === i; }).map(function (k) { return '<option value=\"' + esc(k) + '\">'; }).join('') + '</datalist></div>' +\n    '<div><label>التاريخ</label><input type=\"date\" value=\"' + esc(f.date) + '\" onchange=\"siloForm.date=this.value\"></div><div><label>الوقت (وقت التفريغ في السايلو)</label><input type=\"text\" inputmode=\"numeric\" maxlength=\"5\" placeholder=\"--:--\" data-t autocomplete=\"off\" value=\"' + esc(f.time) + '\" onchange=\"siloForm.time=this.value\"></div>' +\n    (jard ? '' : inp('bill', 'رقم البوليصة / الكارتة', 'inputmode=\"numeric\"')) + '</div>' + inp('note', 'ملاحظات') + '</div>' +\n    '<div class=\"bar\"><button class=\"btn l\" style=\"width:32%\" onclick=\"siloForm=null;renderSilo()\">رجوع</button><button class=\"btn g\" onclick=\"saveSiloForm()\">✅ حفظ</button></div>';\n  document.getElementById('app').innerHTML = h;\n}\nfunction saveSiloForm() {\n  var f = siloForm, t = Number(String(f.tons).replace(',', '.'));\n  if (!f.silo) return toast('اكتب رقم السايلو');\n  if (isNaN(t) || String(f.tons).trim() === '' || t < 0) return toast('اكتب الكمية بالطن');\n  if (f.kind === 'استلام' && (!t || !f.source)) return toast('اكتب الكمية والمصنع');\n  f.tons = t; S.siloQ = S.siloQ || []; S.siloQ.push(f);\n  // تحديث محلي سريع لحد ما السيرفر يرد\n  var st = (S.siloSt = S.siloSt || []).filter(function (x) { return String(x.silo) === String(f.silo); })[0];\n  if (!st) { st = { silo: f.silo, kg: 400, layers: [] }; S.siloSt.push(st); }\n  S.siloLock = Date.now();\n  if (f.kind === 'جرد') { var l0 = st.layers[st.layers.length - 1] || {}; st.layers = t ? [{ type: f.type || l0.type || '', source: f.source || l0.source || '', tons: t }] : []; st.total = t; }\n  if (f.kind === 'استلام') { var l = st.layers[st.layers.length - 1]; if (l && l.type === f.type && l.source === f.source) l.tons += t; else st.layers.push({ type: f.type, source: f.source, tons: t }); }\n  if (f.kind === 'استلام') st.total = Math.round(((+st.total || 0) + t) * 10) / 10;\n  save(); siloForm = null; renderSilo(); syncSilo(false);\n  toast(navigator.onLine ? '⏳ بيتحفظ… سايلو ' + f.silo + ' = ' + (f.kind === 'جرد' ? t : st.total) + ' طن' : '📴 اتحفظ — هيتبعت أول ما النت يرجع');\n}\n\n// ===================== المشرف: خروج العربيات =====================\nvar supForm = null;\nfunction syncDispatch(force) {\n  var pend = S.disp.filter(function (d) { return !d.synced; });\n  if (!pend.length && !force && Date.now() - (S.lastDispPull || 0) < 3 * 60000) return;   // كل 3 دقايق نجيب التنبيهات\n  S.lastDispPull = Date.now();\n  syncing = true;\n  api({ action: 'dispatch', code: S.code, items: pend }).then(function (res) {\n    syncing = false;\n    if (S.disp.some(function (d) { return !d.synced && pend.indexOf(d) < 0; })) setTimeout(function () { syncDispatch(false); }, 300);\n    if (res && res.ok) { pend.forEach(function (d) { d.synced = true; }); if (res.dups && res.dups.length) { var dd = pend.filter(function (d) { return res.dups.some(function (x) { return x.indexOf((d.truck || '') + ' ' + (d.exit || '')) === 0; }); }).map(function (d) { return d.id; }); S.disp = S.disp.filter(function (d) { return dd.indexOf(d.id) < 0; }); alert('⚠️ متسجلة قبل كده — مااتضافتش تاني:\\n' + res.dups.join('\\n')); } S.dispToday = res.today || []; S.nodisp = res.nodisp || []; S.divq = res.divq || []; if (res.shiftInfo) S.shiftInfo = res.shiftInfo; if (res.silos) setSilos(res.silos); if (res.admix) S.admix = res.admix; if (res.admTypes) S.admTypes = res.admTypes; if (res.siloWarn) S.siloWarn = res.siloWarn; if (res.clients) S.clients = res.clients; if (res.sites) S.sites = res.sites; if (res.lists) S.lists = res.lists; if (res.techs) S.techs = res.techs; if (res.plantUrl) S.plantUrl = res.plantUrl; save(); setNet(); bg(function () { if (!supForm && view !== 'pours' && view !== 'pour') render(); }); }\n    else toast('⚠️ ' + ((res && res.error) || 'مشكلة في الإرسال'));\n  }).catch(function () { syncing = false; setNet(); });\n}\nfunction renderSup() {\n  if (supForm) return renderSupForm();\n  var h = '<div style=\"padding:10px\" class=\"g2\"><button class=\"btn g big\" onclick=\"newDispatch()\">🚚 خروج عربية جديدة</button><button class=\"btn big\" onclick=\"showPours(\\'\\', \\'\\')\">🏗 الصبات في المواقع</button></div>' +\n    '<div style=\"padding:0 10px\" class=\"g3\"><button class=\"btn l\" onclick=\"openProd()\">🧪 الخلطات QC-F-25</button><button class=\"btn l\" onclick=\"openSilo()\">🏭 المخزون والجرد</button><button class=\"btn l\" onclick=\"openProdRep()\">📊 الإنتاجية</button></div>' + siloCards(true);\n  if (S.mgr) h = mgrBar() + h;\n  var srv = {}; S.dispToday.forEach(function (d) { srv[d.id] = d; });\n  var nd = (S.nodisp || []).filter(function (e) { return !S.disp.some(function (x) { return !x.synced && x.truck === e.truck && x.exit === e.exit; }); });\n  if (nd.length) h = '<div class=\"card\" style=\"border:2px solid #e67e22;background:#fff8ef\"><b>⚠️ عربيات الفني سجّلها ومش متسجلة في خروج المحطة (مش محسوبة في الإنتاجية):</b>' + nd.map(function (e, i) {\n    return '<div style=\"padding:6px 0;border-bottom:1px solid #f3d9b5\"><b>' + esc(e.truck) + ' خروج ' + esc(e.exit) + '</b> · ' + esc(e.client) + (e.site ? ' — ' + esc(e.site) : '') + (e.qty ? ' · ' + esc(e.qty) + ' م³' : '') +\n      '<br><span class=\"muted\">الفني: ' + esc(e.tech || '') + ' · صبة #' + esc(e.sid) + ' · ' + esc(e.date || '') + '</span>' +\n      '<div style=\"margin-top:6px\"><button class=\"btn g\" onclick=\"nodAdd(' + i + ')\">➕ سجّل خروجها</button></div></div>';\n  }).join('') + '<div class=\"muted\" style=\"margin-top:4px\">لو رقم العربية أو الوقت غلط عند الفني، كلّمه يصحّحه وهتختفي من هنا.</div></div>' + h;\n  var dq = S.divq || [];\n  if (dq.length) h = '<div class=\"card\" style=\"border:2px solid #8e44ad;background:#faf5fd\"><b>🔀 طلبات تحويل محتاجة موافقتك:</b>' + dq.map(function (e, i) {\n    return '<div style=\"padding:6px 0;border-bottom:1px solid #e3d3ee\"><b>' + esc(e.truck) + ' خروج ' + esc(e.exit) + '</b> · ' + esc(e.qty || '') + ' م³<br>من «' + esc(e.from) + '» ← <b>«' + esc(e.to) + '»</b>' + (e.toSite ? ' — ' + esc(e.toSite) : '') + (e.at2 ? ' الساعة ' + esc(e.at2) : '') +\n      (e.note ? '<br><span class=\"muted\">' + esc(e.note) + '</span>' : '') + '<br><span class=\"muted\">الفني: ' + esc(e.tech || '') + ' · صبة #' + esc(e.sid) + '</span>' +\n      '<div class=\"g2\" style=\"margin-top:6px\"><button class=\"btn g\" onclick=\"divOk(' + i + ',1)\">✅ وافق</button><button class=\"btn l\" onclick=\"divOk(' + i + ',0)\">❌ رفض</button></div></div>';\n  }).join('') + '<div class=\"muted\" style=\"margin-top:4px\">لحد ما توافق، الإنتاجية حاسبة العربية على العميل الأصلي.</div></div>' + h;\n  var wr = S.dispToday.filter(function (d) { return d.wrong; });\n  if (wr.length) h = '<div class=\"card\" style=\"border:2px solid #c0392b;background:#fff5f5\">' + wr.map(function (d) {\n    var w = d.wrong;\n    return '<div style=\"padding:6px 0;border-bottom:1px solid #f1c6c6\"><b>⚠️ ' + esc(d.truck) + ' خروج ' + esc(d.exit) + '</b> اتسجلت في المحطة لـ «' + esc(d.client) + '»' +\n      '<br>بس الفني <b>' + esc(w.tech || '') + '</b> سجّلها <b>وصلت عنده في «' + esc(w.client) + '»</b> (صبة #' + esc(w.sid) + ')' + (d.by ? '<br><span class=\"muted\">خرّجها: ' + esc(d.by) + '</span>' : '') +\n      '<div class=\"g2\" style=\"margin-top:6px\"><button class=\"btn g\" onclick=\"fixWc(\\'' + d.id + '\\',1)\">✅ صحّح لـ ' + esc(w.client) + '</button><button class=\"btn l\" onclick=\"fixWc(\\'' + d.id + '\\',0)\">❌ لأ، الخروج صح</button></div></div>';\n  }).join('') + '</div>' + h;\n  var si = S.shiftInfo || {}, sl = (si.shifts && si.shifts.length ? si.shifts : si.last || []);\n  if (shEdit) {\n    var mo = sl.filter(function (t) { return t < '12:00'; })[0] || '', ev = sl.filter(function (t) { return t >= '12:00'; })[0] || '';\n    h = '<div class=\"card\" style=\"border:2px solid #1f4e78\"><h3>⏰ مواعيد تسليم الوردية النهارده</h3>' +\n      '<div class=\"g2\"><div class=\"tm\"><label>🌅 الوردية الصباحية</label><input id=\"shM\" type=\"text\" inputmode=\"numeric\" maxlength=\"5\" placeholder=\"--:--\" data-t autocomplete=\"off\" value=\"' + esc(mo) + '\"></div>' +\n      '<div class=\"tm\"><label>🌙 الوردية المسائية</label><input id=\"shE\" type=\"text\" inputmode=\"numeric\" maxlength=\"5\" placeholder=\"--:--\" data-t autocomplete=\"off\" value=\"' + esc(ev) + '\"></div></div>' +\n      '<p class=\"muted\" style=\"font-size:13px\">قبل كل معاد بـ 45 دقيقة وبربع ساعة السيستم بيراجع إن كل عربية خرجت متسجلة في السايت شيت. التأكيد صالح 24 ساعة.</p>' +\n      '<div class=\"g2\"><button class=\"btn g\" onclick=\"saveShifts()\">✅ تأكيد</button><button class=\"btn l\" onclick=\"shEdit=false;render()\">إلغاء</button></div></div>' + h;\n  } else h = '<div style=\"padding:6px 10px\"><button class=\"btn ' + (si.confirmed ? 'l' : 'r') + '\" onclick=\"setShifts()\">' + (si.confirmed ?\n    '⏰ تسليم الوردية النهارده: 🌅 ' + esc((si.shifts || []).filter(function (t) { return t < '12:00'; })[0] || '—') + ' · 🌙 ' + esc((si.shifts || []).filter(function (t) { return t >= '12:00'; })[0] || '—') + ' <span style=\"font-size:12px\">✅ ' + esc(si.by || '') + ' ' + esc(si.at || '') + '</span>' :\n    '⏰ أكّد مواعيد تسليم الوردية النهارده') + '</button></div>' + h;\n  var today = new Date().toDateString();\n  var list = S.disp.filter(function (d) { return new Date(d.ts).toDateString() === today; }).slice().reverse();\n  h += '<div class=\"card list\" style=\"padding:0\">' + (list.map(function (d) {\n    var sv = srv[d.id] || {}, st = d.cancelled ? '<span class=\"st p\">ملغية</span>' : !d.synced ? '<span class=\"st p\">⏳ مستنية نت</span>' :\n      (sv.status === 'بدون فني' || d.notech) ? '<span class=\"st p\">🚫 بدون فني · ' + esc(d.method || 'مزراب') + (d.pump ? ' ' + esc(d.pump) : '') + '</span>' :\n      sv.status === 'عطلانة' ? '<span class=\"st p\">🛠 عطلانة</span>' :\n      sv.status === 'وصلت' ? '<span class=\"st f\">✅ وصلت ' + esc(sv.arrival || '') + '</span>' : '<span class=\"st s\">🚚 في الطريق</span>';\n    return '<div class=\"it\" onclick=\"editDispatch(\\'' + d.id + '\\')\"><div><b>' + esc(d.truck) + ' ← ' + esc(d.client) + '</b><br><span class=\"muted\">خرجت ' + esc(d.exit) + ' · ' + esc(d.qty_m3 || '') + ' م³' + (d.exit_slump ? ' · هبوط ' + esc(d.exit_slump) : '') + ' · ' + esc(d.driver || '') + '</span></div>' + st + '</div>';\n  }).join('') || '<p class=\"center muted\" style=\"padding:20px\">مفيش عربيات خرجت النهارده</p>') + '</div>';\n  h += '<div style=\"padding:10px\" class=\"g2\"><button class=\"btn l\" onclick=\"syncDispatch(true);toast(\\'⏳ بيحدّث…\\')\">🔄 تحديث</button>' +\n    (S.plantUrl ? '<a class=\"btn l\" style=\"text-align:center;text-decoration:none\" target=\"_blank\" href=\"' + esc(S.plantUrl) + '\">🖨 شيت النهارده</a>' : '<span></span>') + '</div>' +\n    '<div class=\"g2\" style=\"padding:6px 10px 0\">' + xlsxBtn('plant', '', 'Excel شيت المحطة') + xlsxBtn('day', '', 'كل تقارير النهارده') + '</div><p class=\"center muted\"><a href=\"#\" onclick=\"logout();return false\">خروج</a></p>';\n  document.getElementById('app').innerHTML = h;\n}\nvar archDate = '', archQ = '';\nfunction showPours(dt, q) {\n  if (dt !== undefined) archDate = dt; if (q !== undefined) archQ = q;\n  if (!S.mgr) archDate = '';\n  if (!navigator.onLine) return toast('محتاج نت');\n  toast('⏳ بيجيب الصبات…');\n  api(archDate ? { action: 'mgrpours', code: S.code, date: archDate, q: archQ } : { action: 'pours', code: S.code }).then(function (r) {\n    if (!r.ok) return toast('❌ ' + (r.error || ''));\n    var list = r.pours || [];\n    var arch = S.mgr ? '<div class=\"g2\" style=\"margin-top:6px\"><div><label>📅 أرشيف — صبات يوم</label><input type=\"date\" value=\"' + esc(archDate) + '\" onchange=\"showPours(this.value)\"></div>' +\n      '<div><label>🔎 عميل / موقع / عنصر</label><input id=\"archQ\" value=\"' + esc(archQ) + '\" onchange=\"showPours(archDate || today(), this.value)\" placeholder=\"مثلاً كراشينج\"></div></div>' +\n      (archDate ? '<button class=\"btn l mini\" style=\"margin-top:6px\" onclick=\"showPours(\\'\\', \\'\\')\">↩ رجوع للصبات الحالية</button>' : '') +\n      '<div style=\"margin-top:6px\">' + xlsxBtn('day', archDate || today(), 'كل تقارير يوم ' + (archDate || today()) + ' Excel') + '</div>' : '';\n    var h = '<div class=\"card\"><h3>🏗 ' + (archDate ? 'صبات يوم ' + esc(archDate) + (archQ ? ' — «' + esc(archQ) + '»' : '') : 'الصبات (المفتوحة + اللي خلصت آخر يوم ونص)') + '</h3>' + arch + (list.length ? '' : '<p class=\"muted\">مفيش صبات</p>') + '</div><div class=\"card list\" style=\"padding:0\">' +\n      list.map(function (o) {\n        var st = o.done ? '<span class=\"st f\">✅ خلصت</span>' : o.stale ? '<span class=\"st p\" style=\"background:#fdecea;color:#c0392b\">📅 مفتوحة من ' + esc(o.date) + '</span>' : '<span class=\"st s\">🟢 شغالة</span>';\n        var al = (o.reds ? '<span class=\"badge\">🔴 ' + o.reds + '</span> ' : '') + (o.yellows ? '<span class=\"badge y\">🟡 ' + o.yellows + '</span>' : '');\n        return '<div class=\"it\" onclick=\"viewPour(' + o.sid + ')\"><div><b>' + esc(o.client) + (o.site ? ' — ' + esc(o.site) : '') + '</b> ' + al +\n          '<br><span class=\"muted\">' + esc(o.element) + ' · ' + esc(o.owner) + ' · ' + o.trucks + ' عربية · ' + o.qty + (o.required ? ' من ' + esc(o.required) : '') + ' م³' +\n          (o.now ? '<br>🚛 ' + esc(o.now) : '') + '</span></div>' + st + '</div>';\n      }).join('') + '</div><div style=\"padding:10px\" class=\"g2\"><button class=\"btn l\" onclick=\"showPours()\">🔄 تحديث</button><button class=\"btn l\" onclick=\"supForm=null;view=\\'home\\';render()\">رجوع</button></div>';\n    view = 'pours'; document.getElementById('app').innerHTML = h; window.scrollTo(0, 0);\n  }).catch(function () { toast('❌ مقدرتش أوصل للسيرفر'); });\n}\nfunction viewPour(sid) {\n  toast('⏳ …');\n  api({ action: 'pour', code: S.code, sid: sid }).then(function (r) {\n    if (!r.ok) return toast('❌ ' + (r.error || ''));\n    var d = r.data || {}, hd = d.header || {}, rows = d.rows || [], ev = d.events || [];\n    var h = '<div class=\"card\"><h3>' + esc(hd.client) + (hd.site ? ' — ' + esc(hd.site) : '') + '</h3><div class=\"muted\">' + esc(hd.element || '') + ' · ' +\n      esc(hd.grade_strength || '') + (hd.cement_content ? '/' + esc(hd.cement_content) : '') + ' · ' + esc(hd.date || '') + ' · الفني: ' + esc(r.owner) + '</div></div>';\n    if ((r.alerts || []).length) h += '<div class=\"alert y\">' + r.alerts.map(esc).join('<br>') + '</div>';\n    h += '<div class=\"card\" style=\"padding:6px;overflow-x:auto\"><table style=\"width:100%;border-collapse:collapse;font-size:14px;text-align:center\">' +\n      '<tr style=\"background:#eef1f4\"><th>#</th><th>عربية</th><th>م³</th><th>خروج</th><th>وصول</th><th>بداية</th><th>نهاية</th><th>هبوط</th><th>إضافة</th></tr>';\n    rows.forEach(function (x, i) {\n      h += '<tr style=\"border-top:1px solid #ddd' + (x.diverted ? ';color:#999' : '') + '\"><td>' + (i + 1) + '</td><td><b>' + esc(x.truck || '') + '</b>' + (lateMin(x) ? ' <span style=\"color:#c0392b\">⏱</span>' : '') + '</td><td>' + esc(x.qty_m3 || '') + '</td><td>' + esc(x.exit || '') +\n        '</td><td>' + esc(x.arrival || '') + '</td><td>' + esc(x.start || '') + '</td><td>' + esc(x.end || '') + '</td><td>' + esc(x.slump == null ? '' : x.slump) + '</td><td>' + esc(x.additive_l || '') + '</td></tr>';\n      ev.filter(function (e) { return +e.after_row === i + 1; }).forEach(function (e) {\n        h += '<tr><td colspan=\"9\" style=\"text-align:right;background:#fff8d6;font-size:13px\">★ ' + esc(e.type_ar || '') + ' ' + esc(e.text || '') + '</td></tr>';\n      });\n    });\n    h += '</table></div>';\n    if (r.printUrl) h += '<div style=\"padding:0 10px\"><a class=\"btn l\" style=\"display:block;text-align:center;text-decoration:none\" target=\"_blank\" href=\"' + esc(r.printUrl) + '\">🖨 السايت شيت</a></div>';\n    h += '<div style=\"padding:6px 10px 0\">' + xlsxBtn('site', sid, 'Excel السايت شيت') + '</div>';\n    if (S.mgr) { splitData = d; h += '<div style=\"padding:0 10px 6px\"><button class=\"btn l\" onclick=\"mgrSplit(' + sid + ')\">✂️ عربيات لعميل تاني ← شيت جديد</button></div>'; }\n    if (S.mgr) h += '<div style=\"padding:0 10px\" class=\"g2\"><button class=\"btn g\" onclick=\"mgrOpenPour(' + sid + ')\">👁 افتحها زي الفني / عدّل</button>' +\n      (d.qa ? '<span class=\"st f\" style=\"text-align:center;padding:10px\">✅ معتمدة — ' + esc(d.qa.name) + '</span>' : r.status === 'مأكد' ? '<button class=\"btn\" onclick=\"mgrApprove(' + sid + ')\">✅ اعتماد</button>' : '<button class=\"btn r\" onclick=\"mgrClose(' + sid + ')\">🔒 قفل الصبة (خلصت)</button>') + '</div>' +\n      ((d.edits || []).length ? '<div class=\"card\"><b>✏️ تعديلات المدير:</b><br>' + d.edits.map(function (e) { return '<span class=\"muted\">' + esc(e.at) + ' — ' + esc(e.by) + ': ' + esc(e.what) + '</span>'; }).join('<br>') + '</div>' : '');\n    h += '<div style=\"padding:10px\" class=\"g2\"><button class=\"btn l\" onclick=\"viewPour(' + sid + ')\">🔄 تحديث</button><button class=\"btn l\" onclick=\"showPours()\">رجوع</button></div>';\n    view = 'pour'; document.getElementById('app').innerHTML = h; window.scrollTo(0, 0);\n  }).catch(function () { toast('❌ مقدرتش أوصل للسيرفر'); });\n}\nfunction nodAdd(i) {\n  var nd = (S.nodisp || []).filter(function (e) { return !S.disp.some(function (x) { return !x.synced && x.truck === e.truck && x.exit === e.exit; }); }), e = nd[i]; if (!e) return;\n  newDispatch();\n  supForm.date = e.date || supForm.date; supForm.exit = e.exit; supForm.client = e.client; supForm.site = e.site; supForm.truck = e.truck; if (e.qty) supForm.qty_m3 = e.qty;\n  var mm = (S.mixes || []).filter(function (m) { return +m.grade === +e.g && (!e.c || +m.cement === +e.c); })[0];   // من جهد/محتوى الصبة\n  supForm.grade = mm ? mm.code : (usualMix(e.client, e.site) || supForm.grade);\n  render(); toast('اتملت من السايت شيت — راجع الخلطة والكمية واحفظ');\n}\nfunction newDispatch() {\n  var last = S.disp[S.disp.length - 1] || {};\n  supForm = { id: uid(), ts: Date.now(), date: today(), exit: nowHM(), client: last.client || '', site: last.site || '', silo: last.silo || '', grade: usualMix(last.client, last.site) || last.grade || '', qty_m3: last.qty_m3 || 9, truck: '', driver: '', ticket: '', exit_slump: '', temp: '', samples: '', site_tech: last.site_tech || '', sup_note: '' };\n  render();\n}\nvar shEdit = false;\nfunction setShifts() { shEdit = true; render(); window.scrollTo(0, 0); }\nfunction saveShifts() {\n  var m = fixT(document.getElementById('shM').value), e = fixT(document.getElementById('shE').value);\n  if (m === null || e === null) return alert('الوقت غلط — اكتبه 4 أرقام، مثلاً 0800 و 2000');\n  if (!m || !e) return alert('اكتب ميعاد الورديتين');\n  if (m >= '12:00') return alert('🌅 الصباحية لازم تبقى قبل 12 الضهر (كتبت ' + m + ')');\n  if (e < '12:00') return alert('🌙 المسائية لازم تبقى بعد 12 الضهر — اكتبها 24 ساعة، مثلاً 20:00 مش 8:00');\n  if (!navigator.onLine) return toast('محتاج نت');\n  api({ action: 'shifts', code: S.code, set: m + ' ' + e }).then(function (r) {\n    if (!r || !r.ok) return toast('❌ ' + ((r && r.error) || ''));\n    S.shiftInfo = r; shEdit = false; save(); render(); toast('✅ اتأكدت: الصباحية ' + m + ' · المسائية ' + e);\n  }).catch(function () { toast('مشكلة في النت'); });\n}\nfunction divOk(i, ok) {\n  var e = (S.divq || [])[i]; if (!e) return;\n  var why = '';\n  if (ok) { if (!confirm(e.truck + ' (خروج ' + e.exit + ') هتتحسب على «' + e.to + '» بدل «' + e.from + '». موافق؟')) return; }\n  else { why = prompt('سبب الرفض (هيوصل للفني):', ''); if (why === null) return; }\n  if (!navigator.onLine) return toast('محتاج نت');\n  toast('⏳ …');\n  api({ action: 'divok', code: S.code, key: e.key, ok: !!ok, why: why }).then(function (r) {\n    if (!r || !r.ok) return toast('❌ ' + ((r && r.error) || 'مشكلة'));\n    if (ok) S.disp.forEach(function (x) { if (x.id === e.key) { x.client = e.to; if (e.toSite) x.site = e.toSite; } });\n    S.dispToday = r.today || S.dispToday; S.divq = r.divq || []; save(); toast(ok ? '✅ اتحولت' : '❌ اترفض واتبلّغ الفني'); render();\n  }).catch(function () { toast('مشكلة في النت'); });\n}\nfunction fixWc(id, fix) {\n  var d = S.dispToday.filter(function (x) { return x.id === id; })[0]; if (!d || !d.wrong) return;\n  if (!confirm(fix ? 'تغيّر عميل ' + d.truck + ' (خروج ' + d.exit + ') من «' + d.client + '» لـ «' + d.wrong.client + '»؟' : 'متأكد إن ' + d.truck + ' راحت «' + d.client + '»؟\\nهيتبعت للمدير إن سطر الفني ' + (d.wrong.tech || '') + ' غلط.')) return;\n  if (!navigator.onLine) return toast('محتاج نت');\n  toast('⏳ بيعدّل…');\n  api({ action: 'wcfix', code: S.code, id: id, fix: !!fix }).then(function (r) {\n    if (!r || !r.ok) return toast('❌ ' + ((r && r.error) || 'مشكلة'));\n    if (fix) S.disp.forEach(function (x) { if (x.id === id) x.client = d.wrong.client; });\n    S.dispToday = r.today || S.dispToday; save(); toast(fix ? '✅ اتصححت' : '✔ اتبلّغ المدير'); bg(function () { if (!supForm && view === 'home') render(); });\n  }).catch(function () { toast('مشكلة في النت'); });\n}\nfunction editDispatch(id) { var d = S.disp.filter(function (x) { return x.id === id; })[0]; if (d) { supForm = JSON.parse(JSON.stringify(d)); render(); } }\nfunction sf(k, v) { supForm[k] = v; }\nfunction renderSupForm() {\n  var f = supForm, isEdit = S.disp.some(function (x) { return x.id === f.id; });\n  function inp(k, lab, attrs) { return '<div><label>' + lab + '</label><input value=\"' + esc(f[k]) + '\" oninput=\"sf(\\'' + k + '\\',this.value)\" ' + (attrs || '') + '></div>'; }\n  var opts = S.clients.map(function (c) { return '<option value=\"' + esc(c) + '\">'; }).join('');\n  document.getElementById('app').innerHTML = '<div class=\"card\"><h3>🚚 خروج عربية</h3>' +\n    clientSelects(f.client, f.site, 'pickSup') + pourModeBox(f) +\n    '<div class=\"g2\" style=\"margin-top:8px\">' + supSel('truck', 'رقم العربية', L('trucks')) + supSel('driver', 'السائق', L('drivers')) +\n    inp('qty_m3', 'الكمية م³', 'inputmode=\"decimal\"') + inp('exit_slump', 'معدل الهبوط', 'inputmode=\"decimal\"') +\n    inp('temp', 'الحرارة', 'inputmode=\"decimal\"') + inp('samples', 'عدد العينات', 'inputmode=\"numeric\"') +\n    (f.notech ? '<div></div>' : '<div><label>فني الموقع</label><input list=\"techs\" value=\"' + esc(f.site_tech) + '\" oninput=\"sf(\\'site_tech\\',this.value)\"><datalist id=\"techs\">' + (S.techs || []).map(function (t) { return '<option value=\"' + esc(t) + '\">'; }).join('') + '</datalist></div>') +\n    '<div><label>وقت الخروج</label><input type=\"text\" inputmode=\"numeric\" maxlength=\"5\" placeholder=\"--:--\" data-t autocomplete=\"off\" value=\"' + esc(f.exit) + '\" onchange=\"sf(\\'exit\\',this.value)\"></div>' +\n    '<div style=\"grid-column:1/-1\">' + supSel('grade', 'الجهد / المحتوى', (S.mixes || []).map(function (m) { return m.code; }), mixLab) +\n    (f.grade && mixBy(String(f.grade)) ? '<div style=\"margin-top:4px;padding:6px 10px;border-radius:8px;background:#fdf2e9;font-weight:bold;font-size:1.15em;text-align:center\">العربية دي: جهد ' + esc(mixBy(String(f.grade)).grade) + ' / محتوى ' + esc(mixBy(String(f.grade)).cement) + '</div>' : '') + '</div>' +\n    inp('ticket', 'رقم البون', 'inputmode=\"numeric\"') +\n    '<div><label>السايلو</label><input list=\"silosD\" value=\"' + esc(f.silo || '') + '\" onchange=\"sf(\\'silo\\',this.value.trim());renderSupForm()\"><datalist id=\"silosD\">' + (S.siloSt || []).map(function (x) { return '<option value=\"' + esc(x.silo) + '\">'; }).join('') + '</datalist></div><div></div></div>' +\n    dispSiloNote(f) + admFields(f) +\n    inp('sup_note', 'ملاحظات') + (isEdit ? '<p class=\"center\"><a href=\"#\" style=\"color:#c0392b\" onclick=\"cancelDispatch();return false\">إلغاء العربية دي (اتسجلت بالغلط)</a></p>' : '') + '</div>' +\n    '<div class=\"bar\"><button class=\"btn l\" style=\"width:30%\" onclick=\"supForm=null;render()\">رجوع</button>' +\n    (isEdit ? '<button class=\"btn l\" style=\"width:30%\" onclick=\"markBroken()\">🛠 عطلت</button>' : '') +\n    '<button class=\"btn g\" onclick=\"saveDispatch()\">✅ ' + (isEdit ? 'حفظ' : 'خرجت') + '</button></div>';\n}\n\n\n/* الصب بفني (السايت شيت) ولا بدون فني (مزراب / مضخة) — العربية اللي بدون فني مش بتروح للفني */\nfunction pourModeBox(f) {\n  var b = function (v, t) { return '<button class=\"btn ' + (!!f.notech === v ? (v ? 'y' : 'g') : 'l') + '\" onclick=\"setMode(' + v + ')\">' + t + '</button>'; };\n  var h = '<div style=\"margin-top:8px\"><label>الصب</label><div class=\"g2\">' + b(false, '👷 بفني (سايت شيت)') + b(true, '🚫 بدون فني') + '</div>';\n  if (f.notech) {\n    var m = f.method || 'مزراب';\n    h += '<div class=\"g2\" style=\"margin-top:6px\"><div><label>طريقة الصب</label><select onchange=\"sf(\\'method\\',this.value);renderSupForm()\"><option' + (m === 'مزراب' ? ' selected' : '') + '>مزراب</option><option' + (m === 'مضخة' ? ' selected' : '') + '>مضخة</option></select></div>' +\n      (m === 'مضخة' ? supSel('pump', 'المضخة', L('pumps')) : '<div></div>') + '</div><p class=\"muted\" style=\"margin:4px 0\">العربية دي مش هتظهر لأي فني ومش هيتعملها سايت شيت.</p>';\n  }\n  return h + '</div>';\n}\nfunction setMode(v) {\n  supForm.notech = v; if (v) { supForm.method = supForm.method || 'مزراب'; supForm.site_tech = ''; }\n  S.modeMem = S.modeMem || {}; if (supForm.client) S.modeMem[supForm.client + '|' + (supForm.site || '')] = { notech: v, method: supForm.method, pump: supForm.pump };\n  var y = window.scrollY; renderSupForm(); window.scrollTo(0, y);\n}\nfunction supSel(k, lab, opts, labf) {\n  var v = supForm[k] == null ? '' : String(supForm[k]), o = opts.slice(); if (v && o.indexOf(v) < 0) o.unshift(v);\n  return '<div><label>' + lab + '</label><select data-lab=\"' + esc(lab) + '\" onchange=\"supPick(\\'' + k + '\\',this)\"><option value=\"\">— اختار —</option>' +\n    o.map(function (x) { return '<option value=\"' + esc(x) + '\"' + (x === v ? ' selected' : '') + '>' + esc(labf ? labf(x) : x) + '</option>'; }).join('') + '<option value=\"__o\">✏️ حاجة مش في القايمة…</option></select></div>';\n}\nfunction supPick(k, el) {\n  var v = el.value;\n  if (v === '__o') { v = prompt(el.getAttribute('data-lab') || ''); if (v === null) return renderSupForm(); v = v.trim(); }\n  supForm[k] = v; if (k === 'grade') admAuto(supForm, true);\n  if (k === 'truck') { var dl = lastDriver(v); if (dl) supForm.driver = dl; }\n  var y = window.scrollY; renderSupForm(); window.scrollTo(0, y);\n}\nfunction saveDispatch() {\n  var f = supForm;\n  if (!f.client || !f.truck) return toast('اختار العميل واكتب رقم العربية');\n  f.qty_m3 = Number(String(f.qty_m3).replace(',', '.')) || f.qty_m3;\n  if (f.samples !== '' && f.samples != null) f.samples = Number(String(f.samples).replace(/[^0-9]/g, '')) || f.samples;\n  if (f.exit_slump !== '' && f.exit_slump != null) f.exit_slump = Number(String(f.exit_slump).replace(',', '.')) || f.exit_slump;\n  if (f.sadm_l !== '' && f.sadm_l != null) f.sadm_l = Number(String(f.sadm_l).replace(',', '.')) || '';\n  if (f.sadm_l && !f.sadm_t) return toast('اختار نوع إضافة الموقع');\n  if (f.notech && f.method === 'مضخة' && !f.pump) return toast('اختار المضخة');\n  if (!f.grade) return toast('اختار الخلطة');\n  var um = usualMix(f.client, f.site, f.id);\n  if (um && String(f.grade) !== um && !f.mixOk && !confirm('⚠️ ' + f.client + ' آخر مرة خد خلطة ' + mixLab(um) + '\\nوانت مختار ' + mixLab(f.grade) + '\\n\\nمتأكد إن العربية دي اتعبّت ' + mixLab(f.grade) + '؟')) return;\n  if (um && String(f.grade) !== um) f.mixOk = 1;\n  if (!S.disp.some(function (x) { return x.id === f.id; }) && !f.cancelled && f.exit) {\n    var tn = String(f.truck).replace(/\\s/g, '').toUpperCase(), absM = function (d) { var m = hm2m(d.exit), t = Date.parse((d.date || today()) + 'T00:00:00Z'); return m === null || isNaN(t) ? null : t / 60000 + m; }, fe = absM(f);\n    var dupD = (S.dispToday || []).concat(S.disp || []).filter(function (x) { return x.id !== f.id && !x.cancelled && x.status !== 'ملغية' && String(x.truck || '').replace(/\\s/g, '').toUpperCase() === tn && x.exit && fe !== null && absM(x) !== null && Math.abs(absM(x) - fe) <= 15; })[0];\n    if (dupD) return alert('⚠️ العربية ' + f.truck + ' متسجلة خروجها ' + (dupD.date && dupD.date !== f.date ? dupD.date.slice(5).split('-').reverse().join('/') + ' ' : '') + dupD.exit + (dupD.by ? ' (' + dupD.by + ')' : '') + '\\nمش هتتسجل مرتين. لو عايز تعدّل بياناتها افتحها من القايمة.');\n  }\n  if (f.client) { S.modeMem = S.modeMem || {}; S.modeMem[f.client + '|' + (f.site || '')] = { notech: !!f.notech, method: f.method, pump: f.pump }; }\n  f.synced = false;\n  var i = S.disp.map(function (x) { return x.id; }).indexOf(f.id);\n  if (i >= 0) S.disp[i] = f; else S.disp.push(f);\n  S.disp = S.disp.filter(function (d) { return Date.now() - d.ts < 3 * 86400000 || !d.synced; });\n  save(); supForm = null; render(); syncAll(true);\n  toast(navigator.onLine ? '✅ اتبعتت' : '📴 اتحفظت — هتتبعت أول ما النت يرجع');\n}\nfunction markBroken() {\n  noteEd('إيه اللي حصل؟ (عطل / غرزت / مكانها فين)', '', function (n) {\n  supForm.breakdown = n.trim() || 'عطلت/غرزت'; saveDispatch(); });\n}\nfunction cancelDispatch() { if (!confirm('تلغي العربية دي؟')) return; supForm.cancelled = true; saveDispatch(); }\n\n// ===================== الإمضاء والإنهاء =====================\nvar cv, cx, drawing = false, hasInk = false;\nfunction openSig() {\n  var d = cur.data;\n  if (!d.rows.length) return toast('مفيش عربيات');\n  var open = d.rows.filter(function (r) { return !r.diverted && !r.end; }).length;\n  if (open && !confirm(open + ' عربية لسه ملهاش وقت نهاية. تكمّل الإنهاء؟')) return;\n  var f = d.footer = d.footer || {};\n  var needP = d.events.length || d.rows.some(function (r) { return r.diverted; });\n  document.getElementById('sigFoot').innerHTML = '<div class=\"alert y\" style=\"margin:8px 0\">املا آخر الشيت قبل الإمضاء — بعد الإنهاء مش هينفع يتعدل.</div><div class=\"g2\">' +\n    '<div><label>استخدام الهزاز *</label><select id=\"fVib\" data-p=\"footer.vibrator\" onchange=\"setP(this)\">' +\n    [['', '— اختار —'], ['done', 'تم'], ['not_done', 'لم يتم'], ['poor', 'ليس بصورة جيدة'], ['other', 'أخرى']].map(function (o) { return '<option value=\"' + o[0] + '\"' + ((f.vibrator || '') === o[0] ? ' selected' : '') + '>' + o[1] + '</option>'; }).join('') + '</select></div>' +\n    fld('footer.returned_concrete', 'خرسانة راجعة (م³)', f.returned_concrete, 'inputmode=\"decimal\"') + fld('footer.waste_estimate', 'الهالك التقديري', f.waste_estimate) + '</div>' +\n    '<div style=\"margin-top:6px\"><label>أي مشاكل حدثت بالموقع أثناء الصب' + (needP ? ' * (فيه أحداث)' : '') + '</label><textarea id=\"fProb\" rows=\"2\" data-p=\"footer.problems_text\" oninput=\"setP(this)\">' + esc(f.problems_text) + '</textarea></div>';\n  document.getElementById('sigWrap').style.display = 'flex';\n  document.getElementById('sigWho').textContent = 'الفني: ' + S.name + ' — امضي وبعدين «إنهاء وإرسال»';\n  cv = document.getElementById('sig'); cx = cv.getContext('2d'); sigClear();\n}\nfunction sigClose() { document.getElementById('sigWrap').style.display = 'none'; if (cur && view === 'rep') renderReport(); }\nfunction sigClear() { cx.fillStyle = '#fff'; cx.fillRect(0, 0, cv.width, cv.height); cx.lineWidth = 6; cx.lineCap = 'round'; cx.strokeStyle = '#0b3d91'; hasInk = false; }\nfunction pos(ev) { var r = cv.getBoundingClientRect(), t = ev.touches ? ev.touches[0] : ev; return [(t.clientX - r.left) * cv.width / r.width, (t.clientY - r.top) * cv.height / r.height]; }\nfunction sigInit() {\n  var c = document.getElementById('sig');\n  function down(e) { e.preventDefault(); drawing = true; var p = pos(e); cx.beginPath(); cx.moveTo(p[0], p[1]); }\n  function move(e) { if (!drawing) return; e.preventDefault(); var p = pos(e); cx.lineTo(p[0], p[1]); cx.stroke(); hasInk = true; }\n  function up() { drawing = false; }\n  c.addEventListener('mousedown', down); c.addEventListener('mousemove', move); window.addEventListener('mouseup', up);\n  c.addEventListener('touchstart', down, { passive: false }); c.addEventListener('touchmove', move, { passive: false }); c.addEventListener('touchend', up);\n}\n/* اليوم من 12 بالليل لـ 12 بالليل: صبة امبارح بتتقفل، وصبة جديدة بتتفتح بنفس البيانات */\nvar rollTo = null;\n/* صبة من يوم فات = اتفتحت قبل 12 بالليل، وواقفة من 4 ساعات أو أكتر، ومفيش عربية في نص الصب.\n   الصبة اللي بدأت 9 بالليل وشغالة لحد بعد 12 بتكمل عادي على نفس الشيت. */\nfunction isOldDay(r) {\n  if (r && r.mgrSid) return false;\n  if (!(r && !r.final && !r.handedTo && r.data.header.date && r.data.header.date < today() && (r.data.rows || []).length)) return false;\n  if ((r.data.rows || []).some(function (x) { return !x.diverted && x.arrival && !x.end; })) return false;\n  var nm = hm2m(nowHM());\n  var recent = (r.data.rows || []).some(function (x) { return [x.end, x.start, x.arrival].some(function (t) { var m = hm2m(t); return m != null && (nm - m + 1440) % 1440 <= 240; }); });\n  if (recent) return false;   // فيه عربية اتصبت/وصلت آخر 4 ساعات = الصبة شغالة\n  return Date.now() - (r.updatedAt || 0) > 4 * 3600000;\n}\nfunction askRoll() {\n  if (!confirm('📅 اليوم اتغير — الصبة دي بتاريخ ' + cur.data.header.date + '.\\n\\nهنقفل صبة امبارح (تمضي عليها دلوقتي) ونفتح صبة النهارده لنفس العميل والموقع والمضخة.\\n\\nموافق؟')) return;\n  var h = JSON.parse(JSON.stringify(cur.data.header)), id = uid(), now = Date.now();\n  h.date = today(); h.technician = S.name; delete h.qty_required_m3;\n  var g = gradeAt(Math.max(0, cur.data.rows.length - 1)); if (g.gs) h.grade_strength = g.gs; if (g.cc) h.cement_content = g.cc;\n  cur.data.events.forEach(function (e) { if ((e.type === 'pump_move' || e.type === 'element_move') && e.element && !e.client) h.element = e.element; });\n  S.reports[id] = { id: id, created: now, updatedAt: now, data: { header: h, rows: [], events: [{ type: 'other', type_ar: 'ملاحظة', from: null, to: null, after_row: null, text: 'تكملة صبة ' + cur.data.header.date + ' (اليوم الجديد من 12 بالليل)' }], footer: {} } };\n  S.order.push(id); save(); rollTo = id;\n  openSig();\n}\nfunction finish() {\n  var d = cur.data, f = d.footer || {};\n  if (!f.vibrator) { toast('اختار «استخدام الهزاز»'); document.getElementById('fVib').focus(); return; }\n  if ((d.events.length || d.rows.some(function (r) { return r.diverted; })) && !String(f.problems_text || '').trim()) { toast('فيه أحداث (نقل مضخة / وقفة / عربية اتحولت) — اكتب المشاكل'); document.getElementById('fProb').click(); return; }\n  if (!hasInk && !confirm('مفيش إمضاء. تكمّل من غير إمضاء؟')) return;\n  cur.data.header.technician = cur.data.header.technician || S.name;\n  cur.data.closed = true;\n  if (hasInk) { var small = document.createElement('canvas'); small.width = 500; small.height = 200; small.getContext('2d').drawImage(cv, 0, 0, 500, 200); cur.signature = small.toDataURL('image/png'); }\n  cur.final = true; touch(); sigClose();\n  if (rollTo && S.reports[rollTo]) { cur = S.reports[rollTo]; rollTo = null; view = 'rep'; toast('✅ صبة امبارح اتقفلت — كمّل هنا'); }\n  renderReport(); window.scrollTo(0, 0); syncAll(true);\n  toast(navigator.onLine ? '⏳ بيتبعت…' : '📴 اتحفظ — هيتبعت أول ما النت يرجع');\n}\n\n// ===================== حجم الخط =====================\nvar ZOOMS = [1, 1.15, 1.3, 1.5];\nfunction applyZoom() { var z = ZOOMS[S.zoom || 0]; document.body.style.zoom = ''; document.documentElement.style.setProperty('--z', z); document.body.classList.toggle('zbig', z > 1.1); }\nfunction zoomUp() { S.zoom = ((S.zoom || 0) + 1) % ZOOMS.length; save(); applyZoom(); toast('حجم الخط: ' + Math.round(ZOOMS[S.zoom] * 100) + '%'); }\n\n// ===================== تشغيل =====================\napplyZoom();\nsigInit();\nrender();\nsyncAll(true);\nif ('serviceWorker' in navigator) navigator.serviceWorker.register('sw.js').then(function (g) {\n  // تحديث التطبيق في الخلفية (أندرويد بيقرر الوقت، غالباً مرة كل كام ساعة لما يكون فيه نت)\n  try { if (g.periodicSync) navigator.permissions.query({ name: 'periodic-background-sync' }).then(function (p) { if (p.state === 'granted') g.periodicSync.register('update', { minInterval: 6 * 3600000 }).catch(function () {}); }); } catch (x) {}\n}).catch(function () {});\nsetTimeout(function () { obApplyDone(); obRefresh(); }, 1500);\ndocument.addEventListener('visibilitychange', function () { if (!document.hidden) obApplyDone(); });\n// ===== تحديث التطبيق: الموبايل بيسيب التطبيق مفتوح في الخلفية بالنسخة القديمة؛ نشيك على GitHub ونطلّع زرار تحديث =====\nvar APP_V = 'site-sheet-v97', updShown = false;\nfunction checkUpdate() {\n  if (!navigator.onLine || updShown) return;\n  fetch('sw.js?x=' + Date.now(), { cache: 'no-store' }).then(function (r) { return r.text(); }).then(function (t) {\n    var m = t.match(/site-sheet-v\\d+/); if (!m || m[0] === APP_V) return;\n    updShown = true;\n    var b = document.createElement('div');\n    b.id = 'updBar';\n    b.style.cssText = 'position:fixed;left:10px;right:10px;bottom:12px;z-index:9999;background:#1f4e78;color:#fff;padding:12px 14px;border-radius:12px;box-shadow:0 4px 14px rgba(0,0,0,.3);font-weight:bold;text-align:center;cursor:pointer';\n    b.textContent = '📥 فيه تحديث جديد للتطبيق — دوس هنا';\n    b.onclick = function () {\n      b.textContent = '⏳ بيحدّث…'; try { save(); } catch (x) {}\n      var go = function () { location.reload(); };\n      if (navigator.serviceWorker && navigator.serviceWorker.getRegistration) navigator.serviceWorker.getRegistration().then(function (g) { return g && g.update(); }).then(go, go); else go();\n    };\n    document.body.appendChild(b);\n  }).catch(function () {});\n}\nsetTimeout(checkUpdate, 4000); setInterval(checkUpdate, 10 * 60000);\ndocument.addEventListener('visibilitychange', function () { if (!document.hidden) checkUpdate(); });\n</script>\n</body>\n</html>\n"}, "sw.js": {"t": "application/javascript; charset=utf-8", "d": "// يخلي التطبيق يفتح من غير نت. غيّر الرقم ده مع كل نسخة جديدة.\nvar V = 'site-sheet-v97';\nvar FILES = ['./', 'index.html', 'manifest.json', 'icon-192.png', 'icon-512.png'];\nself.addEventListener('install', function (e) { e.waitUntil(caches.open(V).then(function (c) { return c.addAll(FILES); })); self.skipWaiting(); });\nself.addEventListener('activate', function (e) {\n  e.waitUntil(caches.keys().then(function (ks) { return Promise.all(ks.filter(function (k) { return k !== V; }).map(function (k) { return caches.delete(k); })); }));\n  self.clients.claim();\n});\nself.addEventListener('fetch', function (e) {\n  if (e.request.method !== 'GET' || new URL(e.request.url).origin !== location.origin) return;\n  // من الشبكة الأول (علشان التحديثات) ولو مفيش نت من الكاش\n  e.respondWith(fetch(e.request).then(function (r) {\n    var cp = r.clone(); caches.open(V).then(function (c) { c.put(e.request, cp); }); return r;\n  }).catch(function () { return caches.match(e.request, { ignoreSearch: true }).then(function (r) { return r || caches.match('index.html'); }); }));\n});\n// ===== إرسال في الخلفية: أول ما النت يرجع، الموبايل بيصحّي ده حتى لو التطبيق مقفول =====\nfunction idb() {\n  return new Promise(function (ok, no) {\n    var q = indexedDB.open('qc_outbox', 1);\n    q.onupgradeneeded = function () { var db = q.result; if (!db.objectStoreNames.contains('out')) db.createObjectStore('out'); if (!db.objectStoreNames.contains('done')) db.createObjectStore('done'); };\n    q.onsuccess = function () { ok(q.result); }; q.onerror = function () { no(q.error); };\n  });\n}\nfunction req(r) { return new Promise(function (ok, no) { r.onsuccess = function () { ok(r.result); }; r.onerror = function () { no(r.error); }; }); }\nfunction flushOutbox() {\n  return idb().then(function (db) {\n    var st = db.transaction('out').objectStore('out');\n    return Promise.all([req(st.getAllKeys()), req(st.getAll())]).then(function (kv) {\n      var keys = kv[0], vals = kv[1], fail = 0;\n      return keys.reduce(function (p, k, i) {\n        return p.then(function () {\n          var it = vals[i];\n          return fetch(it.url, { method: 'POST', body: it.body }).then(function (r) { return r.json(); }).then(function (res) {\n            if (!res || (!res.ok && !res.handedOver)) { fail++; return; }\n            var tx = db.transaction(['out', 'done'], 'readwrite');\n            tx.objectStore('out').get(k).onsuccess = function (e) { var cur = e.target.result; if (cur && cur.v === it.v) tx.objectStore('out').delete(k); };\n            tx.objectStore('done').put({ v: it.v, ids: it.ids || null, res: { ok: !!res.ok, sid: res.sid, final: res.final, handedOver: res.handedOver, owner: res.owner } }, k);\n            return new Promise(function (ok) { tx.oncomplete = ok; tx.onerror = ok; });\n          }).catch(function () { fail++; });\n        });\n      }, Promise.resolve()).then(function () {\n        db.close();\n        if (!fail) return;\n        // لسه مبعتتش من ربع ساعة أو أكتر: إشعار للفني حتى لو التطبيق مقفول\n        var old = vals.reduce(function (a, x) { return Math.min(a, x.since || x.v || Date.now()); }, Date.now()), min = Math.round((Date.now() - old) / 60000);\n        var p = min >= 15 ? self.registration.showNotification('⚠️ فيه ' + vals.length + ' حاجة متبعتتش للسيرفر', { body: 'من ' + min + ' دقيقة — افتح النت عشان توصل', tag: 'pending', renotify: true }).catch(function () {}) : Promise.resolve();\n        return p.then(function () { throw new Error('retry'); });\n      });\n    });\n  });\n}\nself.addEventListener('sync', function (e) { if (e.tag === 'outbox') e.waitUntil(flushOutbox()); });\nself.addEventListener('periodicsync', function (e) {\n  if (e.tag !== 'update') return;\n  e.waitUntil(caches.open(V).then(function (c) { return Promise.all(FILES.map(function (f) { return fetch(f, { cache: 'no-store' }).then(function (r) { if (r.ok) return c.put(f, r); }).catch(function () {}); })); })\n    .then(function () { return self.registration.update(); }).then(function () { return flushOutbox().catch(function () {}); }));\n});\nself.addEventListener('notificationclick', function (e) {\n  e.notification.close();\n  e.waitUntil(self.clients.matchAll({ type: 'window', includeUncontrolled: true }).then(function (cs) {\n    for (var i = 0; i < cs.length; i++) if ('focus' in cs[i]) return cs[i].focus();\n    return self.clients.openWindow('./');\n  }));\n});\n"}, "manifest.json": {"t": "application/manifest+json; charset=utf-8", "d": "{\n \"name\": \"Ready Mix Management\",\n \"short_name\": \"Ready Mix\",\n \"description\": \"إدارة الخرسانة الجاهزة — من المحطة للموقع\",\n \"id\": \"./\",\n \"start_url\": \"./\",\n \"scope\": \"./\",\n \"display\": \"standalone\",\n \"orientation\": \"portrait\",\n \"dir\": \"rtl\",\n \"lang\": \"ar\",\n \"background_color\": \"#f1f4f8\",\n \"theme_color\": \"#0f3d5e\",\n \"icons\": [\n  {\n   \"src\": \"icon-192.png\",\n   \"sizes\": \"192x192\",\n   \"type\": \"image/png\",\n   \"purpose\": \"any\"\n  },\n  {\n   \"src\": \"icon-512.png\",\n   \"sizes\": \"512x512\",\n   \"type\": \"image/png\",\n   \"purpose\": \"any\"\n  },\n  {\n   \"src\": \"icon-512.png\",\n   \"sizes\": \"512x512\",\n   \"type\": \"image/png\",\n   \"purpose\": \"maskable\"\n  }\n ]\n}"}, "icon-192.png": {"t": "image/png", "b64": 1, "d": "iVBORw0KGgoAAAANSUhEUgAAAMAAAADACAIAAADdvvtQAAA3x0lEQVR4Xu19B5xdRfX/ba9tL+kEUgmQxNBDERBCUaqCiNKx0VGpwl9/P/1TRVGJoEgLvQiiIB0UAUUIEHoSQEgj2dRNNrv79tV77+8zc2bmTrv3vbfZXZLdd1zi7rvvvTt35sz5nj5m476nGECmSX5RyDRN3zAM3ye/GIZpGOgV9CF8iX8l8lL0jcj3akdimobvw6XgFnAvNAg0uDIuoU/A2+FT8r3YXaRL3N1Fol9YySRop06Y/dDbRS0TexZhfmBapPkhU6CbOjqZGm7QjcoiKwrXQghNN74ZewcMixH7A34x8Y/0S0Dqjdi3+aZmRdms0beRYcB48IvSeMg7TZg89C8dD+Ie+lrIYsBd+AfUTRz//MG00IekIxQmlJ8lNj+hJA0ASF0m+jb0XHRihfnBL8rzA/uHfmcwP9GMq+43AxjI97XXghuwe9HHRXuXm2Vp//nciNmcsm/TCBj2bSrbc4OW2BQkIpkEiZfpBMHd0XjY0tJZ5j4SKnoJwRhEvqdfSCUZ3TDcohimIXzKBz7GfA8rSl6h/E2mVBoPW1SVs2HtTDSlbC8F3wbzQwWzcBeYFjp9bH6QnAKoUflaNwmUgehtJEIPiUev2WH4kryidIIQ0ZUT1ilsqSJWUN1YjBsAieiN6GLDKgjDZjyLFkzdxOz5tGKYTY4weCrGtPKPMpG69Rl46SWQdgDhyCARm0XCTDpxxYQTkUyU7wPBrDIDz7jKCmIJFEaimCH7g96SLSRD3ICRmRrEbf1NRy5+YaTtGIg3Ee8oH2MNCTM2v1MD0nOJhrTIxYghF5N8DB14AcBPlMIF3B3Y7xUiF14bAbnIeLBMIrub2/8+VQo1SkwEqOGptlSeKh+5dBOMtya/NGw7quKnn5GLZ3HGvhUgF1CvkItAPHwBh1yBysLtQ8L0/YlcEt8zfGDPWClyMdJIoCpyCStaRS7V2uBgTgdhVeRikKEq6Twosw1MpOzQQC5xcgIGqiJXQIq9WqbNNSSQSzTHAgaqIleAXLK6VrW56OQoPjnEQEQfryJXtDdVMRmGInLJWwszEPHrl/IWamiQ2Vw6TyvYxCTuIZpOxHeC/VG8PsS8hYPK5irhSKx6C1UHGhjh9HU5GsBJdenSYPMWhjkS8d6iOpDOf8V7CwaztzASuVSqIhext7BcRo5EyaklxbmGMHJhlVGJnVWRiw9tYR0IZDXzagy1OJeiGAbIZZpV5AosL04HZBoz50gUlWhNgJ3ymXQJz7dio7BVKS9Dg1cpBijOFY1cyhNVkUuOA+IlxmY8L6sjchuGis2FHRuqTUoef+jaXEHmA+TiYc7hIKyKXMzm0tmkTJIPZZuLJRixfCY5lFFFLgnyaYRnKMW5RBSKzmChnugqcoUglw9+wSpyQTKeaJNiCMN7i3GZ8EuQfSS8J8znhtdAZ/Yzn5uSQMgS5AYutzDC5tIhF3q7Lu1wSHkLJeRi5CMGwlusilyKsSqYr7DH1G02SHILy64a4FkHZsxidTkyDXGbC4QllBswD9lgzS2MqBrQIVdguTMzvopcQJI3VXUkVpGLKSQAXBbvhh6EWfHleAvD44B8adsgzIrfBORiVUFKSmsVuZQU4CpyBQDF2IMiuxVEUqs2F3UkqqZkFbkCEs0LPYRt8fVcm4ZczCYl/gdOiZYCz/K0MocF+0WKqbEIia4SmajtSl1vH9dzbQJyqY/P1cYPpnqu0NzCkDiXms7L179yoDYY6rl6YXNR5OJzL4GQGc9Yh/coDilvoRQHlIhFVmVo2+IqkSNzC8O8hbxYVZNbLPC+DqEMjVK5l7yTg/iglZSpIYtcvDcVrA25tJlVh2lc/pt/JXJfIBefvCsVRAcSSNuBgDbKUO24SntoSPFLPrcY9CRsRlfQQ4NoV2E9RsK8hTrkEmAKQRhwEttT6tQEl2TZLmzELTDOpUUuFp6TeqNoHzagzbmHRl8jF68UClYYswIEGhy5hWUjF68RAinZlkr7KaDNs4dGX9hc2jggTKkogbTiZ4ghF29FlxbPfdr9aQtALqU/DpFAVeTikUvmmzABo00GDyHemURmW3ERsTH0Tfen/kAucINwag+RQIM2K75XyKXBLMZDgUZIWWKIIRffLxBbYQDeqvt+qCKXICoY30jzM7SRK4Ba39d0KKOzFiaMBW0xyH+gc73Z5haWtLmYtSxA2JD3FkbHAa2wYM2WXc+1CcglxAHFwCGR1kPS5tJ7UzU9Eoc8cgVeMa1yM6S8hbruwRIyqflAQx25AqVQ9WsPNW+hYnMJNgT4gWT7YouuRO4r5ArvtTVkba4wy5QyUBW5WDynGueKRi5xfpgEqiJXuDe1ily890ucDeoHqiJXdI+RoeotLBkHDJdAfXHKSR/0iu/TDA0W5+IFbokMlrBTECo85WSLi3OVjgPiLRfhSFSOD/pcTjnRZLhX0JEYSI1zlZt7WR4N1jhXBHIx0pf1aBxoUoNglhzOvGriG6hXt7ennPRFVjyf58S8zJXlXlaRi9d+1N9JLIynKnIxZUh1Q8OlSs7nGoTIJSYY6STQYMwtlOJcRF7q8LF8GqLIxawwjSNRu+d0aSWDH7nU8DvhOs3JkkxosaIFUj/Vt+dz9VtuYW+qBihxjkRJrWGOtbJPlhwMNpdS10yoilxSBovAQPRoS3hxEGdoVJGLX+I+qXfTtPklVEUujrb0SuT+646lnBdWRS6JqjZXZAaLw1QfPXJhOST06GJnIgc6E8nBCs5E5jVQXmlX3crhdhD5fqyIytiKX5HCd4G3kOktUr3bppFQcAhDkh6HnSLNabuI/eB/PlOx0biCdoy8ahyWOCsXEtHzg0Dl0M4hLJx4iTTqU5TdAHMqzWAxTQdWImAR3fOQNyiXmLcQOt/D27jTgEU0VPVTnVkREM/4QNQCghuph64zW501hgp4SMu7atoGfyORS4SSCfxtepvLMFDfQNy91PN81/M8H/0H+xBdwG10bMuyLdxfEO8QT9vqXxkzv1JqlCrIKgbGovtH8p3yf8oxdCkfhs2PslWYXEAMJNwA21yyu5asGGEUfmSEb+gNggFFu5KJSMFOOZEYs6qtP8m2FT9CuJbuRcbHhBMYQ6gUxj2iaJFnQ5kfEIamYVoWajSQL7rZTMHFLFOTiNcmE6lELBFzEjHHtix0tVDMFQo92fzGnkyx6Nq2Ta7aFuI1xkmshwb3vIGZA6xHJTFLW0av4fHzzI1HiCdPlD3CYsnLgFmE3VpaJq6/B2Igspp0rtmdhi5ycdMnILuCXCBLPM/ryeVzhWLMsUe3Nk3ZasSOk8buPHnrMcOaxrQ2DW+sc2wib1zPcz2/J5drW7exrb3j4xVrXv9w6fylbYtXtWfShVQ8lkrETdNwXU8wYthugJPv6G7R7IqBQS5uW5pNB30/QAfd5mbMLjlz0WNQuJIK7vkb6B9SJ3sC0qoCMBD8JkHq8J1TOaEdur2YaFSEXxSkKp+yLNSYIlMo9mRzqUR8xsSt9p0+eb8Z2+46ZdzI5gbdY4dSZ0/27U8+e+r1D55/68OFy1b5hl9fk7RM08XAF+gYVEXQfxH3OOpKaadOv0z8k4YgF/9tiIGY7iIhF/dVRJXmYYWCuvg8PHKpK8SoIuQCkMXMykbIMD6KjysZgDSbGgCl7GujYkwznc0Viu6E0cMO3X36sV/aZa+pE22LmLS+j5CIqnABDIDggBuh/sH4f+jMNlrdmc7mn5234J6/z33hnY9zhWJDbdLwDUE9ikAuPPM8qPHIxW+5iFUooZXqvKxYAimSmWd8aWRM59bbXDyLqGKm5IpqJRNFerWPEa+wV2ZzaUcSptTT+UFqjolYJ190d99u3BlH7HfEnjNaG2rhoV3PIx27Ih5TR5jh0MMxFnxl/qJfPvzc8/M+tG2rNpkoum7olqOCmdevA+6PnvAwHCi5TJzhZTYdfLr0UMGOh1gO3TjBDhosyIXNIGxoY1GgQ2Ly0D42rXKFQjqb32Xbbc792gHHfWnXeAxpkJhvkBQJgZYKyEfyxiODMown5n7wv3c9/v6StpaGWhBpGhpg5FJADTEQk29UmWcGymBGLssy0xkkS9DC6Bcfv0r/cT1/q+FNPznhsG9/Ze9kPAaswxa7b8nzSBltR3fm0jmP3vHcaw01SRNb+7x0IRv8c0Eu6ibgIIypAcydw41sMCEXKBLdmdze0yd9acaU5obagFO0BBLKMg+dOW3ymBGEdZjmUopYD8GAUcsDOdfzANR+//jLl9z210TccSybqUSgk31eyEW1HBN5ogUJNNi9heBCzhUK1535jXOOPqBS5EFSB/sAI9gGlGjgF+wtJHKMF3Pg8mF+Re232dix5Pn+OUfuN7Kp/swbHii6nuPYnoeM/AHzFsJ+Iw4Coh3rHIlDxFto21b7xvQvzzz2vGNmeb6PPS7aJmQyoXMhLOT1CWMdWGzsUTRtTjXJ5AqZfCGTz7uuB56emkQcvABM+4ZPqd+M/EymWXTdY/fduSYRP/4Xd1ge0saQ2jUw3kJqAhPOgT/Bm4rxVNaBBrfN5dh2e2f6G/vv+sBPv190XQgmlIKgsoizN5Bf571Fy9/+ZPn7i1csW7thZfvGjT0Z10V6sG1byXhsVEvj1sOaZ0zcas8dJuwyeeu6VAIMe88nmKVSwXVjtn333+ee8bsHG2qSAGSK2yX8WcIMzLD8JyZpMInBLurYBtFKlGjqYBjENpdtmT25wvhRw166/uKW+hokUfqIe4A6e7LPvbngibnvv/nR0iWr23OFomEYMccBNzRVFZCUKrpeoej6hpFwnIljhh0wY8o3999176kTDQN5ffAJdxpWQPhlW5fOeey6R14Y3lhbcD3ZoapztEqsEPxZKs7FI5fmU+y1ZmzGsyAor5cFzLTlewthOgqu98y1P9x72iSmn246eZ5vWea9/5h72e2Pru/sKbjFVDyeiDs4PoZjpcqk4oArPu7Y97OFQiZXqEnEvzRj2/O/PuuAGVMQG+HvlMaGzy5D2tuBl97w3pK22kTchcgX1VH60VvIpJ3Co/gxwBvCORpYx7LAW8iTlKEhEeQ36vYQ2KbakyUr7f5EZG/ZIsS2rI7uniu/89W9p00quqFI0QuCB9pz+4k12Ewa1lAfjzkoDu9DKB5zEPkXzSdSlbALAK4mY7HWhtp4zHn+rYVH/PSmM2Y/0N6VtiwUNVPn1TeMVCJ+5WlH4hh+8PR9kluoEmNh7O6XG0sAV1nMVSg6fLf8ei6OtxzHbu/sPn7WzB8ccyCSPbZGEXY9r4hi6FpvXRTBppy81fD7L/uuY9vZQoHMtWZBxBA3Jh8jmm/4DTWpulTi9mdfPeDi2e8uWmFblspDtmV6njdrxylH7vmFznQWxf+pr44ZZZr9HOANZYne1Lvh0XKzCsKFhm/oPYJgE53KQJKWs91DMjRAYKipTNpTToSsFy6OAUTtgci+jhxZlpXO5HYYN3r2ecf7vq9Vm5F6a1ko36LUM0KehkQ48OntOmWb3519XHc2F6qYc1kQjFiGhouNuOGNdZ+uXHf4/9w075NlOM4v3w3+Pv/oA+Ixx/eCZvUwLcJiaRWPPqrUJoTmk9tzgw+5kPcWi5xbLzqlFQUENPopdvuaD70078KbHnpy7vuggmhlDvCZ1tRBAsP1Tjxw5kXHHty+Me1IQg7Wkv+X2w2sJb5hIGurvibRke458dq7Vq7faJpiMNVAN/J8f/cp4/beYUI6m4PhyENSBQyrliyDopEreBD8REQGUn15UCEXTHdHd+aq73xtzx0mYsVZnmrsGDSfn7fwpKtu+/1jL45ubQybYeCzF975KFcsagNToLhcfuqRR+w5fX1XT8BDZddzAdsWXa8+lfy0be2P5zymFWYgR7+1/67YEENPpOF3Xvz0HXIRoORwRoAwPJYgB4XuEu2WE2nzQy7DoKrPgTPPPXqWVnH2sERZvnbDub97oFh0r/ru0btM3gZYSno+ePHOZ1896IJf//rhvyPB5qpKLiLHtm750UnbbjUinc0Tr2MkcoF9yMkjzEOe11Jf++d/vf3Cux8DPvLjAabZe4eJzfU1RXxpwJBLmBfMGMJRB4PG5gLZ041UnzGzz/0Whh7FKgaDyPPP+d0DHy9fPX3S2NMP3xdtbuWdCAQt65k35p9744MtTQ1X3vvUo/9517YRZkl8BllgI5vr77z4lLhjFz0PmeulkCskKx7x941/e4nL2yMEI5wwqmXCyNZcoRDobf2PXGoogx62gnUrYuWrIidM89KOmFF4p0HmYeJ3HjqEPDhgCBGaGjjJlSbt8y8IhD/JXrGQCePHbPvWC0/Gqk9gazJysTF/9f1PPf3GB/GYc+JBe9RjDy/sb0YIuSxr/pK2M66/z7Esx7Hicefs2fcvWLYSZzHLPGRbput6u08ZN/vs47oyOcne479axZ1gebAeVpdMvrJg0X9XrEGxC9E8dD0vZtu7TN46V3BNnuP7GbmCc3XpjcQeiZXWwWwacrHZRBEfG7FywUW2NPopusWiW3DdIv4JXodL9HX8C7yffgq/4nrehq70Nd8/es+pE7Xg5XrIq/vcmwuueeCZumRiTGvjqQfvSYsGBELVOIaxZHV7W/vGZDxWdL2E42xMZ0699s6N6Qxx14pk21bR9U46cOYFx8xa1yko1Mzm0iIX2z6w92zb2tCd+c/CxapeD+w0YWSr62E16PPo6wjkgCuTaD88/w5IPZePsSabL2Tzhaa6mobaBO/rFIn5MPDLYgIiL8psy+zqyX738H3OOmp/YBTpi5jqc+Zv70vEnHQ2d/Q+O49qadS6p8GWPnyPL/z85CP+967HhzfVFYtefU3qnU+Xn3PDg/de+m3X9Sw+dooJySHPu/K0IxcsW/XsmwuQskKjtuVnxYOL8r3FbWEBq8a6FIrYS48HVLZDizlNiLfQUJxVSr0bP/cOCPfPpZ4LuKc7kxs3qvVHxx580G5TcVgx4GIWVxGSBdXguaLle1gRQSqeEjzHTmG/6PlnXn/fivaO1obadDZ/1F4zIhyIJnLf+T858dCFy1b+6aV5rQ11Bddtbah74J9vTBs35rLjvwxRKn4dAXNty7r1/BMPuPj6z9ZuqEnEQReOQC45Q8NHQmj1hi5VDYI5aq2vdZDkFr+yzKx4bYYGnnFtvRsLy4uBVRNLIAm5SjJvH9VzWabZk8tPGz/mL1edu82IFu1G2kRSDUjX8x3buuKeJ56e+8GI5vqebH7MsKZ9vjAZNDDt7cDT4vv+739w/H9XrHl/SVt9TRIZSg11l9/35LTxo4/aawbSqEQeAutpZFP9nRedfOhP/4CC/7aFHFFl13NBhvWGdI/G04OpoSaJDD2ef8qp54rI0KDMIBUlqmWKTM6RQ3cDGqg4F+Z0hN7X/+D4bUa05As43aEPSccLgGjPvDH/mgeebWmodVEss7jd2JGtDXV6GUwJdJ3G2tRdPz6tpb42VyiCvp+Mx86cff/CZaugLFC6p20hZWjmduOvP+PrXRnioS6/EtlEwXmjIZUM20UFHAQRqOTmZ0/EeEAX58JCJfL8MqKvgfUi0cDYXKaVyRWmjh+zxw4TPd+PxWzIL+4zkp8K4ZptWcvWbjjr+vscB/IrUK7WjpPGoixVxSaXCFt23vZbj7r1/BNxJjWieMzpSGdP/dVdWKHmw8SEHKxQn3zQHucfM2vdxnSMk1LM5uKRKzAs8Lq6ngdVHwqjoO/vSPe4nktWsB+8hbzNFTAcVYlg2MpRBxG0aTYXEJcYYBRdd3hTXcyxw0R0HxKEw4uud9Zv721r70jF45B8YJnmtHFjotOqGIFEOXTm9CtOPXJDdw9YWw21ybc/+eycG/8ESe9q8QSo4VefdtRhM6et78owHgpcFpzYYHWSmCHQf9PGjYKYKz8b8Efb+k7kjKbl5X0V55J8DZLPhZ0WDeOXzXi9a6c/MjSguQUouREabB8RWFhX3PvkM2/Mb66vRZVW6LbIx7PVsKbyb4J4yPMuPPag076817rOdNy2C0VQqN+85sFncQhdfhhYYNu2bvvRCZNGtwYeasq2ag8NINfzapOJfaZNwtaAIFJBXfukbS3Om65gAjcVucBk51CLdqqHh1F9pvB6BLJW6C1kwsYnHvlokdcH5OGGB45tPzX3g2sffLa1oRZb1MRxEbOt+ppQJUMVJ6Zp2FjSzD7ruC9OndiRRhKliIHm8vue+ttr7zu2Jg2DKNTNDXdceHLMcYouqgcKRS6ABmRhFHaeNHb7sSMh+MXPlGWhMcxfuiru2MQK2+QMDRbnikIuphhRAgEQKQH6FLmknBK92UOpT/QhyzTjjv3up8vPvP7eZNxhhgbgQsyx4zHAUM1YtH5CEN21yfgdF50ysrk+k0cKtUEV6gXLVmnTMCC/Z4/tx//2zK93ZbLYyx4QX+EPyX2WaeaLxVMPmhlzbFy6FhB4pZeuWb9odXsi5uC6NvxlkjpLi6uxmkzuRv4PXPP4RWaGl4VckAPJEe7OAd9eSSXypnd/4puuaanoemmUW6NelOrWxXeIVYK+76/vTD/7xvxrHnxmQ3cmFY+hNFCaAW+ZZrbo5fIoeZkmngaUK7jru7pHtzTyCfNMPLiuP3H0sDkXnvK1n/8RVjTuIIX6tOvufv6a8xpqkuqnAP5OOXDmB0vafvOXF4Y31kFeMxDr/oTLP6yeXH7qNqOP3ntH5A3iGskB3/um+a8PFq3d2N1SX6OCZsSUVeotxCyGGDosySnoUCbzb0QeP+M2fnmpCIXlLdn9Cb+HGooigb7y+oeLT7jilvpUUtp/+KZ0x0qVCVyNG1uSzp7Mqg2dqE8PcA+/HU2z4Lod6Yw641g4WVfd9/QPjzlw262Gq0nKtm0WXW/WTlOu/e7XzvvDQ60Nda7nNdQghfrc3z90zyWnkrpV8att7By66lTkoX7+7Q9b6mqAh6T6QMuyMvniT751SENNUvWPg5fyqTfn6x1XbCHC6rkq8RYiSUFbImlFdNAfSKY+8hYGLikaEC1TY87mC0vXrG+sSSEHLsepaK5B9Op6YfHVJXBr27Ka62tJIZ8UAsF/dnQjT53CxMjfWF+bOvkXc/7124ugxk/ahWCin3XkfguWrbrpiZeHN9UzhXra+NGXHneI6l2EtY851m0/PGHWpTd8tg55qHEVYlC5F7Ot9V3pw2ZO/cY+O0HUhR8bDu6a/21b++J7n9SlEprcN97FzCEXmnZtdyxOBVf9hwSzwiWQcugu06Z14FF+Vrxg+wVamSCZohUgyzJR6654DP3EnCRu8kVecdAvSfy68BOPJRwb3s8+grRa8PHwVQPErkSpGp+0rVX1QHj6I/aYPveDTy6+9a84WUzD+ThJ2b/u9GNm7bz9BpREhlI4WhpqL7/36b+99j5K+VDC9Si07vmjWhruuPBEpN94HmJ6ypu2hdxjY1obZ5/+df0S4O1z3z/fbO9Kx2w7ejf2mc0lMQNniOlO66nE5pLSnNnzsF+EZ+BktY/jW9FE6xkQeYD9uHKKpPKQNjzCi+wS1InCp/gj+JgWySLe8z5eBuFPfjAQRNttyrjdp287+8/P3/zkv0DeSAOGx0/EnDsvPHn8yNaeXB7iqom4c9YNDyxcthr6l0mfsiyz6Hl7YA91Z0/WotOC2NR1Xc+76dxvjhvZgnBTXDkPK9crN3Te/cIb9TUJgTuZsOHMMearJIjOZcWXtLlAkmnWSOy1pTsrQ5E9VIMPLgRsQawawdTnfaMAosE4qAucKP86OacnpcVf4H7kBKz8wEqKBjOeES96qKpmwdKVEGcQhondMImYc/phX4zFY5fOeewfb3+kN9Fx4H1Ma+OcC08CkQMVg0ih/vXdnT1ZrSnnIJ+ke8qBM3/0tf3XdaGUD/BSZgvFm3/wra/suoM2ARdg9MbH//XZ2o6EExP5gxhWgs1FgEC2uQBnJP09wDJuyTQoIcoX0ROtX07cjhQcJ/QNnIChrRg5m5C1eiR1GDybBLeHbywphjSkyjlZ4IlWK6/RMwaGtIp4zFm+bsMbHy3BlcXCYMAaP/XgPb+045TOdPaM2fd9unJdmIledL29p068/oxjOzM5y0QCpiGVfOuT5WczD7XyHGDYX33akYftPq0jnYFMpjsvOOmE/XfTJ+DiUMzCz1bf9uyrjbVIuSZfSYetSP3AxS3fneXRgo7Mt37jdHDN6ij+As1ZGYwo9+nEWPAm7ldRHSMcojIAHSIu4lUvK0QHzbv8uVHiTETpQyB4lE68RBEC1sUfwW2jig/+802O/wWKOfa13zt6RFPdsrUbvnPd3ciFEx7zOvXgPc4/+oB1nd0x2yq47rCG2gdfmnfNn56Dmg0V/nAOtX3bD48fP7I15tgPXnrasfvspM1hgpZ4rudddPujnZmsw7Qf9uga5CKSRj8/TBxwOIV2Gu8Z1goU8UVOAvH7j5tibe4cyECF1YIRw6889xD7mWPh0szD3iHKPxVS5bUJkW2qS83z/bpU4pk3F6xs36hmjiKHr+ftMnnrOy48paEm9fIHn1zwx0dMnPisiXnhDNerv33UETOn45gXVqjra6+4/5kID7Xn+yOa6h/48Wn/uPrcQ3ebGlZzDa9f98gLz731UVMttkzJFGua8TI9T7OzYIno8umXIEyx0MUkxFAGI+zdZMq2ilyEFA6FlWPtAUqxSKnr7GlFInzJ9TeRx6O6WUHCaESVn4g5be0df3j8Ja1ogSD8V3afevsFJ41sbrjtby/95i8vYGVIgQV8A9uybvnRCVPGjuhGRVtoehNx58wbHqQKtfwpFNPw/Z0mbjVt3GgAKXk3YG3Msa0X3v3vVQ8911yXUnV5Xn9AQoR+hQa5QGGnyBXMsE6SBcRf5QlVpoapzJUjFwnq8dJLvJmCqaHN5XjSa0nRyEXlXzCV4Y2FXQ+VFd/+zH+Wrm6PiEJ8da8Zz1/zg0P2mnHhjX965N/vaHmIJZHdffEpqUQcQrYoh7onc+pv7kEGFyrk1CwrWJTaokWQPR8tX/Od2ffbKHkW77o+Qi42UZUiF5N/oh9oQJCLZ3t1twksJ8ao+hC5JAaNOXZ7V/qyOY9BgxV1VKDwfmHCmKevPOemC066/q//fG3hEuQEUt4MxtTOk8b+/pzj0tk8rHdLXe17i1Z8f/YDPbk83mYaOaR1KwP3rOnoOv6Xd63bmE7EHHLHzxe5OPYVJdAAIVe5+T8oYq8K5L5ArmAT47lwPa+ptubhl9+687lXtf4eVlNsWeaZR+z75BVneT7q8aPVFuAbvrHvzpd985A1HV2dmezK9Z3xmPPv+Z++/P4nCLNCSqclgsKj1Ru6vn71nA+Xr5EdP7IeM4DIxbFvEMqgNpQGVgLzSrG5+M4xfOasAJ8a+CgLvDREjSVhC1Nnj6a5UbgPXhqV56P+8Jfc9uj08WN2mzJOjUKAyYa8Ry6KeUE/qDCCCvb/OeErS1evT+fye2w/bscJY3eZPLa5rkab6q8SJOovXbP+uF/c+d7itiZQfXQJ89QbREojeG8tAxrV5iJvr9DmEgEC3Qui8ZxU1fVCJ8xOxbUAPMBS+JLG5gJSrUH1FS23wKdpErhGfaBv0PGoxuaSn5/jbBQ9te2efOGEX9zx7NXnTRjVqtZawGBQCRtWZMKS8Ek0CM/TnAtOjOAzLUFao2Nb/16w6HuzH/xs3QbCPSyGLeZgCX0LxW/sA5uLXykd+yKdH5yX/W9zScilzcARiKl4MHdyOjqvSHJunMAGjHBjSKooJtfzahLx5es6jrn85k/b1oZhGVhzEdzDE0RUoNYxpFV4QD7urGBhU+7251776hW3ta3f2JBKymaX4LP6fJCLTT7uUIbXR90NnJ9HcPkINk4FNhe9i86doBVA1BNGmFtWuZm3UP0wFS0aLV2DpwGhlIxU8qPP1hz+Pze9unCxgwpxuCOYKidgNXZaT8QX4BpTpD99trbj5F/fe85NfzbRgVEx1D5BZ0UHyEXj35r5Eb2Fm2pzAYn3wQfOobim5vwp8u7+QK4yIAzqnW3O1OET8vnImFykGvwtTqmQzBF6yTeM5vqa1R2dR/3sj5efcvhZR+xXOdv0hsDQm/Pc3Ov++sJnaze01teAt9K2cdgZ+YeCjHt0iXRqDc53YzQAyMUIDpzD+i9dVNVNIc0H8RZyzjq9qyYgtZi0NBWKxZ6utIuaDXqizo0GyuYIw6/wSqDLR7CpHt3IFkM2F4pn5c/+9b0Pv/z2lacdOXO78VB2VHrclZPv+x3pzBOvz7/uLy+899FSKxlPxmPrOtPCN3G3dj3k/KxLxZE/QOtWApUUq7N8ugT4DwO5ID2OGGbn+BEOEqEf5NcVOtWr/EHFo4xcm2Bz0eR84Xb6XpygXkwdN/rmH3875jjMa8LxTeRCqmljVPiGLi5cEU1DVKuK+1MtWdU+ffwYlKVaXuyuF/TpynWdPdkzDv1i/TGzgnMLeZHLBuf77d09z7/90SsLFifiqJpO1j8o9wCj8Dtt020uiZBe2nzo2dKpC4Grm57GAAS1m5i3hWMx6epELI/mkm1bG7szh+w+7fGrztV2tR08hBOW8KakAaKQnVMR3fmPNy65429QsMHHabEdH8C6wEBai5iIXU1PhVBxxUXskQQSjB1GOskkZfP3B3Ix8lGb3Ig7+IbvmXZMFUa+6xq+Z5io1qJPCJXyRB6OEUoooQ31hDYMWx6n72I2IpEvWtZdarxUUlqmedqBu3f2ZC654/HmuhrUJ4tmaPQ7crEsaYyeqiNRDrML3jlqcymwp2lgSxSV6OT8cMKpDiFSjfCH7efT3poF3volXmaD6SSsupHWyGl209ZowRByl+vy7hdCg0T84XWt9Fa973WtNgppM9lkNm1jj5puJvCxmPQ90Eqr/GEg29DzTz5g9xuf/PdaVN9IehwQRbZfkYv5/PCAxWO/OQNbeBp4tl57C9WpoYyIY9HlzxtAKVoYP70m//rthY+f8Teu8Is5wy+i1bIcM9lkj54R3/U0Z/KBZMyVLEwfEeiblvvZ3Nzrt7rL5/mZ9Ybnoh/LMeyY1TAmNvmg2MzvWY1jGQ9VRGjeTKOpLjVp1LDl7RsTTtJE0xK+Y6IzNPgpilC0uUtMz1SqMgYOueggIgtfZfJdw7SLS1/JPnmxt2GJGasxnLjpJMmX+b5RzBUXvVRc9GJ855OTB/3McBLRjp9+IKia8bIv/Sr/2k2GXzRjNWa8Do8QHtXzu1fnXr8lv/Dx1FeudqZ8GR6q4pFgTRS1YYRt1d82F1ffw9R25F7gfU3sGZj6X3mGRhneQvyonuelEvEPFq9Yt7Eb2lCUnkGMXIX3H8n86WS/e41Z02o4cZyr5xpeEe1vLJzMRIOZaMzPu6PnoVP97EZerPY7QRlAMdfz17Pyr/zWjKfMZCNiDt/DEqiIhop8OzE0+FxnzyOn51+/lbyhEoJzwZesWb9g2aoUFAZR3bk/vIUC/qg50Txaycilcw4RZR4uaeGp1CXUIgTnI3+2Zv3l9zwBznt0voSHzo8AgAcXcPCDDp61ikteyT59iWHFDCeJ10PFP8xPvmvWDi8uejH71I8Nr4jZFYUS+v8HcXD2+Z8V5z9q1g5Hw/NcjZcfvV407LiZqM3+/f8XFj5hmJbnFssfHvKvGsbP7392fTdqSB3qXyg/t5Cto4oI3CVmxwGfINc54fuBQ66AUBJFfe0tT7wcjzk/OfEwHKmmDKwqlLZtFHuyz/0UdjBemEhyC2bd8MKCR60J+yR2Pkn9vn4h0y58/GzhrXvMuuGGWyhxC5CXsVT27z+PjdvLqmktf0irNnT97P6nH3rlncbaFLLA6CeZC4bsbW25us4lSN6pXtIhVwBhpmm2HH5u4Pmm7iryimhzcRECrc0FPBl1iT9kj74d3WRjOjthVOtu240f1dLQ0Z1huE75CR3I0O0lv1Uz96j8Y2mj1jJKcQ8IXcO0/UI6Nuwq73vri3EH9HWqaYq5HybUxtO8BPILbqEWtqziBdTW2Uja/mXmnJH5ZQUzXkbdGyLPsGv97hdTh9xeOKTWyLnYcBNd7VCLGwRN27vS85etalvfCRX49GEFB2poLbuKGIyiL4m8SJNHTAdyPQfA5uKjJSxDA/sSzKa6mlXrOx9+eZ5cSscttm8Y5+32ijk8bhTc8EUVyEQabLzVXbPinScfWT0hFcu5vlhEEBgTHIWYMqykWmhySK0R2zAybmy/ppWjdlqWL5t7MLmekxzR/upT79ZmPMdGXM6tBt2QfDDIssxkzGmqTbE29Wr0Sc/2vfIWkkgRtxZk82Nx48jMQx3N/OJFUm/iXHTXkIoC1/PiuIoZqippuxIyCZbpp11n5/qOnVoKPaSVSrmEetQ75lFj00/3pBpRnxQuZZ18PfXNSeofCQ6SvuOsmQNsNzx+IhXg82jhi4mjt+pMxsxswQhzYKlkGUbWtaY25A8YkfnHxjENTsHlO6jQQdItB6ISnzjmBvmQA4pclAthTlC/HGbTa5FLEHH63MKKkQuRyNEsukxwE21DSLBF+UpZ1xgdS9eY+W4vZulbeugJF5ha4xOdjlEouIZvkJMluGAf270Y31iYFiWeIkuHORnoJeLxZZ4xwvRoad1t4l06vb4Eeb7hGO7Wsa4CNiNcaFgA80MCgULtHxEGA+MtVJFLtcKoSAqcobxI7BObiwk9YJ0wvQLknzrfvmE2OAXkbi21GDKZiGXq7aLD2JEZRbpTThhnM22JjJxXU/k9RbIE0V0SpltvF4ROIpVQs4Py7QMEECnQU3vtLRTGzYwVxQsXbnMJooQSHDcF2nL59Vy9DBEw5Co/t5BCr59xbc7aKJt89IRp13FB34GyqPBKbcYvfNEsljF4lsLVTMswCoaV8VDyTsVcjqnTizFNWavTBEFuNkzejaJ1yPKMwpOuqINsHq6QXhTO+LZKyAU3ygepRG0uZRNr54QzFLXE7W+Z9yMqkfFb+aaRcOa9Y/pt+VTGs+1K8Au+yjK8tlwqj8/rQZ/WLW8gETkWCaYPj0FO9xDXxjSNvGevyNX2wl+AcNY3V+RrSBBdOz/9n1uI5wuzg4IDAjJoIIzOxeaHXEgCeYaRtNyFPfXLsjVx1Ou9MjIN49XOYQXfIvsgErmANEwg2+xSGj+6bJn+K13DKxWTyKFqeSsLqfd7mpMWOgtckBRsPJsHcoGg4fcbPS8sYnyiAKls9ahEAe4uH7nESmQzZvnrCsl/bhiesFzBSIkkbGT66wuJFztGpCx82AlIWd2GIfKZI2YARSUi0q/yfDNlFed2DVuWq00ofBBB8MFXu0agD5roKITgzfjGmxVyCd348EiDY39l+lyRS6pE9nwzYbo3r5jcnk/E0SyXRUXfqnPy968ZN7+nscYqIgYK2w38pqIox2sAGowT9SHUE8jylubq5qyZlLILRd5fEE7ouBnT7/HsP6zaHray8GhKbiGD+D7OLawEuYIR4t/kUv7Nw+YKQmywcr5h1Njuhz0Nv1q2Xa1TdP3SqlDRNxudwsJ042+Wb1eDxQ/7jMBHIuvwu18vkyJq7A2zwS7csmrKa50jW5x8oQweKvpWvZO7adX2r3UPr+NYfDNHLt49rz+DWBVHZW15kXphc4nIJRBaHqfwu+VTbl4+qTmeRR5cuWUxIXRwHeaeNfnEdz/cY1U+lSD4FbxBIMW2CrOlZfZSHtg2vbTnnP7pnp9m61qcXBExun7qXN/0DLMllnl43YQrlu9YZ3MCcvNGLlLBQM0xXYs7bYibeQu11Ec2V0QPDeDHGtu96NOdrlw8PWF59U7Rx2wk/cRMvyWWe6e7+agP9nsn3dxgF5FrjkMHDR7xzRtpSavgMQuzh0VD2vOtWstdnK0/auGslzaObHZyMdRQWh6hZ5h1drHeKty4ctqZi77omGh8HDRgM4iazcxw7EX3p+h90jvkwl2qA3ed2XzEeUxb1DNHRCa27hKLc2kOxuILH2jiNxPXsoYvEaleQ692us6+jev+3/j5eze0J23kYCaWE75lWy51+6qJf1gxuduL1douPRqb8zKzBjmlqgZksAvDLzHGZBt+xndipvedEf89a9RH4xJp8J7TaLSf9+153a2/bPvCcx1bpeyijUKqnHSjmT0Mvhl/EwUjZA/Lw6skt1CJ4Gq0CIxcxOPDZsZsOeI8TYyNUOC+3xTeElhK64gWwyvyvlGWzTb9zmIsYbm7NWz4YuO6icmu1lg+69mr8sl5XS3/2Thsca4OeZ8t38UbWVK6aZyLDExRrSWTXV8SFb25LZRhanW6sbGx9F4Na3evWzcmnqm1CuuLySW52v90jXgjPbzbdRqx55pIRzErXvBI0T6dJLKiHaECxAFo6N7PIiHqbEunjgbljHQh+PAXZqBSwayInadmaDCxJOYkwMtksvhLZGtylzSyRyEb9Ugx016s4Js2yg9GBIuRslys9MiHiQpxLhgP/jesakAseFW2UKn9jcvKjLxn9Xgo4GhD9S9KaEUDrkWCB6Wyyluf+lN4wUzGGZEdFkZargJSIvPC/HANT4IR4uwWKXmNOytDO0fsZhIxVwr9RRIzKoFmqt6FOcFDPHh69kUatGnU2QW4PxRcQazCNUwhHslLoEqqBkoYDuH1mnAJlSX5yIfe5ORhNqDAEx8rhn5nboU+sLn4tSvF2WwrqxkacEnSJWBiuR3HEapM1a91ma6WgKJsLjHPDRaGwLmutFveH+ESWz7EFu1Raq2X5y0kIxE7KQsPH7GJy9MOsbUYrCpzdDPVc4AqkSNyC8VdygtmBpqqJgCk61QPExhRLTEQNpdGVhHSXSKLofaO4+MSId5CJgLL2jS8OSaZq7pL5DshPTGsr+Pmb3Npyr4ZA2nAJuTkOS4YyyMXE4laIsilUFnIpf9GMbhLlScyDLqosgFFSX5dJ6gCY0cVP2FxbAmgOWSHS5oIKQyZijE9YvZzVnxAeuQCEucMPw97QN4PpH+EaOpbbyEZFnWBCLfmX+TXFSLlZWRoSA8CnB3VkVjlnoANS5il9PLn3P2J7PnyMjT4OBfzFpaMA/IMtAUjl0rBCvcCuSLTrCpCLrKEW0iGBgNx4i0MQy5ufvgc4SpycQlTkoypIpeIXFoIq4AGM3JFUBW5FMOTHnWwZdpc/Y5cbL7KAzVmcw1a5FKIM+O1jkSwcSSbojdZ8XJsRVaQwzKJB8zm0mruPJUBatSbMGhtLpnQWRmV5IAPIeQi7k78f1XkCp8EzdkwhDZjb+FAIBfsFTgOVyuHONE45JCL21E6T7TiUwmc7iEK5hbsLQyTMbQ5dRW5NMTZpOESiKMhh1wlCbPd0PEW6glPgiYjsTcnS4K85+LekbmFvYxzDRxyVW0urdKjC/ZpHIlD2uYK86bqHIlDzubSTUIUhFWRS7Vaq8glKYWBI7GKXHpvKtOyuVZOWMLDv2WdicwgfnOo5yod55IoIoOFzweqIlc5Lp9AAg0db2FEHBAciZJxXkWugDgjv2pzaW0xoWBKmLhKemgMNptL8GHQDQUvVpFLNNCQI5HMCZmgUL/9oPUWhpmsoo+xanMFJDkSmYqHnTm97qEhUlgCIR/fllau/3IL5bFphbGeqsgVOllY1ohmfJhNgZtzDX5vISMuDlhFLlkj5AouyFEH2LlRRS5QceQeQlXk0iIXC+ZQJbqKXCEUpAkrGL05d38qPyteT6HyJGAdSBTjHInSN0Fx61BFLkFuD3Fvoc6RyHw9pLG+SkPT5pK9qbp+iYOjnkumCG9heBwQK9GSsOLZjUtaCOqntMJtsNhcjKjurLRC20K6P4XrtKUTLCNAjfp6qOUOECagexW5OFtMddOTpkx0w2ym3Z8i6rkUTY68UFEGC9fkToawKnKBLcbcqpJMAotVC23CB9V1KiM1NlhLINrxT3O73lYi9wly4X1FRsWdXkMHXUUurU1atblIiwhM0NoA+YFI244qcvHINfgqkfsKuZQMFtzGi7QH07Q32QJ6aERnxUfGucrJYKnaXGEZLCCSkQQiuF61uXTe1CpyychFCRkQpkkaCQ7NOJdA4XHAqs2lIhdRmP2QbupV5JLgXB+SVlUlZogMMptL5/wD7dkipiKYjYHlqJuxweotDEcu8I6wuWA2PNmRqtbIu2F5CvPz0r6F8EEh7sZmm6oWfBdV6BE2MN5C2VNI1Uro2CxAGKQDhQbSKrxE49iK72ET+xZqG4kQXVfp/sTZVpVWDVSRKwy5QitTq8hFIAiq4sNoCCNXYJNSOSSeFzbkkStQYri5qCIXm5bAJqVEIaxCeCIU2XFXpUCx4jiVP5+LiUDN9h8o5OIzWIA2r1NOBiDOVU69G2OgYM9h0ijPkYqFIOp5TbDSkyU34zOj+f2n2xZltd2U5nmzjnMpQBThTSWnNuvnRUqAZxRmjm2WWfGMelHvps2lkudBdXYPOptL602FBw+vja8Q1LZ0m0vNvUQMB5MQFi1RWYcnVaHs1cmSfVmJHJFbCAtYSe4lRnef6EBV5NKBE60i1F8b0shFtB3TJI7E0vC0pdVzbQpyBUqAVv8bMt7C6Dgg7DkFwoY8cgXe1CpyRZwCQzeZwkBD3uZiroQqckXlXjJHomBeavfckLG5aAapwjnStEhvGBo2l+xNpUQZqIpcEXFAFtZQeUtybfA0uGwu2ZsqM1AVuTibvCybVGcSC+J8M8+Kr8RbyO8TaXJoZarq0qgilzQnVeTSeS50jcaBBnucK0i+KQnfVeQKi0mgjMSwvIXP/ZSTzfP8sipy8YRCGdL26iPkYvsbcmuiTpaUSG89l6CScS6UHUZT+8rNvQQaKORiSaHKhITPSKlL5JO0ElmbWxjmLQxSVTXIFYTdy3IksjiXkNwJ08seV/cwkLgPFWgCS7G10cg/GpQJSxjVxfnR04ZnxbOx8ZXIDLk068OHwLQUEuci0M9Ni5CbJrVbxHafVM6A/1SnmVJ58k+eOnyqbHScC94gzw/nSBSmAZlk5AXl3PgQPoC9KCTtwnRRVuBz1aL4TJoL7UqEuYCpssLquULHQwcmbWt1YOXyh7qEKtFyYzm7mU4di9cGw6CPLw6svKziMkRjMD/0zfyMkUws0koI/SnPj2qq8YS/8/8ATGhHlyuPxBQAAAAASUVORK5CYII="}, "icon-512.png": {"t": "image/png", "b64": 1, "d": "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"}};
export default __worker;
