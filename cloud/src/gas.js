// Перехідник: сервіси Google Apps Script поверх даних у памʼяті Durable Object (взято з ОСББ «Гавань», доповнено для «Місто Світла»).
// Code.gs виконується без змін: SpreadsheetApp / PropertiesService / CacheService / Utilities / UrlFetchApp ...
// Дані: wb = { sheets: Map(name -> { rows: any[][] }), props: Map, dirty: Set(name), pdirty: Set(key) }.

// ---------- дати: у сховищі {"$d": iso} ----------
export function revive(v) {
  if (v && typeof v === 'object' && !Array.isArray(v) && v.$d) return new Date(v.$d);
  return v;
}
export function pack(v) { return v instanceof Date ? { $d: v.toISOString() } : v; }

// «Місто Світла» тримає всі аркуші в текстовому форматі (setNumberFormat('@')), тож рядки лишаються рядками
function cell(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string') return v;
  if (typeof v === 'boolean' || typeof v === 'number' || v instanceof Date) return v;
  return String(v);
}

// ---------- SpreadsheetApp ----------
function makeSheet(wb, name) {
  const S = () => wb.sheets.get(name);
  const width = () => S().rows.reduce((m, r) => Math.max(m, r.length), 0);
  const pad = (r, n) => { const o = r.slice(0, n); while (o.length < n) o.push(''); return o; };
  const touch = () => wb.dirty.add(name);
  // аркуші, які веде бот (мешканці, запрошення): зміни застосунку дублюємо в Google-таблицю операціями
  const rop = (o) => { if (wb.remote && wb.remote.has(name)) wb.rops.push(Object.assign({ sheet: name }, o)); };
  const sheet = {
    getName: () => name,
    setName: (n) => { const d = wb.sheets.get(name); wb.sheets.delete(name); wb.sheets.set(n, d); wb.dirty.add(n); wb.dropped.add(name); name = n; return sheet; },
    getLastRow: () => { const R = S().rows; let i = R.length; while (i > 0 && R[i - 1].every(x => x === '' || x === null || x === undefined)) i--; return i; },
    getLastColumn: () => width(),
    getMaxRows: () => Math.max(1000, S().rows.length),
    getMaxColumns: () => Math.max(26, width()),
    setFrozenRows: () => sheet,
    getDataRange: () => sheet.getRange(1, 1, Math.max(1, sheet.getLastRow()), Math.max(1, width())),
    getRange: (r, c, nr, nc) => makeRange(r, c, nr || 1, nc || 1),
    appendRow: (arr) => { const R = S().rows; R.length = sheet.getLastRow(); R.push(arr.map(cell)); touch(); rop({ op: 'append', row: arr }); return sheet; },
    deleteRow: (i) => { S().rows.splice(i - 1, 1); touch(); rop({ op: 'del', r: i, n: 1 }); },
    deleteRows: (i, n) => { S().rows.splice(i - 1, n); touch(); rop({ op: 'del', r: i, n: n }); },
    insertRowBefore: (i) => { S().rows.splice(i - 1, 0, []); touch(); return sheet; },
    clear: () => { S().rows = []; touch(); return sheet; },
    clearContents: () => { S().rows = []; touch(); return sheet; },
    copyTo: () => { let n = 'Копія ' + name, k = 1; while (wb.sheets.has(n)) n = 'Копія ' + name + ' ' + (++k); wb.sheets.set(n, { rows: S().rows.map(r => r.slice()) }); wb.dirty.add(n); return makeSheet(wb, n); },
    autoResizeColumns: () => sheet, setColumnWidth: () => sheet, hideSheet: () => sheet,
  };
  function makeRange(r, c, nr, nc) {
    const R = () => S().rows;
    const grow = () => { const rows = R(); while (rows.length < r - 1 + nr) rows.push([]); };
    const range = {
      getValues: () => { const out = []; for (let i = 0; i < nr; i++) { const row = R()[r - 1 + i] || []; const o = []; for (let j = 0; j < nc; j++) { const v = row[c - 1 + j]; o.push(v === undefined || v === null ? '' : v); } out.push(o); } return out; },
      getDisplayValues: () => range.getValues().map(row => row.map(v => v instanceof Date ? v.toISOString() : String(v))),
      getValue: () => range.getValues()[0][0],
      setValues: (vals) => { rop({ op: 'set', r: r, c: c, v: vals }); grow(); for (let i = 0; i < nr; i++) { const row = R()[r - 1 + i]; for (let j = 0; j < nc; j++) { while (row.length < c - 1 + j) row.push(''); row[c - 1 + j] = cell(vals[i][j]); } } touch(); return range; },
      setValue: (v) => { rop({ op: 'set', r: r, c: c, v: Array.from({ length: nr }, () => Array.from({ length: nc }, () => v)) }); grow(); for (let i = 0; i < nr; i++) { const row = R()[r - 1 + i]; for (let j = 0; j < nc; j++) { while (row.length < c - 1 + j) row.push(''); row[c - 1 + j] = cell(v); } } touch(); return range; },
      clearContent: () => { rop({ op: 'set', r: r, c: c, v: Array.from({ length: nr }, () => Array.from({ length: nc }, () => '')) }); for (let i = 0; i < nr; i++) { const row = R()[r - 1 + i]; if (!row) continue; for (let j = 0; j < nc; j++) if (row.length > c - 1 + j) row[c - 1 + j] = ''; } touch(); return range; },
      clear: () => range.clearContent(),
      getRow: () => r, getColumn: () => c, getNumRows: () => nr, getNumColumns: () => nc, getLastRow: () => r + nr - 1,
      setNumberFormat: () => range, setFontWeight: () => range, setBackground: () => range,
    };
    return range;
  }
  return sheet;
}
function makeSpreadsheet(wb) {
  const ss = {
    getSheetByName: (n) => wb.sheets.has(n) ? makeSheet(wb, n) : null,
    insertSheet: (n) => { if (!wb.sheets.has(n)) { wb.sheets.set(n, { rows: [] }); wb.dirty.add(n); } return makeSheet(wb, n); },
    getSheets: () => [...wb.sheets.keys()].map(n => makeSheet(wb, n)),
    deleteSheet: (s) => { wb.sheets.delete(s.getName()); wb.dropped.add(s.getName()); },
    getId: () => 'cloud',
  };
  return ss;
}

// ---------- PropertiesService ----------
function makeProps(wb) {
  const P = {
    getProperty: (k) => wb.props.has(k) ? wb.props.get(k) : null,
    setProperty: (k, v) => { wb.props.set(k, String(v)); wb.pdirty.add(k); return P; },
    deleteProperty: (k) => { wb.props.delete(k); wb.pdirty.add(k); return P; },
    getProperties: () => Object.fromEntries(wb.props),
    getKeys: () => [...wb.props.keys()],
    setProperties: (o) => { Object.keys(o).forEach(k => P.setProperty(k, o[k])); return P; },
  };
  return P;
}

// ---------- CacheService: памʼять Durable Object (один екземпляр на будинок — значення спільні) ----------
function makeCache(mem) {
  const now = () => Date.now();
  // ключі «v:…» — кеш аркушів із Code.gs: тут дані й так у памʼяті, тож цей кеш вимикаємо (інакше застарілі дані)
  const get = (k) => { if (/^v:/.test(k)) return null; const e = mem.get(k); if (!e) return null; if (e.exp < now()) { mem.delete(k); return null; } return e.v; };
  const C = {
    get, put: (k, v, ttl) => { if (/^v:/.test(k)) return; mem.set(k, { v: String(v), exp: now() + (ttl || 600) * 1000 }); },
    getAll: (keys) => { const o = {}; keys.forEach(k => { const v = get(k); if (v !== null) o[k] = v; }); return o; },
    putAll: (o, ttl) => Object.keys(o).forEach(k => C.put(k, o[k], ttl)),
    remove: (k) => mem.delete(k), removeAll: (keys) => keys.forEach(k => mem.delete(k)),
  };
  return C;
}

// ---------- байти (як у Apps Script: масив чисел -128..127) ----------
const signed = (u8) => Array.from(u8, b => (b > 127 ? b - 256 : b));
const toU8 = (a) => a instanceof Uint8Array ? a : Uint8Array.from(a, b => b & 255);
const utf8 = (s) => signed(new TextEncoder().encode(String(s)));
function b64enc(bytes) { let s = ''; const u = toU8(bytes); for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return btoa(s); }
function b64dec(str) { const s = atob(String(str).replace(/-/g, '+').replace(/_/g, '/')); const u = new Uint8Array(s.length); for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i); return signed(u); }

// ---------- SHA-256 / HMAC (синхронно, бо Code.gs синхронний) ----------
const K = new Uint32Array([0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5, 0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174, 0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da, 0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967, 0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85, 0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070, 0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3, 0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2]);
export function sha256(msg) {
  const m = toU8(msg), l = m.length, n = ((l + 9 + 63) >> 6) << 6, b = new Uint8Array(n);
  b.set(m); b[l] = 0x80; const bits = l * 8; for (let i = 0; i < 8; i++) b[n - 1 - i] = Math.floor(bits / Math.pow(2, 8 * i)) & 255;
  const H = new Uint32Array([0x6a09e667, 0xbb67ae85, 0x3c6ef372, 0xa54ff53a, 0x510e527f, 0x9b05688c, 0x1f83d9ab, 0x5be0cd19]), W = new Uint32Array(64);
  const rr = (x, k) => (x >>> k) | (x << (32 - k));
  for (let o = 0; o < n; o += 64) {
    for (let i = 0; i < 16; i++) W[i] = (b[o + 4 * i] << 24) | (b[o + 4 * i + 1] << 16) | (b[o + 4 * i + 2] << 8) | b[o + 4 * i + 3];
    for (let i = 16; i < 64; i++) { const s0 = rr(W[i - 15], 7) ^ rr(W[i - 15], 18) ^ (W[i - 15] >>> 3), s1 = rr(W[i - 2], 17) ^ rr(W[i - 2], 19) ^ (W[i - 2] >>> 10); W[i] = (W[i - 16] + s0 + W[i - 7] + s1) >>> 0; }
    let [a, bb, c, d, e, f, g, h] = H;
    for (let i = 0; i < 64; i++) { const S1 = rr(e, 6) ^ rr(e, 11) ^ rr(e, 25), ch = (e & f) ^ (~e & g), t1 = (h + S1 + ch + K[i] + W[i]) >>> 0, S0 = rr(a, 2) ^ rr(a, 13) ^ rr(a, 22), mj = (a & bb) ^ (a & c) ^ (bb & c), t2 = (S0 + mj) >>> 0; h = g; g = f; f = e; e = (d + t1) >>> 0; d = c; c = bb; bb = a; a = (t1 + t2) >>> 0; }
    H[0] += a; H[1] += bb; H[2] += c; H[3] += d; H[4] += e; H[5] += f; H[6] += g; H[7] += h;
  }
  const out = new Uint8Array(32); for (let i = 0; i < 8; i++) { out[4 * i] = H[i] >>> 24; out[4 * i + 1] = (H[i] >>> 16) & 255; out[4 * i + 2] = (H[i] >>> 8) & 255; out[4 * i + 3] = H[i] & 255; }
  return out;
}
export function hmac(key, msg) {
  let k = toU8(typeof key === 'string' ? utf8(key) : key); if (k.length > 64) k = sha256(k);
  const kp = new Uint8Array(64); kp.set(k); const ip = kp.map(x => x ^ 0x36), op = kp.map(x => x ^ 0x5c), m = toU8(typeof msg === 'string' ? utf8(msg) : msg);
  const inner = new Uint8Array(64 + m.length); inner.set(ip); inner.set(m, 64);
  const ih = sha256(inner), outer = new Uint8Array(96); outer.set(op); outer.set(ih, 64);
  return sha256(outer);
}

// ---------- дата за київським часом ----------
function parts(d, tz) {
  const f = new Intl.DateTimeFormat('en-GB', { timeZone: tz || 'Europe/Kiev', year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', weekday: 'short', hourCycle: 'h23' });
  const o = {}; f.formatToParts(d).forEach(p => o[p.type] = p.value); o.u = String({ Mon: 1, Tue: 2, Wed: 3, Thu: 4, Fri: 5, Sat: 6, Sun: 7 }[o.weekday]); return o;
}
function formatDate(d, tz, fmt) {
  const p = parts(new Date(d), tz);
  return String(fmt).replace(/yyyy|MM|dd|HH|mm|ss|d|H|u/g, t => ({ yyyy: p.year, MM: p.month, dd: p.day, HH: p.hour, mm: p.minute, ss: p.second, d: String(Number(p.day)), H: String(Number(p.hour)), u: p.u })[t]);
}
function tzOffsetMin(tz, at) { const p = parts(new Date(at), tz); const asUtc = Date.UTC(+p.year, +p.month - 1, +p.day, +p.hour, +p.minute, +p.second); return (asUtc - at) / 60000; }
function parseDate(s, tz, fmt) {
  const idx = {}; let re = ''; String(fmt).replace(/yyyy|MM|dd|HH|mm|ss|./g, t => { if (/^(yyyy|MM|dd|HH|mm|ss)$/.test(t)) { idx[t] = Object.keys(idx).length + 1; re += '(\\d+)'; } else re += t.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); return t; });
  const m = String(s).match(new RegExp('^' + re)); if (!m) return new Date(NaN);
  const g = k => idx[k] ? Number(m[idx[k]]) : 0;
  const utc = Date.UTC(g('yyyy'), (g('MM') || 1) - 1, g('dd') || 1, g('HH'), g('mm'), g('ss'));
  return new Date(utc - tzOffsetMin(tz, utc) * 60000);
}

// ---------- Blob ----------
function makeBlob(data, type, name) {
  let bytes = typeof data === 'string' ? utf8(data) : Array.isArray(data) || data instanceof Uint8Array ? signed(toU8(data)) : [];
  const B = {
    getBytes: () => bytes.slice(), getContentType: () => type || 'application/octet-stream', setContentType: (t) => { type = t; return B; },
    getName: () => name || '', setName: (n) => { name = n; return B; },
    getDataAsString: (cs) => { const u = toU8(bytes); if (cs && /iso-8859-1|latin/i.test(cs)) { let s = ''; for (let i = 0; i < u.length; i += 0x8000) s += String.fromCharCode.apply(null, u.subarray(i, i + 0x8000)); return s; } return new TextDecoder().decode(u); },
    getAs: () => B, copyBlob: () => makeBlob(bytes, type, name),
  };
  return B;
}

// ---------- UrlFetchApp: запити ставимо в чергу й виконуємо після відповіді (Telegram тощо) ----------
// Синхронно повертаємо «ok». Для заздалегідь отриманих адрес (RSS для «Цифри дня») — справжня відповідь з prefetched.
function makeFetch(queue, prefetched) {
  const resp = (code, text) => ({ getResponseCode: () => code, getContentText: () => text, getBlob: () => makeBlob(text) });
  const one = (url, o) => {
    if (prefetched && prefetched.has(url)) { const r = prefetched.get(url); return resp(r.code, r.text); }
    queue.push({ url, o: o || {} });
    return resp(200, '{"ok":true,"result":{"message_id":0}}');
  };
  return { fetch: one, fetchAll: (reqs) => reqs.map(r => one(r.url, r)) };
}

// виконати чергу запитів (Telegram: не більше ~25/с, повтор при 429)
export async function flushFetches(queue) {
  for (let i = 0; i < queue.length; i++) {
    const { url, o } = queue[i];
    const init = { method: (o.method || 'get').toUpperCase(), headers: Object.assign({}, o.headers || {}) };
    if (o.payload !== undefined) {
      if (typeof o.payload === 'string') { init.body = o.payload; if (o.contentType) init.headers['content-type'] = o.contentType; }
      else {   // multipart (sendDocument з файлом) або form
        const fd = new FormData();
        Object.keys(o.payload).forEach(k => { const v = o.payload[k]; if (v && typeof v === 'object' && v.getBytes) fd.append(k, new Blob([toU8(v.getBytes())], { type: v.getContentType() }), v.getName() || 'file'); else fd.append(k, String(v)); });
        init.body = fd;
      }
    }
    for (let t = 0; t < 3; t++) {
      try { const r = await fetch(url, init); if (r.status !== 429) break; const j = await r.json().catch(() => ({})); await new Promise(res => setTimeout(res, ((j.parameters && j.parameters.retry_after) || 2) * 1000)); }
      catch (e) { break; }
    }
    if (/api\.telegram\.org/.test(url) && i % 25 === 24) await new Promise(res => setTimeout(res, 1000));
  }
}

// ---------- зібрати глобали для Code.gs ----------
export function makeGlobals(wb, ctx) {
  const queue = ctx.queue;
  const ss = makeSpreadsheet(wb), props = makeProps(wb), cache = makeCache(ctx.mem);
  const fetchShim = makeFetch(queue, ctx.prefetched);
  const NEEDS_GOOGLE = (what) => { const e = new Error('NEEDS_GOOGLE:' + what); e.needsGoogle = true; throw e; };
  const triggers = ctx.triggers;   // {fn, at}
  return {
    SpreadsheetApp: { openById: () => ss, getActive: () => ss, getActiveSpreadsheet: () => ss },
    PropertiesService: { getScriptProperties: () => props },
    CacheService: { getScriptCache: () => cache },
    LockService: { getScriptLock: () => ({ waitLock() {}, tryLock: () => true, releaseLock() {} }) },
    HtmlService: { createHtmlOutput: (s) => ({ _text: String(s || ''), _mime: 'text/html', setMimeType() { return this; }, getContent() { return this._text; } }) },
    ContentService: { MimeType: { JSON: 'application/json', TEXT: 'text/plain', ICAL: 'text/calendar' }, createTextOutput: (s) => { const o = { _text: String(s), _mime: 'text/plain', setMimeType: (m) => { o._mime = m; return o; }, getContent: () => o._text }; return o; } },
    UrlFetchApp: fetchShim,
    Utilities: {
      formatDate, parseDate, sleep: () => {}, getUuid: () => crypto.randomUUID(),
      base64Encode: (b) => b64enc(typeof b === 'string' ? utf8(b) : b), base64Decode: b64dec, base64EncodeWebSafe: (b) => b64enc(typeof b === 'string' ? utf8(b) : b).replace(/\+/g, '-').replace(/\//g, '_'),
      computeHmacSha256Signature: (msg, key) => signed(hmac(key, msg)),
      computeDigest: (alg, s) => signed(sha256(typeof s === 'string' ? utf8(s) : s)), DigestAlgorithm: { SHA_256: 'sha256', MD5: 'sha256' },
      newBlob: makeBlob, unzip: () => NEEDS_GOOGLE('unzip'), Charset: { UTF_8: 'UTF-8' },
    },
    ScriptApp: {
      getProjectTriggers: () => [], deleteTrigger: () => {},
      newTrigger: (fn) => { const t = { timeBased: () => t, after: (ms) => { triggers.push({ fn, at: Date.now() + ms }); return t; }, everyMinutes: () => t, everyHours: () => t, everyDays: () => t, atHour: () => t, create: () => t }; return t; },
    },
    LanguageApp: { translate: (s) => s },
    DriveApp: new Proxy({}, { get: (_, k) => k === 'Access' || k === 'Permission' ? {} : () => NEEDS_GOOGLE('DriveApp.' + String(k)) }),
    DocumentApp: new Proxy({}, { get: (_, k) => k === 'HorizontalAlignment' || k === 'ParagraphHeading' ? {} : () => NEEDS_GOOGLE('DocumentApp.' + String(k)) }),
    Logger: { log: (x) => console.log(x) },
    Session: { getScriptTimeZone: () => 'Europe/Kiev' },
  };
}
