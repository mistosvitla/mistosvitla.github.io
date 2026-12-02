var __defProp = Object.defineProperty;
var __name = (target, value) => __defProp(target, "name", { value, configurable: true });

// src/index.js
import { DurableObject } from "cloudflare:workers";

// src/gas.js
function revive(v) {
  if (v && typeof v === "object" && !Array.isArray(v) && v.$d) return new Date(v.$d);
  return v;
}
__name(revive, "revive");
function cell(v) {
  if (v === null || v === void 0) return "";
  if (typeof v === "string") return v;
  if (typeof v === "boolean" || typeof v === "number" || v instanceof Date) return v;
  return String(v);
}
__name(cell, "cell");
function makeSheet(wb, name) {
  const S = /* @__PURE__ */ __name(() => wb.sheets.get(name), "S");
  const width = /* @__PURE__ */ __name(() => S().rows.reduce((m, r) => Math.max(m, r.length), 0), "width");
  const pad = /* @__PURE__ */ __name((r, n) => {
    const o = r.slice(0, n);
    while (o.length < n) o.push("");
    return o;
  }, "pad");
  const touch = /* @__PURE__ */ __name(() => wb.dirty.add(name), "touch");
  const rop = /* @__PURE__ */ __name((o) => {
    if (wb.remote && wb.remote.has(name)) wb.rops.push(Object.assign({ sheet: name }, o));
  }, "rop");
  const sheet = {
    getName: /* @__PURE__ */ __name(() => name, "getName"),
    setName: /* @__PURE__ */ __name((n) => {
      const d = wb.sheets.get(name);
      wb.sheets.delete(name);
      wb.sheets.set(n, d);
      wb.dirty.add(n);
      wb.dropped.add(name);
      name = n;
      return sheet;
    }, "setName"),
    getLastRow: /* @__PURE__ */ __name(() => {
      const R = S().rows;
      let i = R.length;
      while (i > 0 && R[i - 1].every((x) => x === "" || x === null || x === void 0)) i--;
      return i;
    }, "getLastRow"),
    getLastColumn: /* @__PURE__ */ __name(() => width(), "getLastColumn"),
    getMaxRows: /* @__PURE__ */ __name(() => Math.max(1e3, S().rows.length), "getMaxRows"),
    getMaxColumns: /* @__PURE__ */ __name(() => Math.max(26, width()), "getMaxColumns"),
    setFrozenRows: /* @__PURE__ */ __name(() => sheet, "setFrozenRows"),
    getDataRange: /* @__PURE__ */ __name(() => sheet.getRange(1, 1, Math.max(1, sheet.getLastRow()), Math.max(1, width())), "getDataRange"),
    getRange: /* @__PURE__ */ __name((r, c, nr, nc) => makeRange(r, c, nr || 1, nc || 1), "getRange"),
    appendRow: /* @__PURE__ */ __name((arr) => {
      const R = S().rows;
      R.length = sheet.getLastRow();
      R.push(arr.map(cell));
      touch();
      rop({ op: "append", row: arr });
      return sheet;
    }, "appendRow"),
    deleteRow: /* @__PURE__ */ __name((i) => {
      S().rows.splice(i - 1, 1);
      touch();
      rop({ op: "del", r: i, n: 1 });
    }, "deleteRow"),
    deleteRows: /* @__PURE__ */ __name((i, n) => {
      S().rows.splice(i - 1, n);
      touch();
      rop({ op: "del", r: i, n });
    }, "deleteRows"),
    insertRowBefore: /* @__PURE__ */ __name((i) => {
      S().rows.splice(i - 1, 0, []);
      touch();
      return sheet;
    }, "insertRowBefore"),
    clear: /* @__PURE__ */ __name(() => {
      S().rows = [];
      touch();
      return sheet;
    }, "clear"),
    clearContents: /* @__PURE__ */ __name(() => {
      S().rows = [];
      touch();
      return sheet;
    }, "clearContents"),
    copyTo: /* @__PURE__ */ __name(() => {
      let n = "\u041A\u043E\u043F\u0456\u044F " + name, k = 1;
      while (wb.sheets.has(n)) n = "\u041A\u043E\u043F\u0456\u044F " + name + " " + ++k;
      wb.sheets.set(n, { rows: S().rows.map((r) => r.slice()) });
      wb.dirty.add(n);
      return makeSheet(wb, n);
    }, "copyTo"),
    autoResizeColumns: /* @__PURE__ */ __name(() => sheet, "autoResizeColumns"),
    setColumnWidth: /* @__PURE__ */ __name(() => sheet, "setColumnWidth"),
    hideSheet: /* @__PURE__ */ __name(() => sheet, "hideSheet")
  };
  function makeRange(r, c, nr, nc) {
    const R = /* @__PURE__ */ __name(() => S().rows, "R");
    const grow = /* @__PURE__ */ __name(() => {
      const rows = R();
      while (rows.length < r - 1 + nr) rows.push([]);
    }, "grow");
    const range = {
      getValues: /* @__PURE__ */ __name(() => {
        const out = [];
        for (let i = 0; i < nr; i++) {
          const row = R()[r - 1 + i] || [];
          const o = [];
          for (let j = 0; j < nc; j++) {
            const v = row[c - 1 + j];
            o.push(v === void 0 || v === null ? "" : v);
          }
          out.push(o);
        }
        return out;
      }, "getValues"),
      getDisplayValues: /* @__PURE__ */ __name(() => range.getValues().map((row) => row.map((v) => v instanceof Date ? v.toISOString() : String(v))), "getDisplayValues"),
      getValue: /* @__PURE__ */ __name(() => range.getValues()[0][0], "getValue"),
      setValues: /* @__PURE__ */ __name((vals) => {
        rop({ op: "set", r, c, v: vals });
        grow();
        for (let i = 0; i < nr; i++) {
          const row = R()[r - 1 + i];
          for (let j = 0; j < nc; j++) {
            while (row.length < c - 1 + j) row.push("");
            row[c - 1 + j] = cell(vals[i][j]);
          }
        }
        touch();
        return range;
      }, "setValues"),
      setValue: /* @__PURE__ */ __name((v) => {
        rop({ op: "set", r, c, v: Array.from({ length: nr }, () => Array.from({ length: nc }, () => v)) });
        grow();
        for (let i = 0; i < nr; i++) {
          const row = R()[r - 1 + i];
          for (let j = 0; j < nc; j++) {
            while (row.length < c - 1 + j) row.push("");
            row[c - 1 + j] = cell(v);
          }
        }
        touch();
        return range;
      }, "setValue"),
      clearContent: /* @__PURE__ */ __name(() => {
        rop({ op: "set", r, c, v: Array.from({ length: nr }, () => Array.from({ length: nc }, () => "")) });
        for (let i = 0; i < nr; i++) {
          const row = R()[r - 1 + i];
          if (!row) continue;
          for (let j = 0; j < nc; j++) if (row.length > c - 1 + j) row[c - 1 + j] = "";
        }
        touch();
        return range;
      }, "clearContent"),
      clear: /* @__PURE__ */ __name(() => range.clearContent(), "clear"),
      getRow: /* @__PURE__ */ __name(() => r, "getRow"),
      getColumn: /* @__PURE__ */ __name(() => c, "getColumn"),
      getNumRows: /* @__PURE__ */ __name(() => nr, "getNumRows"),
      getNumColumns: /* @__PURE__ */ __name(() => nc, "getNumColumns"),
      getLastRow: /* @__PURE__ */ __name(() => r + nr - 1, "getLastRow"),
      setNumberFormat: /* @__PURE__ */ __name(() => range, "setNumberFormat"),
      setFontWeight: /* @__PURE__ */ __name(() => range, "setFontWeight"),
      setBackground: /* @__PURE__ */ __name(() => range, "setBackground")
    };
    return range;
  }
  __name(makeRange, "makeRange");
  return sheet;
}
__name(makeSheet, "makeSheet");
function makeSpreadsheet(wb) {
  const ss = {
    getSheetByName: /* @__PURE__ */ __name((n) => wb.sheets.has(n) ? makeSheet(wb, n) : null, "getSheetByName"),
    insertSheet: /* @__PURE__ */ __name((n) => {
      if (!wb.sheets.has(n)) {
        wb.sheets.set(n, { rows: [] });
        wb.dirty.add(n);
      }
      return makeSheet(wb, n);
    }, "insertSheet"),
    getSheets: /* @__PURE__ */ __name(() => [...wb.sheets.keys()].map((n) => makeSheet(wb, n)), "getSheets"),
    deleteSheet: /* @__PURE__ */ __name((s) => {
      wb.sheets.delete(s.getName());
      wb.dropped.add(s.getName());
    }, "deleteSheet"),
    getId: /* @__PURE__ */ __name(() => "cloud", "getId")
  };
  return ss;
}
__name(makeSpreadsheet, "makeSpreadsheet");
function makeProps(wb) {
  const P = {
    getProperty: /* @__PURE__ */ __name((k) => wb.props.has(k) ? wb.props.get(k) : null, "getProperty"),
    setProperty: /* @__PURE__ */ __name((k, v) => {
      wb.props.set(k, String(v));
      wb.pdirty.add(k);
      return P;
    }, "setProperty"),
    deleteProperty: /* @__PURE__ */ __name((k) => {
      wb.props.delete(k);
      wb.pdirty.add(k);
      return P;
    }, "deleteProperty"),
    getProperties: /* @__PURE__ */ __name(() => Object.fromEntries(wb.props), "getProperties"),
    getKeys: /* @__PURE__ */ __name(() => [...wb.props.keys()], "getKeys"),
    setProperties: /* @__PURE__ */ __name((o) => {
      Object.keys(o).forEach((k) => P.setProperty(k, o[k]));
      return P;
    }, "setProperties")
  };
  return P;
}
__name(makeProps, "makeProps");
function makeCache(mem) {
  const now = /* @__PURE__ */ __name(() => Date.now(), "now");
  const get = /* @__PURE__ */ __name((k) => {
    if (/^v:/.test(k)) return null;
    const e = mem.get(k);
    if (!e) return null;
    if (e.exp < now()) {
      mem.delete(k);
      return null;
    }
    return e.v;
  }, "get");
  const C = {
    get,
    put: /* @__PURE__ */ __name((k, v, ttl) => {
      if (/^v:/.test(k)) return;
      mem.set(k, { v: String(v), exp: now() + (ttl || 600) * 1e3 });
    }, "put"),
    getAll: /* @__PURE__ */ __name((keys) => {
      const o = {};
      keys.forEach((k) => {
        const v = get(k);
        if (v !== null) o[k] = v;
      });
      return o;
    }, "getAll"),
    putAll: /* @__PURE__ */ __name((o, ttl) => Object.keys(o).forEach((k) => C.put(k, o[k], ttl)), "putAll"),
    remove: /* @__PURE__ */ __name((k) => mem.delete(k), "remove"),
    removeAll: /* @__PURE__ */ __name((keys) => keys.forEach((k) => mem.delete(k)), "removeAll")
  };
  return C;
}
__name(makeCache, "makeCache");
var signed = /* @__PURE__ */ __name((u8) => Array.from(u8, (b) => b > 127 ? b - 256 : b), "signed");
var toU8 = /* @__PURE__ */ __name((a) => a instanceof Uint8Array ? a : Uint8Array.from(a, (b) => b & 255), "toU8");
var utf8 = /* @__PURE__ */ __name((s) => signed(new TextEncoder().encode(String(s))), "utf8");
function b64enc(bytes) {
  let s = "";
  const u = toU8(bytes);
  for (let i = 0; i < u.length; i += 32768) s += String.fromCharCode.apply(null, u.subarray(i, i + 32768));
  return btoa(s);
}
__name(b64enc, "b64enc");
function b64dec(str) {
  const s = atob(String(str).replace(/-/g, "+").replace(/_/g, "/"));
  const u = new Uint8Array(s.length);
  for (let i = 0; i < s.length; i++) u[i] = s.charCodeAt(i);
  return signed(u);
}
__name(b64dec, "b64dec");
var K = new Uint32Array([1116352408, 1899447441, 3049323471, 3921009573, 961987163, 1508970993, 2453635748, 2870763221, 3624381080, 310598401, 607225278, 1426881987, 1925078388, 2162078206, 2614888103, 3248222580, 3835390401, 4022224774, 264347078, 604807628, 770255983, 1249150122, 1555081692, 1996064986, 2554220882, 2821834349, 2952996808, 3210313671, 3336571891, 3584528711, 113926993, 338241895, 666307205, 773529912, 1294757372, 1396182291, 1695183700, 1986661051, 2177026350, 2456956037, 2730485921, 2820302411, 3259730800, 3345764771, 3516065817, 3600352804, 4094571909, 275423344, 430227734, 506948616, 659060556, 883997877, 958139571, 1322822218, 1537002063, 1747873779, 1955562222, 2024104815, 2227730452, 2361852424, 2428436474, 2756734187, 3204031479, 3329325298]);
function sha256(msg) {
  const m = toU8(msg), l = m.length, n = l + 9 + 63 >> 6 << 6, b = new Uint8Array(n);
  b.set(m);
  b[l] = 128;
  const bits = l * 8;
  for (let i = 0; i < 8; i++) b[n - 1 - i] = Math.floor(bits / Math.pow(2, 8 * i)) & 255;
  const H = new Uint32Array([1779033703, 3144134277, 1013904242, 2773480762, 1359893119, 2600822924, 528734635, 1541459225]), W = new Uint32Array(64);
  const rr = /* @__PURE__ */ __name((x, k) => x >>> k | x << 32 - k, "rr");
  for (let o = 0; o < n; o += 64) {
    for (let i = 0; i < 16; i++) W[i] = b[o + 4 * i] << 24 | b[o + 4 * i + 1] << 16 | b[o + 4 * i + 2] << 8 | b[o + 4 * i + 3];
    for (let i = 16; i < 64; i++) {
      const s0 = rr(W[i - 15], 7) ^ rr(W[i - 15], 18) ^ W[i - 15] >>> 3, s1 = rr(W[i - 2], 17) ^ rr(W[i - 2], 19) ^ W[i - 2] >>> 10;
      W[i] = W[i - 16] + s0 + W[i - 7] + s1 >>> 0;
    }
    let [a, bb, c, d, e, f, g, h] = H;
    for (let i = 0; i < 64; i++) {
      const S1 = rr(e, 6) ^ rr(e, 11) ^ rr(e, 25), ch = e & f ^ ~e & g, t1 = h + S1 + ch + K[i] + W[i] >>> 0, S0 = rr(a, 2) ^ rr(a, 13) ^ rr(a, 22), mj = a & bb ^ a & c ^ bb & c, t2 = S0 + mj >>> 0;
      h = g;
      g = f;
      f = e;
      e = d + t1 >>> 0;
      d = c;
      c = bb;
      bb = a;
      a = t1 + t2 >>> 0;
    }
    H[0] += a;
    H[1] += bb;
    H[2] += c;
    H[3] += d;
    H[4] += e;
    H[5] += f;
    H[6] += g;
    H[7] += h;
  }
  const out = new Uint8Array(32);
  for (let i = 0; i < 8; i++) {
    out[4 * i] = H[i] >>> 24;
    out[4 * i + 1] = H[i] >>> 16 & 255;
    out[4 * i + 2] = H[i] >>> 8 & 255;
    out[4 * i + 3] = H[i] & 255;
  }
  return out;
}
__name(sha256, "sha256");
function hmac(key, msg) {
  let k = toU8(typeof key === "string" ? utf8(key) : key);
  if (k.length > 64) k = sha256(k);
  const kp = new Uint8Array(64);
  kp.set(k);
  const ip = kp.map((x) => x ^ 54), op = kp.map((x) => x ^ 92), m = toU8(typeof msg === "string" ? utf8(msg) : msg);
  const inner = new Uint8Array(64 + m.length);
  inner.set(ip);
  inner.set(m, 64);
  const ih = sha256(inner), outer = new Uint8Array(96);
  outer.set(op);
  outer.set(ih, 64);
  return sha256(outer);
}
__name(hmac, "hmac");
function parts(d, tz) {
  const f = new Intl.DateTimeFormat("en-GB", { timeZone: tz || "Europe/Kiev", year: "numeric", month: "2-digit", day: "2-digit", hour: "2-digit", minute: "2-digit", second: "2-digit", weekday: "short", hourCycle: "h23" });
  const o = {};
  f.formatToParts(d).forEach((p) => o[p.type] = p.value);
  o.u = String({ Mon: 1, Tue: 2, Wed: 3, Thu: 4, Fri: 5, Sat: 6, Sun: 7 }[o.weekday]);
  return o;
}
__name(parts, "parts");
function formatDate(d, tz, fmt) {
  const p = parts(new Date(d), tz);
  return String(fmt).replace(/yyyy|MM|dd|HH|mm|ss|d|H|u/g, (t) => ({ yyyy: p.year, MM: p.month, dd: p.day, HH: p.hour, mm: p.minute, ss: p.second, d: String(Number(p.day)), H: String(Number(p.hour)), u: p.u })[t]);
}
__name(formatDate, "formatDate");
function tzOffsetMin(tz, at) {
  const p = parts(new Date(at), tz);
  const asUtc = Date.UTC(+p.year, +p.month - 1, +p.day, +p.hour, +p.minute, +p.second);
  return (asUtc - at) / 6e4;
}
__name(tzOffsetMin, "tzOffsetMin");
function parseDate(s, tz, fmt) {
  const idx = {};
  let re = "";
  String(fmt).replace(/yyyy|MM|dd|HH|mm|ss|./g, (t) => {
    if (/^(yyyy|MM|dd|HH|mm|ss)$/.test(t)) {
      idx[t] = Object.keys(idx).length + 1;
      re += "(\\d+)";
    } else re += t.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    return t;
  });
  const m = String(s).match(new RegExp("^" + re));
  if (!m) return /* @__PURE__ */ new Date(NaN);
  const g = /* @__PURE__ */ __name((k) => idx[k] ? Number(m[idx[k]]) : 0, "g");
  const utc = Date.UTC(g("yyyy"), (g("MM") || 1) - 1, g("dd") || 1, g("HH"), g("mm"), g("ss"));
  return new Date(utc - tzOffsetMin(tz, utc) * 6e4);
}
__name(parseDate, "parseDate");
function makeBlob(data, type, name) {
  let bytes = typeof data === "string" ? utf8(data) : Array.isArray(data) || data instanceof Uint8Array ? signed(toU8(data)) : [];
  const B = {
    getBytes: /* @__PURE__ */ __name(() => bytes.slice(), "getBytes"),
    getContentType: /* @__PURE__ */ __name(() => type || "application/octet-stream", "getContentType"),
    setContentType: /* @__PURE__ */ __name((t) => {
      type = t;
      return B;
    }, "setContentType"),
    getName: /* @__PURE__ */ __name(() => name || "", "getName"),
    setName: /* @__PURE__ */ __name((n) => {
      name = n;
      return B;
    }, "setName"),
    getDataAsString: /* @__PURE__ */ __name((cs) => {
      const u = toU8(bytes);
      if (cs && /iso-8859-1|latin/i.test(cs)) {
        let s = "";
        for (let i = 0; i < u.length; i += 32768) s += String.fromCharCode.apply(null, u.subarray(i, i + 32768));
        return s;
      }
      return new TextDecoder().decode(u);
    }, "getDataAsString"),
    getAs: /* @__PURE__ */ __name(() => B, "getAs"),
    copyBlob: /* @__PURE__ */ __name(() => makeBlob(bytes, type, name), "copyBlob")
  };
  return B;
}
__name(makeBlob, "makeBlob");
function makeFetch(queue, prefetched) {
  const resp = /* @__PURE__ */ __name((code, text) => ({ getResponseCode: /* @__PURE__ */ __name(() => code, "getResponseCode"), getContentText: /* @__PURE__ */ __name(() => text, "getContentText"), getBlob: /* @__PURE__ */ __name(() => makeBlob(text), "getBlob") }), "resp");
  const one = /* @__PURE__ */ __name((url, o) => {
    if (prefetched && prefetched.has(url)) {
      const r = prefetched.get(url);
      return resp(r.code, r.text);
    }
    queue.push({ url, o: o || {} });
    return resp(200, '{"ok":true,"result":{"message_id":0}}');
  }, "one");
  return { fetch: one, fetchAll: /* @__PURE__ */ __name((reqs) => reqs.map((r) => one(r.url, r)), "fetchAll") };
}
__name(makeFetch, "makeFetch");
async function flushFetches(queue) {
  for (let i = 0; i < queue.length; i++) {
    const { url, o } = queue[i];
    const init = { method: (o.method || "get").toUpperCase(), headers: Object.assign({}, o.headers || {}) };
    if (o.payload !== void 0) {
      if (typeof o.payload === "string") {
        init.body = o.payload;
        if (o.contentType) init.headers["content-type"] = o.contentType;
      } else {
        const fd = new FormData();
        Object.keys(o.payload).forEach((k) => {
          const v = o.payload[k];
          if (v && typeof v === "object" && v.getBytes) fd.append(k, new Blob([toU8(v.getBytes())], { type: v.getContentType() }), v.getName() || "file");
          else fd.append(k, String(v));
        });
        init.body = fd;
      }
    }
    for (let t = 0; t < 3; t++) {
      try {
        const r = await fetch(url, init);
        if (r.status !== 429) break;
        const j = await r.json().catch(() => ({}));
        await new Promise((res) => setTimeout(res, (j.parameters && j.parameters.retry_after || 2) * 1e3));
      } catch (e) {
        break;
      }
    }
    if (/api\.telegram\.org/.test(url) && i % 25 === 24) await new Promise((res) => setTimeout(res, 1e3));
  }
}
__name(flushFetches, "flushFetches");
function makeGlobals(wb, ctx) {
  const queue = ctx.queue;
  const ss = makeSpreadsheet(wb), props = makeProps(wb), cache = makeCache(ctx.mem);
  const fetchShim = makeFetch(queue, ctx.prefetched);
  const NEEDS_GOOGLE = /* @__PURE__ */ __name((what) => {
    const e = new Error("NEEDS_GOOGLE:" + what);
    e.needsGoogle = true;
    throw e;
  }, "NEEDS_GOOGLE");
  const triggers = ctx.triggers;
  return {
    SpreadsheetApp: { openById: /* @__PURE__ */ __name(() => ss, "openById"), getActive: /* @__PURE__ */ __name(() => ss, "getActive"), getActiveSpreadsheet: /* @__PURE__ */ __name(() => ss, "getActiveSpreadsheet") },
    PropertiesService: { getScriptProperties: /* @__PURE__ */ __name(() => props, "getScriptProperties") },
    CacheService: { getScriptCache: /* @__PURE__ */ __name(() => cache, "getScriptCache") },
    LockService: { getScriptLock: /* @__PURE__ */ __name(() => ({ waitLock() {
    }, tryLock: /* @__PURE__ */ __name(() => true, "tryLock"), releaseLock() {
    } }), "getScriptLock") },
    HtmlService: { createHtmlOutput: /* @__PURE__ */ __name((s) => ({ _text: String(s || ""), _mime: "text/html", setMimeType() {
      return this;
    }, getContent() {
      return this._text;
    } }), "createHtmlOutput") },
    ContentService: { MimeType: { JSON: "application/json", TEXT: "text/plain", ICAL: "text/calendar" }, createTextOutput: /* @__PURE__ */ __name((s) => {
      const o = { _text: String(s), _mime: "text/plain", setMimeType: /* @__PURE__ */ __name((m) => {
        o._mime = m;
        return o;
      }, "setMimeType"), getContent: /* @__PURE__ */ __name(() => o._text, "getContent") };
      return o;
    }, "createTextOutput") },
    UrlFetchApp: fetchShim,
    Utilities: {
      formatDate,
      parseDate,
      sleep: /* @__PURE__ */ __name(() => {
      }, "sleep"),
      getUuid: /* @__PURE__ */ __name(() => crypto.randomUUID(), "getUuid"),
      base64Encode: /* @__PURE__ */ __name((b) => b64enc(typeof b === "string" ? utf8(b) : b), "base64Encode"),
      base64Decode: b64dec,
      base64EncodeWebSafe: /* @__PURE__ */ __name((b) => b64enc(typeof b === "string" ? utf8(b) : b).replace(/\+/g, "-").replace(/\//g, "_"), "base64EncodeWebSafe"),
      computeHmacSha256Signature: /* @__PURE__ */ __name((msg, key) => signed(hmac(key, msg)), "computeHmacSha256Signature"),
      computeDigest: /* @__PURE__ */ __name((alg, s) => signed(sha256(typeof s === "string" ? utf8(s) : s)), "computeDigest"),
      DigestAlgorithm: { SHA_256: "sha256", MD5: "sha256" },
      newBlob: makeBlob,
      unzip: /* @__PURE__ */ __name(() => NEEDS_GOOGLE("unzip"), "unzip"),
      Charset: { UTF_8: "UTF-8" }
    },
    ScriptApp: {
      getProjectTriggers: /* @__PURE__ */ __name(() => [], "getProjectTriggers"),
      deleteTrigger: /* @__PURE__ */ __name(() => {
      }, "deleteTrigger"),
      newTrigger: /* @__PURE__ */ __name((fn) => {
        const t = { timeBased: /* @__PURE__ */ __name(() => t, "timeBased"), after: /* @__PURE__ */ __name((ms) => {
          triggers.push({ fn, at: Date.now() + ms });
          return t;
        }, "after"), everyMinutes: /* @__PURE__ */ __name(() => t, "everyMinutes"), everyHours: /* @__PURE__ */ __name(() => t, "everyHours"), everyDays: /* @__PURE__ */ __name(() => t, "everyDays"), atHour: /* @__PURE__ */ __name(() => t, "atHour"), create: /* @__PURE__ */ __name(() => t, "create") };
        return t;
      }, "newTrigger")
    },
    LanguageApp: { translate: /* @__PURE__ */ __name((s) => s, "translate") },
    DriveApp: new Proxy({}, { get: /* @__PURE__ */ __name((_, k) => k === "Access" || k === "Permission" ? {} : () => NEEDS_GOOGLE("DriveApp." + String(k)), "get") }),
    DocumentApp: new Proxy({}, { get: /* @__PURE__ */ __name((_, k) => k === "HorizontalAlignment" || k === "ParagraphHeading" ? {} : () => NEEDS_GOOGLE("DocumentApp." + String(k)), "get") }),
    Logger: { log: /* @__PURE__ */ __name((x) => console.log(x), "log") },
    Session: { getScriptTimeZone: /* @__PURE__ */ __name(() => "Europe/Kiev", "getScriptTimeZone") }
  };
}
__name(makeGlobals, "makeGlobals");

// src/church.js
function make(__G) {
  const { SpreadsheetApp, PropertiesService, CacheService, LockService, ContentService, HtmlService, UrlFetchApp, Utilities, ScriptApp, Logger } = __G;
  var TZ = "Europe/Kiev";
  var ROLES = ["member", "prayer", "leader", "minister", "admin"];
  var KINDS = ["sunday", "heaven", "prayer", "daily", "leaders", "teens", "evenings"];
  var SHEETS = {
    Users: ["id", "name", "phone", "username", "role", "status", "lang", "created", "seen", "personal", "src"],
    Events: ["id", "type", "dow", "dates", "time", "kind", "title_uk", "title_ru", "who_uk", "who_ru", "where_uk", "where_ru", "desc_uk", "desc_ru", "link", "active", "order"],
    Going: ["key", "userId", "at", "present", "reminded"],
    Needs: ["id", "userId", "text", "vis", "status", "created", "prayers"],
    Tests: ["id", "userId", "text", "sign", "status", "created", "needId"],
    Ads: ["id", "userId", "type", "text", "area", "status", "created"],
    Requests: ["id", "userId", "kind", "topic", "contact", "status", "created"],
    Rooms: ["key", "status", "card", "link", "stage", "pin", "leaderId", "opened", "closed", "reacts", "summary", "hands"],
    RoomFeed: ["id", "key", "userId", "type", "text", "at", "extra"],
    CardVerses: ["id", "card", "ref", "text_uk", "text_ru", "userId", "who", "created"],
    Sermons: ["id", "date", "time", "title_uk", "title_ru", "speaker", "verse", "ask", "text", "status", "created", "video", "vfrom", "vto"],
    Cheers: ["key", "fromId", "toId", "kind", "at"],
    Bingo: ["key", "week", "userId", "marks", "at"],
    Settings: ["key", "value"],
    Log: ["at", "where", "message"]
  };
  var SETTINGS_DEFAULT = {
    playlist: "",
    address_uk: "\u041A\u0438\u0457\u0432, \u043F\u0440. \u0421\u0442\u0435\u043F\u0430\u043D\u0430 \u0411\u0430\u043D\u0434\u0435\u0440\u0438, 23, \u043C\u0435\u0442\u0440\u043E \xAB\u041F\u043E\u0447\u0430\u0439\u043D\u0430\xBB",
    address_ru: "\u041A\u0438\u0435\u0432, \u043F\u0440. \u0421\u0442\u0435\u043F\u0430\u043D\u0430 \u0411\u0430\u043D\u0434\u0435\u0440\u044B, 23, \u043C\u0435\u0442\u0440\u043E \xAB\u041F\u043E\u0447\u0430\u0439\u043D\u0430\xBB",
    map: "\u043F\u0440\u043E\u0441\u043F\u0435\u043A\u0442 \u0421\u0442\u0435\u043F\u0430\u043D\u0430 \u0411\u0430\u043D\u0434\u0435\u0440\u0438 23 \u041A\u0438\u0457\u0432",
    ytChannel: "UCmK9YFNcVwyrPgj060EM3-g",
    // ID каналу YouTube (UC…): за ним застосунок показує поточну трансляцію
    monoJar: "",
    // посилання на банку: https://send.monobank.ua/jar/…
    mono: "4441 1110 4143 8320",
    iban: "UA783052990000026005030102192",
    recipient: "\u0420\u041E \u0420\u0413 \u0425\u041C\u0426 \u041C\u0406\u0421\u0422\u041E \u0421\u0412\u0406\u0422\u041B\u0410",
    edrpou: "19261358",
    purpose: "\u0434\u043E\u0431\u0440\u043E\u0432\u0456\u043B\u044C\u043D\u0456 \u043F\u043E\u0436\u0435\u0440\u0442\u0432\u0443\u0432\u0430\u043D\u043D\u044F",
    paypal: "centreofdm@gmail.com",
    verseTime: "07:30",
    remind: "60",
    cardStart: "2026-11-09",
    youth_uk: "\u0422\u0443\u0442 \u0431\u0443\u0434\u0443\u0442\u044C \u0441\u0432\u043E\u0457 \u043F\u043E\u0434\u0456\u0457, \u0441\u0442\u0440\u0456\u0447\u043A\u0430 \u0442\u0430 \u043F\u043E\u0441\u0438\u043B\u0430\u043D\u043D\u044F \u043D\u0430 \u0447\u0430\u0442 \u043C\u043E\u043B\u043E\u0434\u0456.",
    youth_ru: "\u0417\u0434\u0435\u0441\u044C \u0431\u0443\u0434\u0443\u0442 \u0441\u0432\u043E\u0438 \u0441\u043E\u0431\u044B\u0442\u0438\u044F, \u043B\u0435\u043D\u0442\u0430 \u0438 \u0441\u0441\u044B\u043B\u043A\u0430 \u043D\u0430 \u0447\u0430\u0442 \u043C\u043E\u043B\u043E\u0434\u0451\u0436\u0438.",
    tg: "https://t.me/mistosvitlachurchkyiv",
    ig: "https://www.instagram.com/mistosvitlachurch/",
    yt: "https://www.youtube.com/user/infogorodsveta",
    fb: "https://www.facebook.com/mistosvitlachurch/",
    teams: "\u041F\u0440\u043E\u0441\u043B\u0430\u0432\u043B\u0435\u043D\u043D\u044F | \u041F\u0440\u043E\u0441\u043B\u0430\u0432\u043B\u0435\u043D\u0438\u0435\n\u0417\u0432\u0443\u043A | \u0417\u0432\u0443\u043A\n\u0412\u0456\u0434\u0435\u043E | \u0412\u0438\u0434\u0435\u043E\n\u0417\u0443\u0441\u0442\u0440\u0456\u0447 \u0433\u043E\u0441\u0442\u0435\u0439 | \u0412\u0441\u0442\u0440\u0435\u0447\u0430 \u0433\u043E\u0441\u0442\u0435\u0439\n\u0414\u0438\u0442\u044F\u0447\u0435 \u0441\u043B\u0443\u0436\u0456\u043D\u043D\u044F | \u0414\u0435\u0442\u0441\u043A\u043E\u0435 \u0441\u043B\u0443\u0436\u0435\u043D\u0438\u0435\n\u041C\u043E\u043B\u043E\u0434\u0456\u0436\u043A\u0430 | \u041C\u043E\u043B\u043E\u0434\u0451\u0436\u043A\u0430\n\u041C\u043E\u043B\u0438\u0442\u043E\u0432\u043D\u0430 \u043A\u043E\u043C\u0430\u043D\u0434\u0430 | \u041C\u043E\u043B\u0438\u0442\u0432\u0435\u043D\u043D\u0430\u044F \u043A\u043E\u043C\u0430\u043D\u0434\u0430"
  };
  var EVENTS_DEFAULT = [
    { id: "tg", type: "weekly", dow: [0, 1, 2, 3, 4, 5, 6], dates: [], time: "08:00", kind: "daily", title_uk: "\u0420\u0430\u043D\u043A\u043E\u0432\u0430 \u043C\u043E\u043B\u0438\u0442\u0432\u0430", title_ru: "\u0423\u0442\u0440\u0435\u043D\u043D\u044F\u044F \u043C\u043E\u043B\u0438\u0442\u0432\u0430", where_uk: "Telegram", where_ru: "Telegram", link: "https://t.me/mistosvitlachurchkyiv" },
    { id: "mon", type: "weekly", dow: [1], dates: [], time: "18:30", kind: "prayer", title_uk: "\u041C\u043E\u043B\u0438\u0442\u0432\u0430 \u0432 \u0446\u0435\u0440\u043A\u0432\u0456", title_ru: "\u041C\u043E\u043B\u0438\u0442\u0432\u0430 \u0432 \u0446\u0435\u0440\u043A\u0432\u0438", where_uk: "\u0443 \u0446\u0435\u0440\u043A\u0432\u0456", where_ru: "\u0432 \u0446\u0435\u0440\u043A\u0432\u0438" },
    { id: "wed", type: "weekly", dow: [3], dates: [], time: "18:00", kind: "heaven", title_uk: "HeavenOS", title_ru: "HeavenOS", who_uk: "\u043F\u0430\u0441\u0442\u043E\u0440 \u0412\u043E\u043B\u043E\u0434\u0438\u043C\u0438\u0440", who_ru: "\u043F\u0430\u0441\u0442\u043E\u0440 \u0412\u043B\u0430\u0434\u0438\u043C\u0438\u0440" },
    { id: "thu", type: "weekly", dow: [4], dates: [], time: "18:00", kind: "heaven", title_uk: "HeavenOS", title_ru: "HeavenOS", who_uk: "\u041A\u043E\u043D\u0441\u0442\u0430\u043D\u0442\u0438\u043D \u041C\u0435\u043B\u044C\u043D\u0438\u043A", who_ru: "\u041A\u043E\u043D\u0441\u0442\u0430\u043D\u0442\u0438\u043D \u041C\u0435\u043B\u044C\u043D\u0438\u043A" },
    { id: "sun", type: "weekly", dow: [0], dates: [], time: "11:00", kind: "sunday", title_uk: "\u041D\u0435\u0434\u0456\u043B\u044C\u043D\u0435 \u0441\u043B\u0443\u0436\u0456\u043D\u043D\u044F", title_ru: "\u0412\u043E\u0441\u043A\u0440\u0435\u0441\u043D\u043E\u0435 \u0441\u043B\u0443\u0436\u0435\u043D\u0438\u0435", where_uk: "\u043F\u0440. \u0421\u0442\u0435\u043F\u0430\u043D\u0430 \u0411\u0430\u043D\u0434\u0435\u0440\u0438, 23", where_ru: "\u043F\u0440. \u0421\u0442\u0435\u043F\u0430\u043D\u0430 \u0411\u0430\u043D\u0434\u0435\u0440\u044B, 23" },
    { id: "leaders", type: "dates", dow: [], dates: ["2026-11-11"], time: "18:00", kind: "leaders", title_uk: "\u041B\u0456\u0434\u0435\u0440\u0438 \u0440\u0430\u0437\u043E\u043C", title_ru: "\u041B\u0438\u0434\u0435\u0440\u044B \u0432\u043C\u0435\u0441\u0442\u0435", desc_uk: "\u0417\u0443\u0441\u0442\u0440\u0456\u0447 \u043F\u0430\u0441\u0442\u043E\u0440\u0456\u0432 \u0456 \u043B\u0456\u0434\u0435\u0440\u0456\u0432 \u0434\u043B\u044F \u043D\u0430\u0442\u0445\u043D\u0435\u043D\u043D\u044F, \u043D\u0430\u0432\u0447\u0430\u043D\u043D\u044F \u0442\u0430 \u0441\u043F\u043E\u0440\u044F\u0434\u0436\u0435\u043D\u043D\u044F \u0434\u043B\u044F \u0441\u043B\u0443\u0436\u0456\u043D\u043D\u044F.", desc_ru: "\u0412\u0441\u0442\u0440\u0435\u0447\u0430 \u043F\u0430\u0441\u0442\u043E\u0440\u043E\u0432 \u0438 \u043B\u0438\u0434\u0435\u0440\u043E\u0432 \u0434\u043B\u044F \u0432\u0434\u043E\u0445\u043D\u043E\u0432\u0435\u043D\u0438\u044F, \u043E\u0431\u0443\u0447\u0435\u043D\u0438\u044F \u0438 \u0441\u043D\u0430\u0440\u044F\u0436\u0435\u043D\u0438\u044F \u0434\u043B\u044F \u0441\u043B\u0443\u0436\u0435\u043D\u0438\u044F." },
    { id: "teens", type: "dates", dow: [], dates: ["2026-11-15"], time: "11:00", kind: "teens", title_uk: "\u041F\u0456\u0434\u043B\u0456\u0442\u043A\u0438 \u0432\u0435\u0434\u0443\u0442\u044C \u043F\u0440\u043E\u0441\u043B\u0430\u0432\u043B\u0435\u043D\u043D\u044F", title_ru: "\u041F\u043E\u0434\u0440\u043E\u0441\u0442\u043A\u0438 \u0432\u0435\u0434\u0443\u0442 \u043F\u0440\u043E\u0441\u043B\u0430\u0432\u043B\u0435\u043D\u0438\u0435", desc_uk: "\u041D\u0430 \u043D\u0435\u0434\u0456\u043B\u044C\u043D\u043E\u043C\u0443 \u0441\u043B\u0443\u0436\u0456\u043D\u043D\u0456.", desc_ru: "\u041D\u0430 \u0432\u043E\u0441\u043A\u0440\u0435\u0441\u043D\u043E\u043C \u0441\u043B\u0443\u0436\u0435\u043D\u0438\u0438." },
    { id: "evenings", type: "dates", dow: [], dates: ["2026-11-24", "2026-11-25", "2026-11-26"], time: "18:00", kind: "evenings", title_uk: "\u0412\u0435\u0447\u043E\u0440\u0438 \u0432 \u0411\u043E\u0436\u0456\u0439 \u043F\u0440\u0438\u0441\u0443\u0442\u043D\u043E\u0441\u0442\u0456", title_ru: "\u0412\u0435\u0447\u0435\u0440\u0430 \u0432 \u0411\u043E\u0436\u044C\u0435\u043C \u043F\u0440\u0438\u0441\u0443\u0442\u0441\u0442\u0432\u0438\u0438", desc_uk: "\u0422\u0440\u0438 \u0432\u0435\u0447\u043E\u0440\u0438 \u043F\u043E\u0441\u043F\u0456\u043B\u044C. 26.11 \u0437 \u043F\u0440\u043E\u0441\u043B\u0430\u0432\u043B\u0435\u043D\u043D\u044F\u043C.", desc_ru: "\u0422\u0440\u0438 \u0432\u0435\u0447\u0435\u0440\u0430 \u043F\u043E\u0434\u0440\u044F\u0434. 26.11 \u0441 \u043F\u0440\u043E\u0441\u043B\u0430\u0432\u043B\u0435\u043D\u0438\u0435\u043C." }
  ];
  var VERSES_SEED = { 18: [{ "ref": "\u0420\u0438\u043C\u043B\u044F\u043D 8:28", "uk": "\u0417\u043D\u0430\u0454\u043C\u043E, \u0449\u043E \u0442\u0438\u043C, \u044F\u043A\u0456 \u043B\u044E\u0431\u043B\u044F\u0442\u044C \u0411\u043E\u0433\u0430, \u043A\u043E\u0442\u0440\u0456 \u043F\u043E\u043A\u043B\u0438\u043A\u0430\u043D\u0456 \u0437\u0430 \u0419\u043E\u0433\u043E \u043F\u043E\u0441\u0442\u0430\u043D\u043E\u0432\u043E\u044E, \u0432\u0441\u0435 \u0441\u043F\u0440\u0438\u044F\u0454 \u0434\u043E \u0434\u043E\u0431\u0440\u0430.", "who": "\u041A\u043E\u0441\u0442\u044F" }, { "ref": "\u0406\u0441\u0430\u0457 43:18\u201319", "uk": "\u041D\u0435 \u0437\u0433\u0430\u0434\u0443\u0439\u0442\u0435 \u043F\u0440\u043E \u0442\u0435, \u0449\u043E \u0431\u0443\u043B\u043E \u0440\u0430\u043D\u0456\u0448\u0435, \u0456 \u043D\u0435 \u0440\u043E\u0437\u0434\u0443\u043C\u0443\u0439\u0442\u0435 \u043F\u0440\u043E \u0434\u0430\u0432\u043D\u0454. \u041E\u0441\u044C \u042F \u0447\u0438\u043D\u044E \u043D\u043E\u0432\u0435; \u0442\u0435\u043F\u0435\u0440 \u0432\u043E\u043D\u043E \u0437\u2019\u044F\u0432\u043B\u044F\u0454\u0442\u044C\u0441\u044F, \u0445\u0456\u0431\u0430 \u0432\u0438 \u043D\u0435 \u0437\u043D\u0430\u0454\u0442\u0435 \u0446\u044C\u043E\u0433\u043E? \u042F \u043F\u0440\u043E\u043A\u043B\u0430\u0434\u0443 \u0434\u043E\u0440\u043E\u0433\u0443 \u0432 \u043F\u0443\u0441\u0442\u0435\u043B\u0456, \u0440\u0456\u043A\u0438 \u0432 \u0441\u0442\u0435\u043F\u0443.", "who": "\u041A\u043E\u0441\u0442\u044F" }, { "ref": "\u0406\u0432\u0430\u043D\u0430 12:24", "uk": "\u0406\u0441\u0442\u0438\u043D\u043D\u043E, \u0456\u0441\u0442\u0438\u043D\u043D\u043E \u043A\u0430\u0436\u0443 \u0432\u0430\u043C: \u044F\u043A\u0449\u043E \u0437\u0435\u0440\u043D\u043E \u043F\u0448\u0435\u043D\u0438\u0446\u0456, \u0432\u043F\u0430\u0432\u0448\u0438 \u043D\u0430 \u0437\u0435\u043C\u043B\u044E, \u043D\u0435 \u0432\u043C\u0440\u0435, \u0432\u043E\u043D\u043E \u0437\u0430\u043B\u0438\u0448\u0438\u0442\u044C\u0441\u044F \u043E\u0434\u043D\u0435. \u042F\u043A\u0449\u043E \u0436 \u0443\u043C\u0440\u0435, \u2013 \u043F\u0440\u0438\u043D\u0435\u0441\u0435 \u0432\u0435\u043B\u0438\u043A\u0438\u0439 \u0443\u0440\u043E\u0436\u0430\u0439.", "who": "\u041A\u043E\u0441\u0442\u044F" }, { "ref": "\u041F\u0441\u0430\u043B\u043E\u043C 34:19", "uk": "\u0413\u043E\u0441\u043F\u043E\u0434\u044C \u0431\u043B\u0438\u0437\u044C\u043A\u0438\u0439 \u0434\u043E \u0442\u0438\u0445, \u0447\u0438\u0457 \u0441\u0435\u0440\u0446\u044F \u0443 \u0441\u043A\u043E\u0440\u0431\u043E\u0442\u0456, \u0439 \u0441\u043F\u0430\u0441\u0430\u0454 \u0437\u0430\u0441\u043C\u0443\u0447\u0435\u043D\u0438\u0445 \u0434\u0443\u0445\u043E\u043C.", "who": "\u041A\u043E\u0441\u0442\u044F" }, { "ref": "2 \u041A\u043E\u0440\u0438\u043D\u0442\u044F\u043D 4:16\u201318", "uk": "\u0422\u043E\u043C\u0443 \u043C\u0438 \u043D\u0435 \u0432\u0442\u0440\u0430\u0447\u0430\u0454\u043C\u043E \u0432\u0456\u0434\u0432\u0430\u0433\u0438. \u0425\u043E\u0447 \u043D\u0430\u0448\u0430 \u0437\u043E\u0432\u043D\u0456\u0448\u043D\u044F \u043B\u044E\u0434\u0438\u043D\u0430 \u0437\u0456\u0442\u043B\u0456\u0432\u0430\u0454, \u043F\u0440\u043E\u0442\u0435 \u043D\u0430\u0448\u0430 \u0432\u043D\u0443\u0442\u0440\u0456\u0448\u043D\u044F \u043B\u044E\u0434\u0438\u043D\u0430 \u043E\u043D\u043E\u0432\u043B\u044E\u0454\u0442\u044C\u0441\u044F \u0434\u0435\u043D\u044C \u0443 \u0434\u0435\u043D\u044C. \u0410\u0434\u0436\u0435 \u043D\u0430\u0448\u0435 \u0442\u0438\u043C\u0447\u0430\u0441\u043E\u0432\u0435 \u043B\u0435\u0433\u043A\u0435 \u0442\u0435\u0440\u043F\u0456\u043D\u043D\u044F \u0433\u043E\u0442\u0443\u0454 \u043D\u0430\u043C \u043F\u043E\u043D\u0430\u0434 \u043C\u0456\u0440\u0443 \u0432\u0456\u0447\u043D\u0443 \u0441\u043B\u0430\u0432\u0443, \u043E\u0441\u043A\u0456\u043B\u044C\u043A\u0438 \u043C\u0438 \u043D\u0435 \u0434\u0438\u0432\u0438\u043C\u043E\u0441\u044F \u043D\u0430 \u0432\u0438\u0434\u0438\u043C\u0435, \u0430 \u043D\u0430 \u0442\u0435, \u0449\u043E \u043D\u0435\u0432\u0438\u0434\u0438\u043C\u0435, \u0431\u043E \u0432\u0438\u0434\u0438\u043C\u0435 \u2013 \u0442\u0438\u043C\u0447\u0430\u0441\u043E\u0432\u0435, \u0430 \u043D\u0435\u0432\u0438\u0434\u0438\u043C\u0435 \u2013 \u0432\u0456\u0447\u043D\u0435.", "who": "\u041A\u043E\u0441\u0442\u044F" }, { "ref": "\u042F\u043A\u043E\u0432\u0430 1:2\u20134", "uk": "\u0411\u0440\u0430\u0442\u0438 \u043C\u043E\u0457, \u043C\u0430\u0439\u0442\u0435 \u0432\u0435\u043B\u0438\u043A\u0443 \u0440\u0430\u0434\u0456\u0441\u0442\u044C, \u043A\u043E\u043B\u0438 \u043F\u043E\u043F\u0430\u0434\u0430\u0454\u0442\u0435 \u0432 \u0440\u0456\u0437\u043D\u0456 \u0432\u0438\u043F\u0440\u043E\u0431\u0443\u0432\u0430\u043D\u043D\u044F, \u0437\u043D\u0430\u044E\u0447\u0438, \u0449\u043E \u0432\u0438\u043F\u0440\u043E\u0431\u0443\u0432\u0430\u043D\u043D\u044F \u0432\u0430\u0448\u043E\u0457 \u0432\u0456\u0440\u0438 \u0440\u043E\u0437\u0432\u0438\u0432\u0430\u0454 \u0442\u0435\u0440\u043F\u0435\u043B\u0438\u0432\u0456\u0441\u0442\u044C. \u0410 \u0442\u0435\u0440\u043F\u0435\u043B\u0438\u0432\u0456\u0441\u0442\u044C \u043D\u0435\u0445\u0430\u0439 \u043C\u0430\u0454 \u0434\u043E\u0441\u043A\u043E\u043D\u0430\u043B\u0443 \u0434\u0456\u044E, \u0449\u043E\u0431 \u0432\u0438 \u0431\u0443\u043B\u0438 \u0434\u043E\u0441\u043A\u043E\u043D\u0430\u043B\u0456 \u0442\u0430 \u0431\u0435\u0437\u0434\u043E\u0433\u0430\u043D\u043D\u0456 \u0439 \u0449\u043E\u0431 \u043D\u0456\u0447\u043E\u0433\u043E \u0432\u0430\u043C \u043D\u0435 \u0431\u0440\u0430\u043A\u0443\u0432\u0430\u043B\u043E.", "who": "\u041A\u043E\u0441\u0442\u044F" }, { "ref": "\u0420\u0438\u043C\u043B\u044F\u043D 12:2", "uk": "\u0406 \u043D\u0435 \u043F\u0440\u0438\u0441\u0442\u043E\u0441\u043E\u0432\u0443\u0439\u0442\u0435\u0441\u044F \u0434\u043E \u0446\u044C\u043E\u0433\u043E \u0432\u0456\u043A\u0443, \u0430\u043B\u0435 \u0437\u043C\u0456\u043D\u044E\u0439\u0442\u0435\u0441\u044F \u043E\u043D\u043E\u0432\u043B\u0435\u043D\u043D\u044F\u043C [\u0432\u0430\u0448\u043E\u0433\u043E] \u0440\u043E\u0437\u0443\u043C\u0443, \u0449\u043E\u0431 \u0432\u0438 \u043F\u0456\u0437\u043D\u0430\u0432\u0430\u043B\u0438, \u0449\u043E \u0454 \u0411\u043E\u0436\u0430 \u0432\u043E\u043B\u044F: \u0434\u043E\u0431\u0440\u0435, \u043F\u0440\u0438\u0454\u043C\u043D\u0435 \u0456 \u0434\u043E\u0441\u043A\u043E\u043D\u0430\u043B\u0435.", "who": "\u041A\u043E\u0441\u0442\u044F" }] };
  var VERSES = [{ "loc": [0, 5, 14], "ref": { "uk": "\u041C\u0430\u0442\u0432\u0456\u044F 5:14", "ru": "\u041C\u0430\u0442\u0444\u0435\u044F 5:14", "en": "Matthew 5:14" }, "t": { "uk": "\u0412\u0438 \u0441\u0432\u0456\u0442\u043B\u043E \u0434\u043B\u044F \u0441\u0432\u0456\u0442\u0443. \u041D\u0435 \u043C\u043E\u0436\u0435 \u0441\u0445\u043E\u0432\u0430\u0442\u0438\u0441\u044F \u043C\u0456\u0441\u0442\u043E, \u0449\u043E \u0441\u0442\u043E\u0457\u0442\u044C \u043D\u0430 \u0432\u0435\u0440\u0445\u043E\u0432\u0438\u043D\u0456 \u0433\u043E\u0440\u0438.", "ru": "\u0412\u044B \u2014 \u0441\u0432\u0435\u0442 \u043C\u0438\u0440\u0430. \u041D\u0435 \u043C\u043E\u0436\u0435\u0442 \u0443\u043A\u0440\u044B\u0442\u044C\u0441\u044F \u0433\u043E\u0440\u043E\u0434, \u0441\u0442\u043E\u044F\u0449\u0438\u0439 \u043D\u0430 \u0432\u0435\u0440\u0445\u0443 \u0433\u043E\u0440\u044B.", "en": "Ye are the light of the world. A city that is set on an hill cannot be hid." } }, { "loc": [3, 3, 16], "ref": { "uk": "\u0406\u0432\u0430\u043D\u0430 3:16", "ru": "\u0418\u043E\u0430\u043D\u043D\u0430 3:16", "en": "John 3:16" }, "t": { "uk": "\u0422\u0430\u043A \u0431\u043E \u0411\u043E\u0433 \u043F\u043E\u043B\u044E\u0431\u0438\u0432 \u0441\u0432\u0456\u0442, \u0449\u043E \u0434\u0430\u0432 \u0421\u0438\u043D\u0430 \u0421\u0432\u043E\u0433\u043E \u041E\u0434\u043D\u043E\u0440\u043E\u0434\u0436\u0435\u043D\u043E\u0433\u043E, \u0449\u043E\u0431 \u043A\u043E\u0436\u0435\u043D, \u0445\u0442\u043E \u0432\u0456\u0440\u0443\u0454 \u0432 \u041D\u044C\u043E\u0433\u043E, \u043D\u0435 \u0437\u0433\u0438\u043D\u0443\u0432, \u0430\u043B\u0435 \u043C\u0430\u0432 \u0436\u0438\u0442\u0442\u044F \u0432\u0456\u0447\u043D\u0435.", "ru": "\u0418\u0431\u043E \u0442\u0430\u043A \u0432\u043E\u0437\u043B\u044E\u0431\u0438\u043B \u0411\u043E\u0433 \u043C\u0438\u0440, \u0447\u0442\u043E \u043E\u0442\u0434\u0430\u043B \u0421\u044B\u043D\u0430 \u0421\u0432\u043E\u0435\u0433\u043E \u0415\u0434\u0438\u043D\u043E\u0440\u043E\u0434\u043D\u043E\u0433\u043E, \u0434\u0430\u0431\u044B \u0432\u0441\u044F\u043A\u0438\u0439 \u0432\u0435\u0440\u0443\u044E\u0449\u0438\u0439 \u0432 \u041D\u0435\u0433\u043E, \u043D\u0435 \u043F\u043E\u0433\u0438\u0431, \u043D\u043E \u0438\u043C\u0435\u043B \u0436\u0438\u0437\u043D\u044C \u0432\u0435\u0447\u043D\u0443\u044E.", "en": "For God so loved the world, that he gave his only begotten Son, that whosoever believeth in him should not perish, but have everlasting life." } }, { "loc": [8, 4, 16], "ref": { "uk": "1 \u0406\u0432\u0430\u043D\u0430 4:16", "ru": "1 \u0418\u043E\u0430\u043D\u043D\u0430 4:16", "en": "1 John 4:16" }, "t": { "uk": "\u041C\u0438 \u043F\u0456\u0437\u043D\u0430\u043B\u0438 \u0439 \u0443\u0432\u0456\u0440\u0443\u0432\u0430\u043B\u0438 \u0432 \u0442\u0443 \u043B\u044E\u0431\u043E\u0432, \u0449\u043E \u0411\u043E\u0433 \u0457\u0457 \u043C\u0430\u0454 \u0434\u043E \u043D\u0430\u0441. \u0411\u043E\u0433 \u0454 \u043B\u044E\u0431\u043E\u0432, \u0456 \u0445\u0442\u043E \u043F\u0440\u043E\u0431\u0443\u0432\u0430\u0454 \u0432 \u043B\u044E\u0431\u043E\u0432\u0456, \u043F\u0440\u043E\u0431\u0443\u0432\u0430\u0454 \u0442\u043E\u0439 \u0432 \u0411\u043E\u0437\u0456, \u0456 \u0432 \u043D\u0456\u043C \u0411\u043E\u0433 \u043F\u0440\u043E\u0431\u0443\u0432\u0430\u0454!", "ru": "\u0418 \u043C\u044B \u043F\u043E\u0437\u043D\u0430\u043B\u0438 \u043B\u044E\u0431\u043E\u0432\u044C, \u043A\u043E\u0442\u043E\u0440\u0443\u044E \u0438\u043C\u0435\u0435\u0442 \u043A \u043D\u0430\u043C \u0411\u043E\u0433, \u0438 \u0443\u0432\u0435\u0440\u043E\u0432\u0430\u043B\u0438 \u0432 \u043D\u0435\u0435. \u0411\u043E\u0433 \u0435\u0441\u0442\u044C \u043B\u044E\u0431\u043E\u0432\u044C, \u0438 \u043F\u0440\u0435\u0431\u044B\u0432\u0430\u044E\u0449\u0438\u0439 \u0432 \u043B\u044E\u0431\u0432\u0438 \u043F\u0440\u0435\u0431\u044B\u0432\u0430\u0435\u0442 \u0432 \u0411\u043E\u0433\u0435, \u0438 \u0411\u043E\u0433 \u0432 \u043D\u0435\u043C.", "en": "And we have known and believed the love that God hath to us. God is love; and he that dwelleth in love dwelleth in God, and God in him." } }, { "loc": [1, 5, 36], "ref": { "uk": "\u041C\u0430\u0440\u043A\u0430 5:36", "ru": "\u041C\u0430\u0440\u043A\u0430 5:36", "en": "Mark 5:36" }, "t": { "uk": "\u0410 \u0406\u0441\u0443\u0441, \u044F\u043A \u043F\u043E\u0447\u0443\u0432 \u0441\u043B\u043E\u0432\u043E \u0441\u043A\u0430\u0437\u0430\u043D\u0435, \u043F\u0440\u043E\u043C\u043E\u0432\u043B\u044F\u0454 \u0434\u043E \u0441\u0442\u0430\u0440\u0448\u0438\u043D\u0438 \u0441\u0438\u043D\u0430\u0433\u043E\u0433\u0438: \u201E\u041D\u0435 \u043B\u044F\u043A\u0430\u0439\u0441\u044C, \u2014 \u0442\u0456\u043B\u044C\u043A\u0438 \u0432\u0456\u0440\u0443\u0439!", "ru": "\u041D\u043E \u0418\u0438\u0441\u0443\u0441, \u0443\u0441\u043B\u044B\u0448\u0430\u0432 \u0441\u0438\u0438 \u0441\u043B\u043E\u0432\u0430, \u0442\u043E\u0442\u0447\u0430\u0441 \u0433\u043E\u0432\u043E\u0440\u0438\u0442 \u043D\u0430\u0447\u0430\u043B\u044C\u043D\u0438\u043A\u0443 \u0441\u0438\u043D\u0430\u0433\u043E\u0433\u0438: \u043D\u0435 \u0431\u043E\u0439\u0441\u044F, \u0442\u043E\u043B\u044C\u043A\u043E \u0432\u0435\u0440\u0443\u0439.", "en": "As soon as Jesus heard the word that was spoken, he saith unto the ruler of the synagogue, Be not afraid, only believe." } }, { "loc": [17, 4, 13], "ref": { "uk": "\u0424\u0438\u043B\u0438\u043F\u2019\u044F\u043D 4:13", "ru": "\u0424\u0438\u043B\u0438\u043F\u043F\u0438\u0439\u0446\u0430\u043C 4:13", "en": "Philippians 4:13" }, "t": { "uk": "\u042F \u0432\u0441\u0435 \u043C\u043E\u0436\u0443 \u0432 \u0422\u0456\u043C, \u0425\u0442\u043E \u043C\u0435\u043D\u0435 \u043F\u0456\u0434\u043A\u0440\u0456\u043F\u043B\u044F\u0454, \u2014 \u0432 \u0406\u0441\u0443\u0441\u0456 \u0425\u0440\u0438\u0441\u0442\u0456.", "ru": "\u0412\u0441\u0435 \u043C\u043E\u0433\u0443 \u0432 \u0443\u043A\u0440\u0435\u043F\u043B\u044F\u044E\u0449\u0435\u043C \u043C\u0435\u043D\u044F \u0418\u0438\u0441\u0443\u0441\u0435 \u0425\u0440\u0438\u0441\u0442\u0435.", "en": "I can do all things through Christ which strengtheneth me." } }, { "loc": [3, 8, 12], "ref": { "uk": "\u0406\u0432\u0430\u043D\u0430 8:12", "ru": "\u0418\u043E\u0430\u043D\u043D\u0430 8:12", "en": "John 8:12" }, "t": { "uk": "\u0406 \u0437\u043D\u043E\u0432\u0443 \u0406\u0441\u0443\u0441 \u043F\u0440\u043E\u043C\u043E\u0432\u043B\u044F\u0432 \u0434\u043E \u043D\u0438\u0445, \u043A\u0430\u0436\u0443\u0447\u0438: \u201E\u042F \u0421\u0432\u0456\u0442\u043B\u043E \u0434\u043B\u044F \u0441\u0432\u0456\u0442\u0443. \u0425\u0442\u043E \u0439\u0434\u0435 \u0432\u0441\u043B\u0456\u0434 \u0437\u0430 \u041C\u043D\u043E\u044E, \u043D\u0435 \u0431\u0443\u0434\u0435 \u0445\u043E\u0434\u0438\u0442\u0438 \u0443 \u0442\u0435\u043C\u0440\u044F\u0432\u0456 \u0442\u043E\u0439, \u0430\u043B\u0435 \u043C\u0430\u0442\u0438\u043C\u0435 \u0441\u0432\u0456\u0442\u043B\u043E \u0436\u0438\u0442\u0442\u044F\u201C.", "ru": "\u041E\u043F\u044F\u0442\u044C \u0433\u043E\u0432\u043E\u0440\u0438\u043B \u0418\u0438\u0441\u0443\u0441 \u043A \u043D\u0430\u0440\u043E\u0434\u0443 \u0438 \u0441\u043A\u0430\u0437\u0430\u043B \u0438\u043C: \u042F \u0441\u0432\u0435\u0442 \u043C\u0438\u0440\u0443; \u043A\u0442\u043E \u043F\u043E\u0441\u043B\u0435\u0434\u0443\u0435\u0442 \u0437\u0430 \u041C\u043D\u043E\u044E, \u0442\u043E\u0442 \u043D\u0435 \u0431\u0443\u0434\u0435\u0442 \u0445\u043E\u0434\u0438\u0442\u044C \u0432\u043E \u0442\u044C\u043C\u0435, \u043D\u043E \u0431\u0443\u0434\u0435\u0442 \u0438\u043C\u0435\u0442\u044C \u0441\u0432\u0435\u0442 \u0436\u0438\u0437\u043D\u0438.", "en": "Then spake Jesus again unto them, saying, I am the light of the world: he that followeth me shall not walk in darkness, but shall have the light of life." } }, { "loc": [19, 5, 16], "ref": { "uk": "1 \u0421\u043E\u043B\u0443\u043D\u044F\u043D 5:16", "ru": "1 \u0424\u0435\u0441\u0441\u0430\u043B\u043E\u043D\u0438\u043A\u0438\u0439\u0446\u0430\u043C 5:16", "en": "1 Thessalonians 5:16" }, "t": { "uk": "\u0417\u0430\u0432\u0436\u0434\u0438 \u0440\u0430\u0434\u0456\u0439\u0442\u0435!", "ru": "\u0412\u0441\u0435\u0433\u0434\u0430 \u0440\u0430\u0434\u0443\u0439\u0442\u0435\u0441\u044C.", "en": "Rejoice evermore." } }, { "loc": [0, 11, 28], "ref": { "uk": "\u041C\u0430\u0442\u0432\u0456\u044F 11:28", "ru": "\u041C\u0430\u0442\u0444\u0435\u044F 11:28", "en": "Matthew 11:28" }, "t": { "uk": "\u041F\u0440\u0438\u0439\u0434\u0456\u0442\u044C \u0434\u043E \u041C\u0435\u043D\u0435, \u0443\u0441\u0456 \u0441\u0442\u0440\u0443\u0434\u0436\u0435\u043D\u0456 \u0442\u0430 \u043E\u0431\u0442\u044F\u0436\u0435\u043D\u0456, \u2014 \u0456 \u042F \u0432\u0430\u0441 \u0437\u0430\u0441\u043F\u043E\u043A\u043E\u044E!", "ru": "\u041F\u0440\u0438\u0434\u0438\u0442\u0435 \u043A\u043E \u041C\u043D\u0435 \u0432\u0441\u0435 \u0442\u0440\u0443\u0436\u0434\u0430\u044E\u0449\u0438\u0435\u0441\u044F \u0438 \u043E\u0431\u0440\u0435\u043C\u0435\u043D\u0435\u043D\u043D\u044B\u0435, \u0438 \u042F \u0443\u0441\u043F\u043E\u043A\u043E\u044E \u0432\u0430\u0441;", "en": "Come unto me, all ye that labour and are heavy laden, and I will give you rest." } }, { "loc": [12, 8, 28], "ref": { "uk": "\u0420\u0438\u043C\u043B\u044F\u043D 8:28", "ru": "\u0420\u0438\u043C\u043B\u044F\u043D\u0430\u043C 8:28", "en": "Romans 8:28" }, "t": { "uk": "\u0406 \u0437\u043D\u0430\u0454\u043C\u043E, \u0449\u043E \u0442\u0438\u043C, \u0445\u0442\u043E \u043B\u044E\u0431\u0438\u0442\u044C \u0411\u043E\u0433\u0430, \u0445\u0442\u043E \u043F\u043E\u043A\u043B\u0438\u043A\u0430\u043D\u0438\u0439 \u0419\u043E\u0433\u043E \u043F\u043E\u0441\u0442\u0430\u043D\u043E\u0432\u043E\u044E, \u0443\u0441\u0435 \u0434\u043E\u043F\u043E\u043C\u0430\u0433\u0430\u0454 \u043D\u0430 \u0434\u043E\u0431\u0440\u0435.", "ru": "\u041F\u0440\u0438\u0442\u043E\u043C \u0437\u043D\u0430\u0435\u043C, \u0447\u0442\u043E \u043B\u044E\u0431\u044F\u0449\u0438\u043C \u0411\u043E\u0433\u0430, \u043F\u0440\u0438\u0437\u0432\u0430\u043D\u043D\u044B\u043C \u043F\u043E \u0415\u0433\u043E \u0438\u0437\u0432\u043E\u043B\u0435\u043D\u0438\u044E, \u0432\u0441\u0435 \u0441\u043E\u0434\u0435\u0439\u0441\u0442\u0432\u0443\u0435\u0442 \u043A\u043E \u0431\u043B\u0430\u0433\u0443.", "en": "And we know that all things work together for good to them that love God, to them who are the called according to his purpose." } }, { "loc": [17, 4, 6], "ref": { "uk": "\u0424\u0438\u043B\u0438\u043F\u2019\u044F\u043D 4:6", "ru": "\u0424\u0438\u043B\u0438\u043F\u043F\u0438\u0439\u0446\u0430\u043C 4:6", "en": "Philippians 4:6" }, "t": { "uk": "\u041D\u0456 \u043F\u0440\u043E \u0449\u043E \u043D\u0435 \u0442\u0443\u0440\u0431\u0443\u0439\u0442\u0435\u0441\u044C, \u0430 \u0432 \u0443\u0441\u044C\u043E\u043C\u0443 \u043D\u0435\u0445\u0430\u0439 \u0432\u0438\u044F\u0432\u043B\u044F\u044E\u0442\u044C\u0441\u044F \u0411\u043E\u0433\u043E\u0432\u0456 \u0432\u0430\u0448\u0456 \u0431\u0430\u0436\u0430\u043D\u043D\u044F \u043C\u043E\u043B\u0438\u0442\u0432\u043E\u044E \u0439 \u043F\u0440\u043E\u0445\u0430\u043D\u043D\u044F\u043C \u0437 \u043F\u043E\u0434\u044F\u043A\u043E\u044E.", "ru": "\u041D\u0435 \u0437\u0430\u0431\u043E\u0442\u044C\u0442\u0435\u0441\u044C \u043D\u0438 \u043E \u0447\u0435\u043C, \u043D\u043E \u0432\u0441\u0435\u0433\u0434\u0430 \u0432 \u043C\u043E\u043B\u0438\u0442\u0432\u0435 \u0438 \u043F\u0440\u043E\u0448\u0435\u043D\u0438\u0438 \u0441 \u0431\u043B\u0430\u0433\u043E\u0434\u0430\u0440\u0435\u043D\u0438\u0435\u043C \u043E\u0442\u043A\u0440\u044B\u0432\u0430\u0439\u0442\u0435 \u0441\u0432\u043E\u0438 \u0436\u0435\u043B\u0430\u043D\u0438\u044F \u043F\u0440\u0435\u0434 \u0411\u043E\u0433\u043E\u043C,", "en": "Be careful for nothing; but in every thing by prayer and supplication with thanksgiving let your requests be made known unto God." } }, { "loc": [0, 6, 33], "ref": { "uk": "\u041C\u0430\u0442\u0432\u0456\u044F 6:33", "ru": "\u041C\u0430\u0442\u0444\u0435\u044F 6:33", "en": "Matthew 6:33" }, "t": { "uk": "\u0428\u0443\u043A\u0430\u0439\u0442\u0435 \u0436 \u043D\u0430\u0439\u043F\u0435\u0440\u0448 \u0426\u0430\u0440\u0441\u0442\u0432\u0430 \u0411\u043E\u0436\u043E\u0433\u043E \u0439 \u043F\u0440\u0430\u0432\u0435\u0434\u043D\u043E\u0441\u0442\u0438 \u0419\u043E\u0433\u043E, \u2014 \u0430 \u0432\u0441\u0435 \u0446\u0435 \u0432\u0430\u043C \u0434\u043E\u0434\u0430\u0441\u0442\u044C\u0441\u044F.", "ru": "\u0418\u0449\u0438\u0442\u0435 \u0436\u0435 \u043F\u0440\u0435\u0436\u0434\u0435 \u0426\u0430\u0440\u0441\u0442\u0432\u0430 \u0411\u043E\u0436\u0438\u044F \u0438 \u043F\u0440\u0430\u0432\u0434\u044B \u0415\u0433\u043E, \u0438 \u044D\u0442\u043E \u0432\u0441\u0435 \u043F\u0440\u0438\u043B\u043E\u0436\u0438\u0442\u0441\u044F \u0432\u0430\u043C.", "en": "But seek ye first the kingdom of God, and his righteousness; and all these things shall be added unto you." } }, { "loc": [3, 14, 27], "ref": { "uk": "\u0406\u0432\u0430\u043D\u0430 14:27", "ru": "\u0418\u043E\u0430\u043D\u043D\u0430 14:27", "en": "John 14:27" }, "t": { "uk": "\u0417\u043E\u0441\u0442\u0430\u0432\u043B\u044F\u044E \u0432\u0430\u043C \u043C\u0438\u0440, \u043C\u0438\u0440 \u0421\u0432\u0456\u0439 \u0432\u0430\u043C \u0434\u0430\u044E! \u042F \u0434\u0430\u044E \u0432\u0430\u043C \u043D\u0435 \u0442\u0430\u043A, \u044F\u043A \u0434\u0430\u0454 \u0441\u0432\u0456\u0442. \u0421\u0435\u0440\u0446\u0435 \u0432\u0430\u0448\u0435 \u043D\u0435\u0445\u0430\u0439 \u043D\u0435 \u0442\u0440\u0438\u0432\u043E\u0436\u0438\u0442\u044C\u0441\u044F, \u0430\u043D\u0456 \u043D\u0435 \u043B\u044F\u043A\u0430\u0454\u0442\u044C\u0441\u044F!", "ru": "\u041C\u0438\u0440 \u043E\u0441\u0442\u0430\u0432\u043B\u044F\u044E \u0432\u0430\u043C, \u043C\u0438\u0440 \u041C\u043E\u0439 \u0434\u0430\u044E \u0432\u0430\u043C; \u043D\u0435 \u0442\u0430\u043A, \u043A\u0430\u043A \u043C\u0438\u0440 \u0434\u0430\u0435\u0442, \u042F \u0434\u0430\u044E \u0432\u0430\u043C. \u0414\u0430 \u043D\u0435 \u0441\u043C\u0443\u0449\u0430\u0435\u0442\u0441\u044F \u0441\u0435\u0440\u0434\u0446\u0435 \u0432\u0430\u0448\u0435 \u0438 \u0434\u0430 \u043D\u0435 \u0443\u0441\u0442\u0440\u0430\u0448\u0430\u0435\u0442\u0441\u044F.", "en": "Peace I leave with you, my peace I give unto you: not as the world giveth, give I unto you. Let not your heart be troubled, neither let it be afraid." } }, { "loc": [12, 12, 2], "ref": { "uk": "\u0420\u0438\u043C\u043B\u044F\u043D 12:2", "ru": "\u0420\u0438\u043C\u043B\u044F\u043D\u0430\u043C 12:2", "en": "Romans 12:2" }, "t": { "uk": "\u0456 \u043D\u0435 \u0441\u0442\u043E\u0441\u0443\u0439\u0442\u0435\u0441\u044C \u0434\u043E \u0432\u0456\u043A\u0443 \u0446\u044C\u043E\u0433\u043E, \u0430\u043B\u0435 \u043F\u0435\u0440\u0435\u043C\u0456\u043D\u0456\u0442\u044C\u0441\u044F \u0432\u0456\u0434\u043D\u043E\u0432\u043E\u044E \u0432\u0430\u0448\u043E\u0433\u043E \u0440\u043E\u0437\u0443\u043C\u0443, \u0449\u043E\u0431 \u043F\u0456\u0437\u043D\u0430\u0442\u0438 \u0432\u0430\u043C, \u0449\u043E \u0442\u043E \u0454 \u0432\u043E\u043B\u044F \u0411\u043E\u0436\u0430, \u2014 \u0434\u043E\u0431\u0440\u043E, \u043F\u0440\u0438\u0454\u043C\u043D\u0456\u0441\u0442\u044C \u0442\u0430 \u0434\u043E\u0441\u043A\u043E\u043D\u0430\u043B\u0456\u0441\u0442\u044C.", "ru": "\u0438 \u043D\u0435 \u0441\u043E\u043E\u0431\u0440\u0430\u0437\u0443\u0439\u0442\u0435\u0441\u044C \u0441 \u0432\u0435\u043A\u043E\u043C \u0441\u0438\u043C, \u043D\u043E \u043F\u0440\u0435\u043E\u0431\u0440\u0430\u0437\u0443\u0439\u0442\u0435\u0441\u044C \u043E\u0431\u043D\u043E\u0432\u043B\u0435\u043D\u0438\u0435\u043C \u0443\u043C\u0430 \u0432\u0430\u0448\u0435\u0433\u043E, \u0447\u0442\u043E\u0431\u044B \u0432\u0430\u043C \u043F\u043E\u0437\u043D\u0430\u0432\u0430\u0442\u044C, \u0447\u0442\u043E \u0435\u0441\u0442\u044C \u0432\u043E\u043B\u044F \u0411\u043E\u0436\u0438\u044F, \u0431\u043B\u0430\u0433\u0430\u044F, \u0443\u0433\u043E\u0434\u043D\u0430\u044F \u0438 \u0441\u043E\u0432\u0435\u0440\u0448\u0435\u043D\u043D\u0430\u044F.", "en": "And be not conformed to this world: but be ye transformed by the renewing of your mind, that ye may prove what is that good, and acceptable, and perfect, will of God." } }, { "loc": [15, 5, 22], "ref": { "uk": "\u0413\u0430\u043B\u0430\u0442\u0456\u0432 5:22", "ru": "\u0413\u0430\u043B\u0430\u0442\u0430\u043C 5:22", "en": "Galatians 5:22" }, "t": { "uk": "\u0410 \u043F\u043B\u0456\u0434 \u0414\u0443\u0445\u0430: \u043B\u044E\u0431\u043E\u0432, \u0440\u0430\u0434\u0456\u0441\u0442\u044C, \u043C\u0438\u0440, \u0434\u043E\u0432\u0433\u043E\u0442\u0435\u0440\u043F\u0456\u043D\u043D\u044F, \u043B\u0430\u0433\u0456\u0434\u043D\u0456\u0441\u0442\u044C, \u0434\u043E\u0431\u0440\u0456\u0441\u0442\u044C, \u0432\u0456\u0440\u043D\u0456\u0441\u0442\u044C,", "ru": "\u041F\u043B\u043E\u0434 \u0436\u0435 \u0434\u0443\u0445\u0430: \u043B\u044E\u0431\u043E\u0432\u044C, \u0440\u0430\u0434\u043E\u0441\u0442\u044C, \u043C\u0438\u0440, \u0434\u043E\u043B\u0433\u043E\u0442\u0435\u0440\u043F\u0435\u043D\u0438\u0435, \u0431\u043B\u0430\u0433\u043E\u0441\u0442\u044C, \u043C\u0438\u043B\u043E\u0441\u0435\u0440\u0434\u0438\u0435, \u0432\u0435\u0440\u0430,", "en": "But the fruit of the Spirit is love, joy, peace, longsuffering, gentleness, goodness, faith," } }, { "loc": [16, 2, 8], "ref": { "uk": "\u0415\u0444\u0435\u0441\u044F\u043D 2:8", "ru": "\u0415\u0444\u0435\u0441\u044F\u043D\u0430\u043C 2:8", "en": "Ephesians 2:8" }, "t": { "uk": "\u0411\u043E \u0441\u043F\u0430\u0441\u0435\u043D\u0456 \u0432\u0438 \u0431\u043B\u0430\u0433\u043E\u0434\u0430\u0442\u0442\u044E \u0447\u0435\u0440\u0435\u0437 \u0432\u0456\u0440\u0443, \u0430 \u0446\u0435 \u043D\u0435 \u0432\u0456\u0434 \u0432\u0430\u0441, \u0442\u043E \u0434\u0430\u0440 \u0411\u043E\u0436\u0438\u0439,", "ru": "\u0418\u0431\u043E \u0431\u043B\u0430\u0433\u043E\u0434\u0430\u0442\u044C\u044E \u0432\u044B \u0441\u043F\u0430\u0441\u0435\u043D\u044B \u0447\u0435\u0440\u0435\u0437 \u0432\u0435\u0440\u0443, \u0438 \u0441\u0438\u0435 \u043D\u0435 \u043E\u0442 \u0432\u0430\u0441, \u0411\u043E\u0436\u0438\u0439 \u0434\u0430\u0440:", "en": "For by grace are ye saved through faith; and that not of yourselves: it is the gift of God:" } }, { "loc": [14, 5, 17], "ref": { "uk": "2 \u041A\u043E\u0440\u0438\u043D\u0442\u044F\u043D 5:17", "ru": "2 \u041A\u043E\u0440\u0438\u043D\u0444\u044F\u043D\u0430\u043C 5:17", "en": "2 Corinthians 5:17" }, "t": { "uk": "\u0422\u043E\u043C\u0443 \u0442\u043E, \u043A\u043E\u043B\u0438 \u0445\u0442\u043E \u0432 \u0425\u0440\u0438\u0441\u0442\u0456, \u0442\u043E\u0439 \u0441\u0442\u0432\u043E\u0440\u0456\u043D\u043D\u044F \u043D\u043E\u0432\u0435, - \u0441\u0442\u0430\u0440\u043E\u0434\u0430\u0432\u043D\u0454 \u043C\u0438\u043D\u0443\u043B\u043E, \u043E\u0442\u043E \u0441\u0442\u0430\u043B\u043E\u0441\u044C \u043D\u043E\u0432\u0435!", "ru": "\u0418\u0442\u0430\u043A, \u043A\u0442\u043E \u0432\u043E \u0425\u0440\u0438\u0441\u0442\u0435, \u0442\u043E\u0442 \u043D\u043E\u0432\u0430\u044F \u0442\u0432\u0430\u0440\u044C; \u0434\u0440\u0435\u0432\u043D\u0435\u0435 \u043F\u0440\u043E\u0448\u043B\u043E, \u0442\u0435\u043F\u0435\u0440\u044C \u0432\u0441\u0435 \u043D\u043E\u0432\u043E\u0435.", "en": "Therefore if any man be in Christ, he is a new creature: old things are passed away; behold, all things are become new." } }, { "loc": [25, 11, 1], "ref": { "uk": "\u0404\u0432\u0440\u0435\u0457\u0432 11:1", "ru": "\u0415\u0432\u0440\u0435\u044F\u043C 11:1", "en": "Hebrews 11:1" }, "t": { "uk": "\u0410 \u0432\u0456\u0440\u0430 \u2014 \u0442\u043E \u043F\u0456\u0434\u0441\u0442\u0430\u0432\u0430 \u0441\u043F\u043E\u0434\u0456\u0432\u0430\u043D\u043E\u0433\u043E, \u0434\u043E\u043A\u0430\u0437 \u043D\u0435\u0431\u0430\u0447\u0435\u043D\u043E\u0433\u043E.", "ru": "\u0412\u0435\u0440\u0430 \u0436\u0435 \u0435\u0441\u0442\u044C \u043E\u0441\u0443\u0449\u0435\u0441\u0442\u0432\u043B\u0435\u043D\u0438\u0435 \u043E\u0436\u0438\u0434\u0430\u0435\u043C\u043E\u0433\u043E \u0438 \u0443\u0432\u0435\u0440\u0435\u043D\u043D\u043E\u0441\u0442\u044C \u0432 \u043D\u0435\u0432\u0438\u0434\u0438\u043C\u043E\u043C.", "en": "Now faith is the substance of things hoped for, the evidence of things not seen." } }, { "loc": [5, 1, 5], "ref": { "uk": "\u042F\u043A\u043E\u0432\u0430 1:5", "ru": "\u0418\u0430\u043A\u043E\u0432\u0430 1:5", "en": "James 1:5" }, "t": { "uk": "\u0410 \u044F\u043A\u0449\u043E \u043A\u043E\u043C\u0443 \u0437 \u0432\u0430\u0441 \u043D\u0435 \u0441\u0442\u0430\u0447\u0430\u0454 \u043C\u0443\u0434\u0440\u043E\u0441\u0442\u0438, \u043D\u0435\u0445\u0430\u0439 \u043F\u0440\u043E\u0441\u0438\u0442\u044C \u0432\u0456\u0434 \u0411\u043E\u0433\u0430, \u0449\u043E \u0432\u0441\u0456\u043C \u0434\u0430\u0454 \u043F\u0440\u043E\u0441\u0442\u043E, \u0442\u0430 \u043D\u0435 \u0434\u043E\u043A\u043E\u0440\u044F\u0454, \u2014 \u0456 \u0431\u0443\u0434\u0435 \u0432\u043E\u043D\u0430 \u0439\u043E\u043C\u0443 \u0434\u0430\u043D\u0430.", "ru": "\u0415\u0441\u043B\u0438 \u0436\u0435 \u0443 \u043A\u043E\u0433\u043E \u0438\u0437 \u0432\u0430\u0441 \u043D\u0435\u0434\u043E\u0441\u0442\u0430\u0435\u0442 \u043C\u0443\u0434\u0440\u043E\u0441\u0442\u0438, \u0434\u0430 \u043F\u0440\u043E\u0441\u0438\u0442 \u0443 \u0411\u043E\u0433\u0430, \u0434\u0430\u044E\u0449\u0435\u0433\u043E \u0432\u0441\u0435\u043C \u043F\u0440\u043E\u0441\u0442\u043E \u0438 \u0431\u0435\u0437 \u0443\u043F\u0440\u0435\u043A\u043E\u0432, \u2014 \u0438 \u0434\u0430\u0441\u0442\u0441\u044F \u0435\u043C\u0443.", "en": "If any of you lack wisdom, let him ask of God, that giveth to all men liberally, and upbraideth not; and it shall be given him." } }, { "loc": [6, 5, 7], "ref": { "uk": "1 \u041F\u0435\u0442\u0440\u0430 5:7", "ru": "1 \u041F\u0435\u0442\u0440\u0430 5:7", "en": "1 Peter 5:7" }, "t": { "uk": "\u041F\u043E\u043A\u043B\u0430\u0434\u0456\u0442\u044C \u043D\u0430 \u041D\u044C\u043E\u0433\u043E \u0432\u0441\u044E \u0432\u0430\u0448\u0443 \u0436\u0443\u0440\u0431\u0443, \u0431\u043E \u0412\u0456\u043D \u043E\u043F\u0456\u043A\u0443\u0454\u0442\u044C\u0441\u044F \u0432\u0430\u043C\u0438!", "ru": "\u0412\u0441\u0435 \u0437\u0430\u0431\u043E\u0442\u044B \u0432\u0430\u0448\u0438 \u0432\u043E\u0437\u043B\u043E\u0436\u0438\u0442\u0435 \u043D\u0430 \u041D\u0435\u0433\u043E, \u0438\u0431\u043E \u041E\u043D \u043F\u0435\u0447\u0435\u0442\u0441\u044F \u043E \u0432\u0430\u0441.", "en": "Casting all your care upon him; for he careth for you." } }, { "loc": [0, 7, 7], "ref": { "uk": "\u041C\u0430\u0442\u0432\u0456\u044F 7:7", "ru": "\u041C\u0430\u0442\u0444\u0435\u044F 7:7", "en": "Matthew 7:7" }, "t": { "uk": "\u041F\u0440\u043E\u0441\u0456\u0442\u044C \u2014 \u0456 \u0431\u0443\u0434\u0435 \u0432\u0430\u043C \u0434\u0430\u043D\u043E, \u0448\u0443\u043A\u0430\u0439\u0442\u0435 \u2014 \u0456 \u0437\u043D\u0430\u0439\u0434\u0435\u0442\u0435, \u0441\u0442\u0443\u043A\u0430\u0439\u0442\u0435 \u2014 \u0456 \u0432\u0456\u0434\u0447\u0438\u043D\u044F\u0442\u044C \u0432\u0430\u043C;", "ru": "\u041F\u0440\u043E\u0441\u0438\u0442\u0435, \u0438 \u0434\u0430\u043D\u043E \u0431\u0443\u0434\u0435\u0442 \u0432\u0430\u043C; \u0438\u0449\u0438\u0442\u0435, \u0438 \u043D\u0430\u0439\u0434\u0435\u0442\u0435; \u0441\u0442\u0443\u0447\u0438\u0442\u0435, \u0438 \u043E\u0442\u0432\u043E\u0440\u044F\u0442 \u0432\u0430\u043C;", "en": "Ask, and it shall be given you; seek, and ye shall find; knock, and it shall be opened unto you:" } }, { "loc": [3, 15, 5], "ref": { "uk": "\u0406\u0432\u0430\u043D\u0430 15:5", "ru": "\u0418\u043E\u0430\u043D\u043D\u0430 15:5", "en": "John 15:5" }, "t": { "uk": "\u042F \u2014 \u0412\u0438\u043D\u043E\u0433\u0440\u0430\u0434\u0438\u043D\u0430, \u0432\u0438 \u2014 \u0433\u0430\u043B\u0443\u0437\u0437\u044F! \u0425\u0442\u043E \u0432 \u041C\u0435\u043D\u0456 \u043F\u0435\u0440\u0435\u0431\u0443\u0432\u0430\u0454, \u0430 \u042F \u0432 \u043D\u044C\u043E\u043C\u0443, \u0442\u043E\u0439 \u0440\u044F\u0441\u043D\u043E \u0437\u0430\u0440\u043E\u0434\u0436\u0443\u0454, \u0431\u043E \u0431\u0435\u0437 \u041C\u0435\u043D\u0435 \u043D\u0456\u0447\u043E\u0433\u043E \u0447\u0438\u043D\u0438\u0442\u0438 \u043D\u0435 \u043C\u043E\u0436\u0435\u0442\u0435 \u0432\u0438.", "ru": "\u042F \u0435\u0441\u043C\u044C \u043B\u043E\u0437\u0430, \u0430 \u0432\u044B \u0432\u0435\u0442\u0432\u0438; \u043A\u0442\u043E \u043F\u0440\u0435\u0431\u044B\u0432\u0430\u0435\u0442 \u0432\u043E \u041C\u043D\u0435, \u0438 \u042F \u0432 \u043D\u0435\u043C, \u0442\u043E\u0442 \u043F\u0440\u0438\u043D\u043E\u0441\u0438\u0442 \u043C\u043D\u043E\u0433\u043E \u043F\u043B\u043E\u0434\u0430; \u0438\u0431\u043E \u0431\u0435\u0437 \u041C\u0435\u043D\u044F \u043D\u0435 \u043C\u043E\u0436\u0435\u0442\u0435 \u0434\u0435\u043B\u0430\u0442\u044C \u043D\u0438\u0447\u0435\u0433\u043E.", "en": "I am the vine, ye are the branches: He that abideth in me, and I in him, the same bringeth forth much fruit: for without me ye can do nothing." } }, { "loc": [12, 15, 13], "ref": { "uk": "\u0420\u0438\u043C\u043B\u044F\u043D 15:13", "ru": "\u0420\u0438\u043C\u043B\u044F\u043D\u0430\u043C 15:13", "en": "Romans 15:13" }, "t": { "uk": "\u0411\u043E\u0433 \u0436\u0435 \u043D\u0430\u0434\u0456\u0457 \u043D\u0435\u0445\u0430\u0439 \u0432\u0430\u0441 \u043D\u0430\u043F\u043E\u0432\u043D\u0438\u0442\u044C \u0443\u0441\u044F\u043A\u043E\u044E \u0440\u0430\u0434\u0456\u0441\u0442\u044E \u0439 \u043C\u0438\u0440\u043E\u043C \u0443 \u0432\u0456\u0440\u0456, \u0449\u043E\u0431 \u0432\u0438 \u0437\u0431\u0430\u0433\u0430\u0442\u0438\u043B\u0438\u0441\u044C \u043D\u0430\u0434\u0456\u0454\u044E, \u0441\u0438\u043B\u043E\u044E \u0414\u0443\u0445\u0430 \u0421\u0432\u044F\u0442\u043E\u0433\u043E!", "ru": "\u0411\u043E\u0433 \u0436\u0435 \u043D\u0430\u0434\u0435\u0436\u0434\u044B \u0434\u0430 \u0438\u0441\u043F\u043E\u043B\u043D\u0438\u0442 \u0432\u0430\u0441 \u0432\u0441\u044F\u043A\u043E\u0439 \u0440\u0430\u0434\u043E\u0441\u0442\u0438 \u0438 \u043C\u0438\u0440\u0430 \u0432 \u0432\u0435\u0440\u0435, \u0434\u0430\u0431\u044B \u0432\u044B, \u0441\u0438\u043B\u043E\u044E \u0414\u0443\u0445\u0430 \u0421\u0432\u044F\u0442\u0430\u0433\u043E, \u043E\u0431\u043E\u0433\u0430\u0442\u0438\u043B\u0438\u0441\u044C \u043D\u0430\u0434\u0435\u0436\u0434\u043E\u044E.", "en": "Now the God of hope fill you with all joy and peace in believing, that ye may abound in hope, through the power of the Holy Ghost." } }, { "loc": [22, 1, 7], "ref": { "uk": "2 \u0422\u0438\u043C\u043E\u0444\u0456\u044F 1:7", "ru": "2 \u0422\u0438\u043C\u043E\u0444\u0435\u044E 1:7", "en": "2 Timothy 1:7" }, "t": { "uk": "\u0411\u043E \u043D\u0435 \u0434\u0430\u0432 \u043D\u0430\u043C \u0411\u043E\u0433 \u0434\u0443\u0445\u0430 \u0441\u0442\u0440\u0430\u0445\u0443, \u0430\u043B\u0435 \u0441\u0438\u043B\u0438, \u0456 \u043B\u044E\u0431\u043E\u0432\u0438, \u0456 \u0437\u0434\u043E\u0440\u043E\u0432\u043E\u0433\u043E \u0440\u043E\u0437\u0443\u043C\u0443.", "ru": "\u0438\u0431\u043E \u0434\u0430\u043B \u043D\u0430\u043C \u0411\u043E\u0433 \u0434\u0443\u0445\u0430 \u043D\u0435 \u0431\u043E\u044F\u0437\u043D\u0438, \u043D\u043E \u0441\u0438\u043B\u044B \u0438 \u043B\u044E\u0431\u0432\u0438 \u0438 \u0446\u0435\u043B\u043E\u043C\u0443\u0434\u0440\u0438\u044F.", "en": "For God hath not given us the spirit of fear; but of power, and of love, and of a sound mind." } }, { "loc": [18, 3, 23], "ref": { "uk": "\u041A\u043E\u043B\u043E\u0441\u044F\u043D 3:23", "ru": "\u041A\u043E\u043B\u043E\u0441\u0441\u044F\u043D\u0430\u043C 3:23", "en": "Colossians 3:23" }, "t": { "uk": "\u0406 \u0432\u0441\u0435, \u0449\u043E \u0442\u0456\u043B\u044C\u043A\u0438 \u0447\u0438\u043D\u0438\u0442\u0435, \u0440\u043E\u0431\u0456\u0442\u044C \u0432\u0456\u0434 \u0434\u0443\u0448\u0456, \u043D\u0435\u043C\u043E\u0432 \u0413\u043E\u0441\u043F\u043E\u0434\u0435\u0432\u0456, \u0430 \u043D\u0435 \u043B\u044E\u0434\u044F\u043C!", "ru": "\u0418 \u0432\u0441\u0435, \u0447\u0442\u043E \u0434\u0435\u043B\u0430\u0435\u0442\u0435, \u0434\u0435\u043B\u0430\u0439\u0442\u0435 \u043E\u0442 \u0434\u0443\u0448\u0438, \u043A\u0430\u043A \u0434\u043B\u044F \u0413\u043E\u0441\u043F\u043E\u0434\u0430, \u0430 \u043D\u0435 \u0434\u043B\u044F \u0447\u0435\u043B\u043E\u0432\u0435\u043A\u043E\u0432,", "en": "And whatsoever ye do, do it heartily, as to the Lord, and not unto men;" } }, { "loc": [13, 13, 4], "ref": { "uk": "1 \u041A\u043E\u0440\u0438\u043D\u0442\u044F\u043D 13:4", "ru": "1 \u041A\u043E\u0440\u0438\u043D\u0444\u044F\u043D\u0430\u043C 13:4", "en": "1 Corinthians 13:4" }, "t": { "uk": "\u041B\u044E\u0431\u043E\u0432 \u0434\u043E\u0432\u0433\u043E\u0442\u0435\u0440\u043F\u0438\u0442\u044C, \u043B\u044E\u0431\u043E\u0432 \u043C\u0438\u043B\u043E\u0441\u0435\u0440\u0434\u0441\u0442\u0432\u0443\u0454, \u043D\u0435 \u0437\u0430\u0437\u0434\u0440\u0438\u0442\u044C, \u043B\u044E\u0431\u043E\u0432 \u043D\u0435 \u0432\u0435\u043B\u0438\u0447\u0430\u0454\u0442\u044C\u0441\u044F, \u043D\u0435 \u043D\u0430\u0434\u0438\u043C\u0430\u0454\u0442\u044C\u0441\u044F,", "ru": "\u041B\u044E\u0431\u043E\u0432\u044C \u0434\u043E\u043B\u0433\u043E\u0442\u0435\u0440\u043F\u0438\u0442, \u043C\u0438\u043B\u043E\u0441\u0435\u0440\u0434\u0441\u0442\u0432\u0443\u0435\u0442, \u043B\u044E\u0431\u043E\u0432\u044C \u043D\u0435 \u0437\u0430\u0432\u0438\u0434\u0443\u0435\u0442, \u043B\u044E\u0431\u043E\u0432\u044C \u043D\u0435 \u043F\u0440\u0435\u0432\u043E\u0437\u043D\u043E\u0441\u0438\u0442\u0441\u044F, \u043D\u0435 \u0433\u043E\u0440\u0434\u0438\u0442\u0441\u044F,", "en": "Charity suffereth long, and is kind; charity envieth not; charity vaunteth not itself, is not puffed up," } }, { "loc": [25, 13, 8], "ref": { "uk": "\u0404\u0432\u0440\u0435\u0457\u0432 13:8", "ru": "\u0415\u0432\u0440\u0435\u044F\u043C 13:8", "en": "Hebrews 13:8" }, "t": { "uk": "\u0406\u0441\u0443\u0441 \u0425\u0440\u0438\u0441\u0442\u043E\u0441 \u0443\u0447\u043E\u0440\u0430, \u0456 \u0441\u044C\u043E\u0433\u043E\u0434\u043D\u0456, \u0456 \u043D\u0430\u0432\u0456\u043A\u0438 \u0422\u043E\u0439 \u0421\u0430\u043C\u0438\u0439!", "ru": "\u0418\u0438\u0441\u0443\u0441 \u0425\u0440\u0438\u0441\u0442\u043E\u0441 \u0432\u0447\u0435\u0440\u0430 \u0438 \u0441\u0435\u0433\u043E\u0434\u043D\u044F \u0438 \u0432\u043E \u0432\u0435\u043A\u0438 \u0422\u043E\u0442 \u0436\u0435.", "en": "Jesus Christ the same yesterday, and to day, and for ever." } }, { "loc": [26, 3, 20], "ref": { "uk": "\u041E\u0431\u2019\u044F\u0432\u043B\u0435\u043D\u043D\u044F 3:20", "ru": "\u041E\u0442\u043A\u0440\u043E\u0432\u0435\u043D\u0438\u0435 3:20", "en": "Revelation 3:20" }, "t": { "uk": "\u041E\u0441\u044C \u042F \u0441\u0442\u043E\u044E \u043F\u0456\u0434 \u0434\u0432\u0435\u0440\u0438\u043C\u0430 \u0442\u0430 \u0441\u0442\u0443\u043A\u0430\u044E: \u043A\u043E\u043B\u0438 \u0445\u0442\u043E \u043F\u043E\u0447\u0443\u0454 \u041C\u0456\u0439 \u0433\u043E\u043B\u043E\u0441 \u0456 \u0434\u0432\u0435\u0440\u0456 \u0432\u0456\u0434\u0447\u0438\u043D\u0438\u0442\u044C, \u042F \u0434\u043E \u043D\u044C\u043E\u0433\u043E \u0432\u0432\u0456\u0439\u0434\u0443, \u0456 \u0431\u0443\u0434\u0443 \u0432\u0435\u0447\u0435\u0440\u044F\u0442\u0438 \u0437 \u043D\u0438\u043C, \u0430 \u0432\u0456\u043D \u0437\u043E \u041C\u043D\u043E\u044E.", "ru": "\u0421\u0435, \u0441\u0442\u043E\u044E \u0443 \u0434\u0432\u0435\u0440\u0438 \u0438 \u0441\u0442\u0443\u0447\u0443: \u0435\u0441\u043B\u0438 \u043A\u0442\u043E \u0443\u0441\u043B\u044B\u0448\u0438\u0442 \u0433\u043E\u043B\u043E\u0441 \u041C\u043E\u0439 \u0438 \u043E\u0442\u0432\u043E\u0440\u0438\u0442 \u0434\u0432\u0435\u0440\u044C, \u0432\u043E\u0439\u0434\u0443 \u043A \u043D\u0435\u043C\u0443, \u0438 \u0431\u0443\u0434\u0443 \u0432\u0435\u0447\u0435\u0440\u044F\u0442\u044C \u0441 \u043D\u0438\u043C, \u0438 \u043E\u043D \u0441\u043E \u041C\u043D\u043E\u044E.", "en": "Behold, I stand at the door, and knock: if any man hear my voice, and open the door, I will come in to him, and will sup with him, and he with me." } }, { "loc": [2, 1, 37], "ref": { "uk": "\u041B\u0443\u043A\u0438 1:37", "ru": "\u041B\u0443\u043A\u0438 1:37", "en": "Luke 1:37" }, "t": { "uk": "\u0411\u043E \u201E\u0434\u043B\u044F \u0411\u043E\u0433\u0430 \u043D\u0435\u043C\u0430 \u043D\u0435\u043C\u043E\u0436\u043B\u0438\u0432\u043E\u0457 \u0436\u043E\u0434\u043D\u043E\u0457 \u0440\u0435\u0447\u0456!\u201C", "ru": "\u0438\u0431\u043E \u0443 \u0411\u043E\u0433\u0430 \u043D\u0435 \u043E\u0441\u0442\u0430\u043D\u0435\u0442\u0441\u044F \u0431\u0435\u0441\u0441\u0438\u043B\u044C\u043D\u044B\u043C \u043D\u0438\u043A\u0430\u043A\u043E\u0435 \u0441\u043B\u043E\u0432\u043E.", "en": "For with God nothing shall be impossible." } }, { "loc": [8, 1, 9], "ref": { "uk": "1 \u0406\u0432\u0430\u043D\u0430 1:9", "ru": "1 \u0418\u043E\u0430\u043D\u043D\u0430 1:9", "en": "1 John 1:9" }, "t": { "uk": "\u041A\u043E\u043B\u0438 \u043C\u0438 \u0441\u0432\u043E\u0457 \u0433\u0440\u0456\u0445\u0438 \u0432\u0438\u0437\u043D\u0430\u0454\u043C\u043E, \u0442\u043E \u0412\u0456\u043D \u0432\u0456\u0440\u043D\u0438\u0439 \u0442\u0430 \u043F\u0440\u0430\u0432\u0435\u0434\u043D\u0438\u0439, \u0449\u043E\u0431 \u0433\u0440\u0456\u0445\u0438 \u043D\u0430\u043C \u043F\u0440\u043E\u0441\u0442\u0438\u0442\u0438, \u0442\u0430 \u043E\u0447\u0438\u0441\u0442\u0438\u0442\u0438 \u043D\u0430\u0441 \u0432\u0456\u0434 \u043D\u0435\u043F\u0440\u0430\u0432\u0434\u0438 \u0432\u0441\u0456\u043B\u044F\u043A\u043E\u0457.", "ru": "\u0415\u0441\u043B\u0438 \u0438\u0441\u043F\u043E\u0432\u0435\u0434\u0443\u0435\u043C \u0433\u0440\u0435\u0445\u0438 \u043D\u0430\u0448\u0438, \u0442\u043E \u041E\u043D, \u0431\u0443\u0434\u0443\u0447\u0438 \u0432\u0435\u0440\u0435\u043D \u0438 \u043F\u0440\u0430\u0432\u0435\u0434\u0435\u043D, \u043F\u0440\u043E\u0441\u0442\u0438\u0442 \u043D\u0430\u043C \u0433\u0440\u0435\u0445\u0438 \u043D\u0430\u0448\u0438 \u0438 \u043E\u0447\u0438\u0441\u0442\u0438\u0442 \u043D\u0430\u0441 \u043E\u0442 \u0432\u0441\u044F\u043A\u043E\u0439 \u043D\u0435\u043F\u0440\u0430\u0432\u0434\u044B.", "en": "If we confess our sins, he is faithful and just to forgive us our sins, and to cleanse us from all unrighteousness." } }, { "loc": [0, 28, 20], "ref": { "uk": "\u041C\u0430\u0442\u0432\u0456\u044F 28:20", "ru": "\u041C\u0430\u0442\u0444\u0435\u044F 28:20", "en": "Matthew 28:20" }, "t": { "uk": "\u043D\u0430\u0432\u0447\u0430\u044E\u0447\u0438 \u0457\u0445 \u0437\u0431\u0435\u0440\u0456\u0433\u0430\u0442\u0438 \u0432\u0441\u0435 \u0442\u0435, \u0449\u043E \u042F \u0432\u0430\u043C \u0437\u0430\u043F\u043E\u0432\u0456\u0432. \u0406 \u043E\u0442\u043E, \u042F \u043F\u0435\u0440\u0435\u0431\u0443\u0432\u0430\u0442\u0438\u043C\u0443 \u0437 \u0432\u0430\u043C\u0438 \u043F\u043E\u0432\u0441\u044F\u043A\u0434\u0435\u043D\u043D\u043E \u0430\u0436 \u0434\u043E \u043A\u0456\u043D\u0446\u044F \u0432\u0456\u043A\u0443\u201C! \u0410\u043C\u0456\u043D\u044C.", "ru": "\u0443\u0447\u0430 \u0438\u0445 \u0441\u043E\u0431\u043B\u044E\u0434\u0430\u0442\u044C \u0432\u0441\u0435, \u0447\u0442\u043E \u042F \u043F\u043E\u0432\u0435\u043B\u0435\u043B \u0432\u0430\u043C; \u0438 \u0441\u0435, \u042F \u0441 \u0432\u0430\u043C\u0438 \u0432\u043E \u0432\u0441\u0435 \u0434\u043D\u0438 \u0434\u043E \u0441\u043A\u043E\u043D\u0447\u0430\u043D\u0438\u044F \u0432\u0435\u043A\u0430. \u0410\u043C\u0438\u043D\u044C.", "en": "Teaching them to observe all things whatsoever I have commanded you: and, lo, I am with you alway, even unto the end of the world. Amen." } }, { "loc": [12, 5, 8], "ref": { "uk": "\u0420\u0438\u043C\u043B\u044F\u043D 5:8", "ru": "\u0420\u0438\u043C\u043B\u044F\u043D\u0430\u043C 5:8", "en": "Romans 5:8" }, "t": { "uk": "\u0410 \u0411\u043E\u0433 \u0434\u043E\u0432\u043E\u0434\u0438\u0442\u044C \u0421\u0432\u043E\u044E \u043B\u044E\u0431\u043E\u0432 \u0434\u043E \u043D\u0430\u0441 \u0442\u0438\u043C, \u0449\u043E \u0425\u0440\u0438\u0441\u0442\u043E\u0441 \u0443\u043C\u0435\u0440 \u0437\u0430 \u043D\u0430\u0441, \u043A\u043E\u043B\u0438 \u043C\u0438 \u0431\u0443\u043B\u0438 \u0449\u0435 \u0433\u0440\u0456\u0448\u043D\u0438\u043A\u0430\u043C\u0438.", "ru": "\u041D\u043E \u0411\u043E\u0433 \u0421\u0432\u043E\u044E \u043B\u044E\u0431\u043E\u0432\u044C \u043A \u043D\u0430\u043C \u0434\u043E\u043A\u0430\u0437\u044B\u0432\u0430\u0435\u0442 \u0442\u0435\u043C, \u0447\u0442\u043E \u0425\u0440\u0438\u0441\u0442\u043E\u0441 \u0443\u043C\u0435\u0440 \u0437\u0430 \u043D\u0430\u0441, \u043A\u043E\u0433\u0434\u0430 \u043C\u044B \u0431\u044B\u043B\u0438 \u0435\u0449\u0435 \u0433\u0440\u0435\u0448\u043D\u0438\u043A\u0430\u043C\u0438.", "en": "But God commendeth his love toward us, in that, while we were yet sinners, Christ died for us." } }];
  function doGet(e) {
    var key = e && e.parameter && e.parameter.ics;
    if (key) return icsOut(String(key), String(e.parameter.l || "uk"));
    if (e && e.parameter && e.parameter.pub) return out(publicOut());
    return out({ ok: true, app: "misto-svitla" });
  }
  __name(doGet, "doGet");
  function publicOut() {
    var c = CacheService.getScriptCache(), hit = c.get("pub");
    if (hit) return JSON.parse(hit);
    var st = settingsAll(), keys = ["address_uk", "address_ru", "map", "tg", "ig", "yt", "fb"], set = {};
    keys.forEach(function(k) {
      set[k] = st[k];
    });
    var res = { events: rows("Events").map(eventOut).filter(function(e) {
      return e.active;
    }), settings: set };
    c.put("pub", JSON.stringify(res), 600);
    return res;
  }
  __name(publicOut, "publicOut");
  function icsOut(key, l) {
    var x = eventByKey(key);
    if (!x || !occursOn(x.ev, x.date)) return ContentService.createTextOutput("Not found");
    l = l === "ru" || l === "en" ? l : "uk";
    var st = settingsAll(), start = startOf(x.date, x.ev.time), end = new Date(start.getTime() + (x.ev.kind === "sunday" ? 120 : 90) * 6e4);
    var f = /* @__PURE__ */ __name(function(d) {
      return d.toISOString().replace(/[-:]/g, "").replace(/\.\d{3}/, "");
    }, "f");
    var esc = /* @__PURE__ */ __name(function(t) {
      return String(t || "").replace(/\\/g, "\\\\").replace(/\n/g, "\\n").replace(/([,;])/g, "\\$1");
    }, "esc");
    var pick = /* @__PURE__ */ __name(function(o) {
      return o && (o[l] || o.uk) || "";
    }, "pick");
    var place = x.ev.link ? x.ev.link : pick(x.ev.where) && !/церкв/i.test(pick(x.ev.where)) ? pick(x.ev.where) : st["address_" + (l === "ru" ? "ru" : "uk")];
    var desc = [pick(x.ev.who), pick(x.ev.desc)].filter(Boolean).join(". ");
    var ics = [
      "BEGIN:VCALENDAR",
      "VERSION:2.0",
      "PRODID:-//Misto Svitla//UA",
      "CALSCALE:GREGORIAN",
      "METHOD:PUBLISH",
      "BEGIN:VEVENT",
      "UID:" + key.replace(/[^\w@.-]/g, "") + "@misto-svitla",
      "DTSTAMP:" + f(/* @__PURE__ */ new Date()),
      "DTSTART:" + f(start),
      "DTEND:" + f(end),
      "SUMMARY:" + esc(pick(x.ev.title)),
      "LOCATION:" + esc(place),
      "DESCRIPTION:" + esc(desc),
      "BEGIN:VALARM",
      "TRIGGER:-PT1H",
      "ACTION:DISPLAY",
      "DESCRIPTION:" + esc(pick(x.ev.title)),
      "END:VALARM",
      "END:VEVENT",
      "END:VCALENDAR"
    ].join("\r\n");
    return ContentService.createTextOutput(ics).setMimeType(ContentService.MimeType.ICAL);
  }
  __name(icsOut, "icsOut");
  function doPost(e) {
    var body = {};
    try {
      body = JSON.parse(e && e.postData ? e.postData.contents : "{}");
    } catch (err) {
      return out({ error: "\u041D\u0435\u043A\u043E\u0440\u0435\u043A\u0442\u043D\u0438\u0439 \u0437\u0430\u043F\u0438\u0442" });
    }
    if (body.cloudKey !== void 0) return out(cloudIn(body));
    if (cloudOn()) {
      var fw = UrlFetchApp.fetch(prop("CLOUD_URL"), { method: "post", contentType: "text/plain;charset=utf-8", payload: e.postData.contents, muteHttpExceptions: true });
      return body.update_id !== void 0 ? HtmlService.createHtmlOutput("ok") : ContentService.createTextOutput(fw.getContentText()).setMimeType(ContentService.MimeType.JSON);
    }
    if (body.update_id !== void 0) {
      try {
        var cache = CacheService.getScriptCache(), k = "u" + body.update_id;
        if (!cache.get(k)) {
          cache.put(k, "1", 21600);
          onUpdate(body);
        }
      } catch (err) {
        log("bot", err);
      }
      return HtmlService.createHtmlOutput("ok");
    }
    try {
      return out(handleApi(body));
    } catch (err) {
      var msg = err && err.message || String(err);
      if (!/[а-яіїєґ]/i.test(msg)) log("api " + (body.action || ""), err);
      return out({ error: msg });
    }
  }
  __name(doPost, "doPost");
  function out(o) {
    return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
  }
  __name(out, "out");
  var _ss = null, _cache = {};
  function prop(k) {
    return PropertiesService.getScriptProperties().getProperty(k) || "";
  }
  __name(prop, "prop");
  function ss() {
    if (_ss) return _ss;
    var id = prop("SHEET_ID");
    _ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
    if (!_ss) throw new Error("\u041D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E \u0442\u0430\u0431\u043B\u0438\u0446\u044E. \u0412\u0456\u0434\u043A\u0440\u0438\u0439\u0442\u0435 \u0441\u043A\u0440\u0438\u043F\u0442 \u0447\u0435\u0440\u0435\u0437 \u0420\u043E\u0437\u0448\u0438\u0440\u0435\u043D\u043D\u044F \u2192 Apps Script \u0443 \u0442\u0430\u0431\u043B\u0438\u0446\u0456 \u0430\u0431\u043E \u0432\u043A\u0430\u0436\u0456\u0442\u044C SHEET_ID.");
    return _ss;
  }
  __name(ss, "ss");
  var _sheets = {};
  function sheet(name) {
    if (_sheets[name]) return _sheets[name];
    var sh = ss().getSheetByName(name);
    if (sh && sh.getLastColumn() < SHEETS[name].length) sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]).setFontWeight("bold");
    if (!sh) {
      sh = ss().insertSheet(name);
      sh.getRange(1, 1, sh.getMaxRows(), Math.max(sh.getMaxColumns(), SHEETS[name].length)).setNumberFormat("@");
      sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]).setFontWeight("bold");
      sh.setFrozenRows(1);
    }
    _sheets[name] = sh;
    return sh;
  }
  __name(sheet, "sheet");
  function rows(name) {
    if (_cache[name]) return _cache[name];
    var sh = sheet(name), head = SHEETS[name], n = sh.getLastRow(), res = [];
    if (n > 1) {
      var vals = sh.getRange(2, 1, n - 1, head.length).getValues();
      for (var i = 0; i < vals.length; i++) {
        var o = { _r: i + 2 };
        for (var j = 0; j < head.length; j++) o[head[j]] = cell2(head[j], vals[i][j]);
        res.push(o);
      }
    }
    _cache[name] = res;
    return res;
  }
  __name(rows, "rows");
  function cell2(col, v) {
    if (v instanceof Date) return col === "time" || v.getFullYear() < 1901 ? Utilities.formatDate(v, TZ, "HH:mm") : Utilities.formatDate(v, TZ, "yyyy-MM-dd");
    return v === null || v === void 0 ? "" : v;
  }
  __name(cell2, "cell");
  function rowValues(name, o) {
    return SHEETS[name].map(function(h) {
      var v = o[h];
      return v === void 0 || v === null ? "" : String(v);
    });
  }
  __name(rowValues, "rowValues");
  function addRow(name, o) {
    sheet(name).appendRow(rowValues(name, o));
    delete _cache[name];
  }
  __name(addRow, "addRow");
  function setRow(name, o) {
    sheet(name).getRange(o._r, 1, 1, SHEETS[name].length).setValues([rowValues(name, o)]);
  }
  __name(setRow, "setRow");
  function delRows(name, list) {
    var sh = sheet(name);
    list.map(function(o) {
      return o._r;
    }).sort(function(a, b) {
      return b - a;
    }).forEach(function(r) {
      sh.deleteRow(r);
    });
    delete _cache[name];
  }
  __name(delRows, "delRows");
  function findUser(id) {
    id = String(id);
    var all = rows("Users");
    var hit = null;
    for (var i = 0; i < all.length; i++) if (String(all[i].id) === id) {
      if (all[i].status === "ok") return all[i];
      hit = hit || all[i];
    }
    return hit;
  }
  __name(findUser, "findUser");
  function findBy(name, id) {
    var all = rows(name);
    for (var i = 0; i < all.length; i++) if (String(all[i].id) === String(id)) return all[i];
    return null;
  }
  __name(findBy, "findBy");
  function newId() {
    return Utilities.getUuid().replace(/-/g, "").slice(0, 10);
  }
  __name(newId, "newId");
  function parseJ(s, d) {
    try {
      return s ? JSON.parse(s) : d;
    } catch (e) {
      return d;
    }
  }
  __name(parseJ, "parseJ");
  function first(name) {
    return String(name || "").trim().split(/\s+/)[0] || "";
  }
  __name(first, "first");
  function kyivDate(d) {
    return Utilities.formatDate(d || /* @__PURE__ */ new Date(), TZ, "yyyy-MM-dd");
  }
  __name(kyivDate, "kyivDate");
  function startOf(date, time) {
    return Utilities.parseDate(date + " " + time, TZ, "yyyy-MM-dd HH:mm");
  }
  __name(startOf, "startOf");
  function log(where, err) {
    try {
      addRow("Log", { at: Utilities.formatDate(/* @__PURE__ */ new Date(), TZ, "yyyy-MM-dd HH:mm:ss"), where, message: String(err && err.stack || err).slice(0, 3e3) });
    } catch (e) {
    }
  }
  __name(log, "log");
  function roleOf(u) {
    var admins = prop("ADMIN_IDS").split(",").map(function(s) {
      return s.trim();
    });
    if (admins.indexOf(String(u.id)) >= 0) return "admin";
    return ROLES.indexOf(u.role) >= 0 ? u.role : "member";
  }
  __name(roleOf, "roleOf");
  function has(role, list) {
    return list.indexOf(role) >= 0;
  }
  __name(has, "has");
  function srcOf(param) {
    var p = String(param || "").replace(/^\/start\s+/, "");
    var m = p.match(/^src_([a-z0-9]{1,20})$/);
    if (m) return m[1];
    return /^ev_/.test(p) ? "friend" : "";
  }
  __name(srcOf, "srcOf");
  var SRC_NAMES = { instagram: "Instagram", youtube: "YouTube", facebook: "Facebook", tiktok: "TikTok", flyer: "\u043B\u0438\u0441\u0442\u0456\u0432\u043A\u0430", screen: "\u0435\u043A\u0440\u0430\u043D \u0443 \u0437\u0430\u043B\u0456", maps: "Google Maps", site: "\u0441\u0442\u043E\u0440\u0456\u043D\u043A\u0430 \u0434\u043B\u044F \u0433\u043E\u0441\u0442\u0435\u0439", friend: "\u0432\u0456\u0434 \u0434\u0440\u0443\u0437\u0456\u0432" };
  function srcName(k) {
    return SRC_NAMES[k] || k || "\u043D\u0435\u0432\u0456\u0434\u043E\u043C\u043E";
  }
  __name(srcName, "srcName");
  function langOf(x) {
    return x && (x.lang === "ru" || x.lang === "en") ? x.lang : "uk";
  }
  __name(langOf, "langOf");
  function settingsAll() {
    var o = {}, k;
    for (k in SETTINGS_DEFAULT) o[k] = SETTINGS_DEFAULT[k];
    rows("Settings").forEach(function(r) {
      if (!(r.key in SETTINGS_DEFAULT)) return;
      var v = r.value;
      if (Object.prototype.toString.call(v) === "[object Date]") v = Utilities.formatDate(v, TZ, "HH:mm");
      o[r.key] = String(v);
    });
    return o;
  }
  __name(settingsAll, "settingsAll");
  function verifySigned(str) {
    var token = prop("BOT_TOKEN"), pairs = String(str || "").split("&"), hash = "", kv = [], f = {};
    pairs.forEach(function(p) {
      var i = p.indexOf("=");
      if (i < 0) return;
      var k = p.slice(0, i), v = decodeURIComponent(p.slice(i + 1));
      if (k === "hash") {
        hash = v;
        return;
      }
      kv.push([k, v]);
      f[k] = v;
    });
    kv.sort(function(a, b) {
      return a[0] < b[0] ? -1 : a[0] > b[0] ? 1 : 0;
    });
    var dcs = kv.map(function(x) {
      return x[0] + "=" + x[1];
    }).join("\n");
    var secret = Utilities.computeHmacSha256Signature(Utilities.newBlob(token).getBytes(), Utilities.newBlob("WebAppData").getBytes());
    var sig = Utilities.computeHmacSha256Signature(Utilities.newBlob(dcs).getBytes(), secret);
    var hex = sig.map(function(b) {
      var h = (b < 0 ? b + 256 : b).toString(16);
      return h.length < 2 ? "0" + h : h;
    }).join("");
    if (!hash || hex !== hash) throw new Error("\u041D\u0435 \u0432\u0434\u0430\u043B\u043E\u0441\u044F \u043F\u0435\u0440\u0435\u0432\u0456\u0440\u0438\u0442\u0438 \u0432\u0445\u0456\u0434. \u0417\u0430\u043A\u0440\u0438\u0439\u0442\u0435 \u0439 \u0432\u0456\u0434\u043A\u0440\u0438\u0439\u0442\u0435 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043E\u043A \u0437\u043D\u043E\u0432\u0443");
    return f;
  }
  __name(verifySigned, "verifySigned");
  function checkInit(initData) {
    if (!initData) throw new Error("\u0412\u0456\u0434\u043A\u0440\u0438\u0439\u0442\u0435 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043E\u043A \u0443 Telegram");
    var f = verifySigned(initData), user = f.user ? JSON.parse(f.user) : null;
    if (Date.now() / 1e3 - Number(f.auth_date || 0) > 7 * 86400) throw new Error("\u0421\u0435\u0441\u0456\u044F \u0437\u0430\u0441\u0442\u0430\u0440\u0456\u043B\u0430. \u0417\u0430\u043A\u0440\u0438\u0439\u0442\u0435 \u0439 \u0432\u0456\u0434\u043A\u0440\u0438\u0439\u0442\u0435 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043E\u043A \u0437\u043D\u043E\u0432\u0443");
    if (!user || !user.id) throw new Error("\u041D\u0435\u043C\u0430\u0454 \u0434\u0430\u043D\u0438\u0445 \u043A\u043E\u0440\u0438\u0441\u0442\u0443\u0432\u0430\u0447\u0430");
    user._src = srcOf(f.start_param);
    return user;
  }
  __name(checkInit, "checkInit");
  function claimJoin(id) {
    var lock = LockService.getScriptLock(), c = CacheService.getScriptCache(), k = "join:" + id;
    try {
      lock.waitLock(1e4);
    } catch (e) {
      return !c.get(k);
    }
    try {
      if (c.get(k)) return false;
      c.put(k, "1", 21600);
      return true;
    } finally {
      lock.releaseLock();
    }
  }
  __name(claimJoin, "claimJoin");
  function contactFromApp(tgUser, u, body) {
    var id = String(tgUser.id), f = verifySigned(body.contact), c = parseJ(f.contact, {});
    if (String(c.user_id) !== id || !c.phone_number) throw new Error("\u0426\u0435 \u043D\u0435 \u0432\u0430\u0448 \u043D\u043E\u043C\u0435\u0440");
    var lang = String(tgUser.language_code || "").indexOf("ru") === 0 ? "ru" : "uk", t = T[lang];
    var name = txt(body.name, 60).replace(/\s+/g, " ").trim() || [tgUser.first_name, tgUser.last_name].filter(Boolean).join(" ");
    if (!u) {
      addRow("Users", { id, name, phone: "", username: tgUser.username || "", role: "member", status: "contact", lang, created: Date.now(), src: tgUser._src || "" });
      _cache = {};
      u = findUser(id);
    }
    var wasOk = u.status === "ok";
    if (!u.name || name) u.name = name || u.name;
    u.phone = (String(c.phone_number).charAt(0) === "+" ? "" : "+") + c.phone_number;
    u.username = tgUser.username || u.username || "";
    u.status = "ok";
    u.lang = u.lang || lang;
    setRow("Users", u);
    if (!wasOk && claimJoin(id)) {
      try {
        applyInvite(u, t);
        welcome(id, u, t);
      } catch (e) {
      }
      notifyRoles(["admin"], "\u{1F44B} \u041D\u043E\u0432\u0438\u0439 \u0443\u0447\u0430\u0441\u043D\u0438\u043A: " + u.name + ", " + u.phone + (u.username ? ", @" + u.username : "") + " (\u0447\u0435\u0440\u0435\u0437 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043E\u043A" + (u.src ? ", \u0434\u0436\u0435\u0440\u0435\u043B\u043E: " + srcName(u.src) : "") + ")");
    }
    return { ok: true };
  }
  __name(contactFromApp, "contactFromApp");
  function registerFromApp(tgUser, u, body) {
    var id = String(tgUser.id), name = txt(body.name, 60).replace(/\s+/g, " ").trim();
    if (name.length < 2) throw new Error("\u0412\u043A\u0430\u0436\u0456\u0442\u044C \u0456\u043C\u2019\u044F");
    var lang = String(tgUser.language_code || "").indexOf("ru") === 0 ? "ru" : "uk";
    if (!u) {
      addRow("Users", { id, name, phone: "", username: tgUser.username || "", role: "member", status: "contact", lang, created: Date.now(), src: tgUser._src || "" });
      return { ok: true, status: "contact" };
    }
    u.name = name;
    u.username = tgUser.username || u.username || "";
    if (u.status !== "ok") u.status = "contact";
    setRow("Users", u);
    return { ok: true, status: u.status };
  }
  __name(registerFromApp, "registerFromApp");
  function handleApi(body) {
    var tgUser = checkInit(body.initData), id = String(tgUser.id), action = body.action || "load";
    var u = findUser(id);
    if (action === "register") return registerFromApp(tgUser, u, body);
    if (action === "contact") return contactFromApp(tgUser, u, body);
    if (!u || u.status !== "ok") return { error: "NOT_REGISTERED" };
    if (action === "room") {
      u.role = roleOf(u);
      return roomView(u, String(body.key || ""));
    }
    if (action === "ping") return { online: onlineMark(id) };
    var fn = ACTIONS[action];
    if (!fn) throw new Error("\u041D\u0435\u0432\u0456\u0434\u043E\u043C\u0430 \u0434\u0456\u044F");
    if (action === "load") {
      u.role = roleOf(u);
      var d = buildD(u);
      d.online = onlineMark(id);
      return d;
    }
    var lock = LockService.getScriptLock();
    lock.waitLock(25e3);
    try {
      _cache = {};
      u = findUser(id);
      u.role = roleOf(u);
      if (fn.admin && u.role !== "admin") throw new Error("\u041B\u0438\u0448\u0435 \u0434\u043B\u044F \u0430\u0434\u043C\u0456\u043D\u0456\u0441\u0442\u0440\u0430\u0442\u043E\u0440\u0456\u0432");
      if (fn.leader && !has(u.role, ["leader", "minister", "admin"])) throw new Error("\u041B\u0438\u0448\u0435 \u0434\u043B\u044F \u043B\u0456\u0434\u0435\u0440\u0456\u0432");
      var res = fn(u, body) || {};
      if (/^(event|settings)/.test(action)) CacheService.getScriptCache().put("pub", "", 1);
      if (res.light) return res.light;
      _cache = {};
      var me = findUser(id);
      me.role = roleOf(me);
      var D = buildD(me);
      if (res.flash) D.flash = res.flash;
      return D;
    } finally {
      lock.releaseLock();
    }
  }
  __name(handleApi, "handleApi");
  function txt(s, max) {
    s = String(s === void 0 || s === null ? "" : s).replace(/\r/g, "").trim();
    return max ? s.slice(0, max) : s;
  }
  __name(txt, "txt");
  function needText(s, max, what) {
    var t = txt(s, max);
    if (!t) throw new Error("\u0417\u0430\u043F\u043E\u0432\u043D\u0456\u0442\u044C \u043F\u043E\u043B\u0435 \xAB" + what + "\xBB");
    return t;
  }
  __name(needText, "needText");
  function eventOut(e) {
    return {
      id: String(e.id),
      type: e.type === "dates" ? "dates" : "weekly",
      dow: String(e.dow).split(",").filter(function(x) {
        return x !== "";
      }).map(Number),
      dates: String(e.dates).split(",").map(function(x) {
        return x.trim();
      }).filter(function(x) {
        return /^\d{4}-\d{2}-\d{2}$/.test(x);
      }),
      time: String(e.time),
      kind: KINDS.indexOf(e.kind) >= 0 ? e.kind : "sunday",
      title: { uk: e.title_uk, ru: e.title_ru },
      who: { uk: e.who_uk, ru: e.who_ru },
      where: { uk: e.where_uk, ru: e.where_ru },
      desc: { uk: e.desc_uk, ru: e.desc_ru },
      link: e.link,
      active: String(e.active) !== "0",
      order: Number(e.order) || 0
    };
  }
  __name(eventOut, "eventOut");
  function eventByKey(key) {
    var p = String(key).split("@");
    if (p.length !== 2 || !/^\d{4}-\d{2}-\d{2}$/.test(p[1])) return null;
    var e = findBy("Events", p[0]);
    return e ? { ev: eventOut(e), date: p[1] } : null;
  }
  __name(eventByKey, "eventByKey");
  function occursOn(ev, date) {
    if (ev.type === "dates") return ev.dates.indexOf(date) >= 0;
    var d = startOf(date, "12:00");
    return ev.dow.indexOf(Number(Utilities.formatDate(d, TZ, "u")) % 7) >= 0;
  }
  __name(occursOn, "occursOn");
  function versesMap() {
    var P = PropertiesService.getScriptProperties();
    if (!P.getProperty("VERSES_SEEDED")) {
      var have = rows("CardVerses");
      Object.keys(VERSES_SEED).forEach(function(k) {
        if (have.some(function(r) {
          return Number(r.card) === Number(k);
        })) return;
        VERSES_SEED[k].forEach(function(v, i) {
          addRow("CardVerses", { id: newId(), card: String(k), ref: v.ref, text_uk: v.uk, text_ru: "", userId: "", who: v.who || "", created: String(Date.now() + i) });
        });
      });
      P.setProperty("VERSES_SEEDED", "1");
    }
    var m = {};
    rows("CardVerses").map(function(r) {
      return r;
    }).sort(function(a, b) {
      return Number(a.created) - Number(b.created);
    }).forEach(function(r) {
      var n = Number(r.card);
      if (!n) return;
      (m[n] || (m[n] = [])).push({ id: String(r.id), ref: String(r.ref), uk: String(r.text_uk), ru: String(r.text_ru || ""), who: String(r.who || "") });
    });
    return m;
  }
  __name(versesMap, "versesMap");
  function clockTxt(v, what) {
    v = txt(v, 10);
    if (v && !/^(\d{1,2}:)?[0-5]?\d:[0-5]\d$/.test(v)) throw new Error(what + ": \u0432\u043A\u0430\u0436\u0456\u0442\u044C \u0447\u0430\u0441 \u0443 \u0444\u043E\u0440\u043C\u0430\u0442\u0456 52:10 \u0430\u0431\u043E 1:31:40");
    return v;
  }
  __name(clockTxt, "clockTxt");
  function clockSecs(v) {
    return String(v).split(":").reduce(function(a, n) {
      return a * 60 + Number(n);
    }, 0);
  }
  __name(clockSecs, "clockSecs");
  function sermonsOut() {
    return rows("Sermons").map(function(r) {
      return {
        id: String(r.id),
        date: String(r.date),
        time: String(r.time || ""),
        title: { uk: String(r.title_uk), ru: String(r.title_ru || r.title_uk) },
        speaker: String(r.speaker || ""),
        verse: String(r.verse || ""),
        ask: String(r.ask || ""),
        text: String(r.text || ""),
        video: String(r.video || ""),
        vfrom: String(r.vfrom || ""),
        vto: String(r.vto || ""),
        status: r.status === "published" ? "published" : "announce"
      };
    }).sort(function(a, b) {
      return a.date < b.date ? 1 : -1;
    }).slice(0, 40);
  }
  __name(sermonsOut, "sermonsOut");
  function wayBuild(users, myId) {
    var people = [], feed = [], monthAgo = Date.now() - 30 * 864e5, levels = [0, 0, 0, 0, 0, 0];
    users.forEach(function(x) {
      if (x.status !== "ok") return;
      var pp = parseJ(x.personal, {});
      var P = pp.devs && pp.devs.p || {}, done = 0, kept = 0, cur = 0, started = 0, nm = "", uid = String(x.id);
      for (var n = 1; n <= 48; n++) {
        var p = P[n] || {};
        if (p.done) {
          done++;
          if (n % 8 === 0 && p.done > monthAgo) feed.push({ key: uid + ":lv" + n / 8, uid, name: nm, kind: "level", v: n / 8, at: p.done });
        }
        if (p.kept) kept++;
        if (!cur && !p.done) cur = n;
        if (!started && (p.took || p.done)) started = p.took || p.done;
      }
      if (!started) return;
      if (started > monthAgo) feed.push({ key: uid + ":start", uid, name: nm, kind: "start", v: 0, at: started });
      var kt = [];
      for (var m = 1; m <= 48; m++) if (P[m] && P[m].kept) kt.push(P[m].kept);
      kt.sort(function(a, b) {
        return a - b;
      });
      [5, 10, 20, 30, 48].forEach(function(k) {
        if (kt.length >= k && kt[k - 1] > monthAgo) feed.push({ key: uid + ":kept" + k, uid, name: nm, kind: "kept", v: k, at: kt[k - 1] });
      });
      var lvl = Math.min(5, Math.floor(done / 8));
      levels[lvl]++;
      people.push({ uid, name: nm, done, lvl, me: uid === myId });
    });
    var ch = {};
    rows("Cheers").forEach(function(c) {
      var o = ch[c.key] || (ch[c.key] = { n: 0, mine: {} });
      o.n++;
      if (String(c.fromId) === myId) o.mine[c.kind] = true;
    });
    feed.sort(function(a, b) {
      return b.at - a.at;
    });
    feed = feed.slice(0, 25).map(function(f) {
      var o = ch[f.key] || { n: 0, mine: {} };
      f.cheers = o.n;
      f.mine = o.mine;
      return f;
    });
    people.sort(function(a, b) {
      return b.done - a.done;
    });
    return { devs: { people: people.slice(0, 60), count: people.length, levels }, feed };
  }
  __name(wayBuild, "wayBuild");
  var BG_LINES = [[0, 1, 2], [3, 4, 5], [6, 7, 8], [0, 3, 6], [1, 4, 7], [2, 5, 8], [0, 4, 8], [2, 4, 6]];
  function weekKey() {
    var p = kyivDate().split("-"), d = new Date(Date.UTC(+p[0], +p[1] - 1, +p[2]));
    d.setUTCDate(d.getUTCDate() - (d.getUTCDay() + 6) % 7);
    return d.toISOString().slice(0, 10);
  }
  __name(weekKey, "weekKey");
  function bgMarks(r) {
    var m = String(r && r.marks || "").replace(/[^01]/g, "");
    while (m.length < 9) m += "0";
    return m.slice(0, 9);
  }
  __name(bgMarks, "bgMarks");
  function bgHasLine(m) {
    return BG_LINES.some(function(l) {
      return l.every(function(i) {
        return i === 4 || m.charAt(i) === "1";
      });
    });
  }
  __name(bgHasLine, "bgHasLine");
  function bingoOut(myId) {
    var wk = weekKey(), out2 = { week: wk, mine: "000000000", cells: [0, 0, 0, 0, 0, 0, 0, 0, 0], deeds: 0, people: 0, bingos: 0 };
    rows("Bingo").forEach(function(r) {
      if (String(r.week) !== wk) return;
      var m = bgMarks(r), n = 0;
      for (var i = 0; i < 9; i++) if (i !== 4 && m.charAt(i) === "1") {
        out2.cells[i]++;
        n++;
      }
      if (!n) return;
      out2.deeds += n;
      out2.people++;
      if (bgHasLine(m)) out2.bingos++;
      if (String(r.userId) === myId) out2.mine = m;
    });
    return out2;
  }
  __name(bingoOut, "bingoOut");
  function buildD(u) {
    var now = Date.now(), today = kyivDate(), myId = String(u.id), role = u.role;
    var isAdmin = role === "admin", isLeader = has(role, ["leader", "minister", "admin"]), isPrayer = has(role, ["prayer", "minister", "admin"]);
    var users = rows("Users"), byId = {};
    users.forEach(function(x) {
      byId[String(x.id)] = x;
    });
    var nameOf = /* @__PURE__ */ __name(function(id) {
      var p = byId[String(id)];
      return p ? p.name : "";
    }, "nameOf");
    var events = rows("Events").map(eventOut).sort(function(a, b) {
      return a.order - b.order;
    });
    var att = {}, leader = {};
    rows("Going").forEach(function(g) {
      var d = String(g.key).split("@")[1];
      if (!d || d < today) return;
      var a = att[g.key] || (att[g.key] = { n: 0, names: [], mine: false });
      if (String(g.userId) === myId) a.mine = true;
      else {
        a.n++;
        if (a.names.length < 6) a.names.push(first(nameOf(g.userId)) || "?");
      }
      if (isLeader) {
        var p = byId[String(g.userId)];
        (leader[g.key] || (leader[g.key] = [])).push({ id: String(g.userId), name: p ? p.name : "?", phone: p ? String(p.phone) : "", username: p ? String(p.username) : "", present: String(g.present) === "1" });
      }
    });
    var weekAgo = now - 7 * 864e5, lit = 0, needs = [];
    rows("Needs").forEach(function(n) {
      var pr = parseJ(n.prayers, []), mine = String(n.userId) === myId, created = Number(n.created) || 0;
      pr.forEach(function(p) {
        if (p[1] > weekAgo) lit++;
      });
      if (n.status === "hidden") return;
      if (n.vis === "team" && !mine && !isPrayer) return;
      if (!mine && now - created > 60 * 864e5) return;
      needs.push({
        id: String(n.id),
        text: n.text,
        who: n.vis === "anon" ? "" : first(nameOf(n.userId)),
        vis: n.vis,
        n: pr.length,
        prayed: pr.some(function(p) {
          return String(p[0]) === myId;
        }),
        mine,
        answered: n.status === "answered",
        created
      });
    });
    needs.sort(function(a, b) {
      return b.created - a.created;
    });
    lit += quietLit(now);
    var tests = [], myTests = [];
    rows("Tests").forEach(function(t) {
      var mine = String(t.userId) === myId;
      if (mine) myTests.push({ id: String(t.id), text: t.text, sign: t.sign, status: t.status });
      if (t.status === "approved") tests.push({ id: String(t.id), text: t.text, who: t.sign === "anon" ? "" : first(nameOf(t.userId)), created: Number(t.created) || 0 });
    });
    tests.sort(function(a, b) {
      return b.created - a.created;
    });
    var ads = [], myAds = [];
    rows("Ads").forEach(function(a) {
      var mine = String(a.userId) === myId, created = Number(a.created) || 0, fresh = now - created < 30 * 864e5;
      if (mine && a.status !== "archived") myAds.push({ id: String(a.id), type: a.type, text: a.text, area: a.area, status: fresh ? a.status : "expired" });
      if (a.status === "active" && fresh && !mine) {
        var p = byId[String(a.userId)];
        ads.push({ id: String(a.id), type: a.type, text: a.text, area: a.area, who: first(p && p.name), username: p ? String(p.username) : "", uid: String(a.userId), created });
      }
    });
    ads.sort(function(a, b) {
      return b.created - a.created;
    });
    var D = {
      me: { id: myId, name: u.name, role, phone: String(u.phone) },
      settings: settingsAll(),
      events,
      att,
      needs,
      lit,
      tests: tests.slice(0, 60),
      myTests,
      ads: ads.slice(0, 80),
      myAds,
      personal: parseJ(u.personal, {}),
      leader: isLeader ? leader : null,
      calls: isLeader ? callLinks() : null,
      admin: null,
      today
    };
    D.rooms = roomsList(myId, today);
    D.verses = versesMap();
    D.sermons = sermonsOut();
    D.way = wayBuild(users, myId);
    D.bingo = bingoOut(myId);
    if (isAdmin) {
      var pendingTests = [], pendingAds = [], activeNeeds = [];
      rows("Tests").forEach(function(t) {
        if (t.status === "pending") pendingTests.push({ id: String(t.id), text: t.text, sign: t.sign, who: nameOf(t.userId), created: Number(t.created) || 0 });
      });
      rows("Ads").forEach(function(a) {
        if (a.status === "pending") pendingAds.push({ id: String(a.id), type: a.type, text: a.text, area: a.area, who: nameOf(a.userId), created: Number(a.created) || 0 });
      });
      rows("Needs").forEach(function(n) {
        if (n.status !== "hidden" && now - (Number(n.created) || 0) < 60 * 864e5) activeNeeds.push({ id: String(n.id), text: n.text, vis: n.vis, who: nameOf(n.userId), created: Number(n.created) || 0 });
      });
      var reqs = rows("Requests").map(function(r) {
        var p = byId[String(r.userId)];
        return { id: String(r.id), kind: r.kind, topic: r.topic, contact: r.contact, status: r.status, created: Number(r.created) || 0, who: p ? p.name : "?", phone: p ? String(p.phone) : "", username: p ? String(p.username) : "" };
      }).sort(function(a, b) {
        return (a.status === "new" ? 0 : 1) - (b.status === "new" ? 0 : 1) || b.created - a.created;
      }).slice(0, 150);
      var people = users.filter(function(x) {
        return x.status === "ok";
      }).map(function(x) {
        var pp = parseJ(x.personal, {});
        return {
          id: String(x.id),
          name: x.name,
          phone: String(x.phone),
          username: String(x.username),
          role: roleOf(x),
          created: Number(x.created) || 0,
          src: String(x.src || ""),
          skills: Object.keys(pp.skills || {}),
          serve: Object.keys(pp.serve || {}),
          verseOn: !!pp.verseOn
        };
      }).sort(function(a, b) {
        return b.created - a.created;
      });
      D.admin = {
        tests: pendingTests,
        ads: pendingAds,
        needs: activeNeeds.sort(function(a, b) {
          return b.created - a.created;
        }).slice(0, 80),
        requests: reqs,
        users: people,
        stats: { users: people.length, week: lit, newRequests: reqs.filter(function(r) {
          return r.status === "new";
        }).length }
      };
    }
    return D;
  }
  __name(buildD, "buildD");
  var ACTIONS = {
    load: /* @__PURE__ */ __name(function() {
    }, "load"),
    personal: /* @__PURE__ */ __name(function(u, b) {
      var p = b.personal && typeof b.personal === "object" ? b.personal : {};
      var s = JSON.stringify(p);
      if (s.length > 45e3) throw new Error("\u0417\u0430\u0431\u0430\u0433\u0430\u0442\u043E \u043D\u043E\u0442\u0430\u0442\u043E\u043A \u0434\u043B\u044F \u0437\u0431\u0435\u0440\u0435\u0436\u0435\u043D\u043D\u044F. \u0412\u0438\u0434\u0430\u043B\u0456\u0442\u044C \u0447\u0430\u0441\u0442\u0438\u043D\u0443 \u0441\u0442\u0430\u0440\u0438\u0445");
      u.personal = s;
      u.lang = p.lang === "ru" || p.lang === "en" ? p.lang : "uk";
      u.seen = String(Date.now());
      setRow("Users", u);
      return { light: { ok: true } };
    }, "personal"),
    profile: /* @__PURE__ */ __name(function(u, b) {
      u.name = needText(b.name, 60, "\u0406\u043C\u2019\u044F").replace(/\s+/g, " ");
      setRow("Users", u);
    }, "profile"),
    going: /* @__PURE__ */ __name(function(u, b) {
      var x = eventByKey(b.key);
      if (!x || !occursOn(x.ev, x.date)) throw new Error("\u0422\u0430\u043A\u043E\u0457 \u0437\u0443\u0441\u0442\u0440\u0456\u0447\u0456 \u043D\u0435\u043C\u0430\u0454 \u0432 \u0440\u043E\u0437\u043A\u043B\u0430\u0434\u0456");
      var mine = rows("Going").filter(function(g) {
        return g.key === b.key && String(g.userId) === String(u.id);
      });
      if (b.on && !mine.length) addRow("Going", { key: b.key, userId: u.id, at: Date.now(), present: "", reminded: "" });
      if (!b.on && mine.length) delRows("Going", mine);
    }, "going"),
    pray: /* @__PURE__ */ __name(function(u, b) {
      var n = findBy("Needs", b.id);
      if (!n) throw new Error("\u041F\u043E\u0442\u0440\u0435\u0431\u0443 \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E");
      var pr = parseJ(n.prayers, []).filter(function(p) {
        return String(p[0]) !== String(u.id);
      });
      if (b.on) pr.push([String(u.id), Date.now()]);
      n.prayers = JSON.stringify(pr);
      setRow("Needs", n);
    }, "pray"),
    needNew: /* @__PURE__ */ __name(function(u, b) {
      var vis = ["all", "anon", "team"].indexOf(b.vis) >= 0 ? b.vis : "all";
      var text = needText(b.text, 500, "\u041F\u0440\u043E \u0449\u043E \u043C\u043E\u043B\u0438\u0442\u0438\u0441\u044F");
      addRow("Needs", { id: newId(), userId: u.id, text, vis, status: "active", created: Date.now(), prayers: "[]" });
      notifyRoles(["prayer", "minister"], "\u{1F64F} \u041D\u043E\u0432\u0430 \u043C\u043E\u043B\u0438\u0442\u043E\u0432\u043D\u0430 \u043F\u043E\u0442\u0440\u0435\u0431\u0430" + (vis === "anon" ? " (\u0430\u043D\u043E\u043D\u0456\u043C\u043D\u043E)" : " \u0432\u0456\u0434 " + u.name) + ":\n\n" + text);
    }, "needNew"),
    prayQuiet: /* @__PURE__ */ __name(function(u, b) {
      var k = Math.max(0, Math.min(10, Math.floor(Number(b.count) || 0))), day = kyivDate(), c = CacheService.getScriptCache(), ck = "ql:" + u.id + ":" + day;
      var used = Number(c.get(ck)) || 0;
      k = Math.min(k, 30 - used);
      if (k > 0) {
        c.put(ck, String(used + k), 86400);
        var props = PropertiesService.getScriptProperties(), pk = "qlit:" + day;
        props.setProperty(pk, String((Number(props.getProperty(pk)) || 0) + k));
        var old = "qlit:" + kyivDate(new Date(Date.now() - 14 * 864e5));
        if (props.getProperty(old)) props.deleteProperty(old);
      }
      return { light: { ok: true, added: Math.max(0, k) } };
    }, "prayQuiet"),
    needAnswered: /* @__PURE__ */ __name(function(u, b) {
      var n = findBy("Needs", b.id);
      if (!n || String(n.userId) !== String(u.id)) throw new Error("\u041F\u043E\u0442\u0440\u0435\u0431\u0443 \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E");
      var was = n.status === "answered";
      n.status = "answered";
      setRow("Needs", n);
      if (!was) answeredNotify(n);
    }, "needAnswered"),
    needDel: /* @__PURE__ */ __name(function(u, b) {
      var n = findBy("Needs", b.id);
      if (!n || String(n.userId) !== String(u.id) && u.role !== "admin") throw new Error("\u041F\u043E\u0442\u0440\u0435\u0431\u0443 \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E");
      delRows("Needs", [n]);
    }, "needDel"),
    testNew: /* @__PURE__ */ __name(function(u, b) {
      if (!b.consent) throw new Error("\u041F\u043E\u0442\u0440\u0456\u0431\u043D\u0430 \u0437\u0433\u043E\u0434\u0430 \u043D\u0430 \u043F\u0443\u0431\u043B\u0456\u043A\u0430\u0446\u0456\u044E");
      var text = needText(b.text, 1500, "\u0429\u043E \u0437\u0440\u043E\u0431\u0438\u0432 \u0411\u043E\u0433");
      addRow("Tests", { id: newId(), userId: u.id, text, sign: b.sign === "anon" ? "anon" : "name", status: "pending", created: Date.now(), needId: txt(b.needId, 20) });
      if (b.needId) {
        var n = findBy("Needs", b.needId);
        if (n && String(n.userId) === String(u.id) && n.status !== "answered") {
          n.status = "answered";
          setRow("Needs", n);
          answeredNotify(n);
        }
      }
      notifyRoles(["admin"], "\u2728 \u041D\u043E\u0432\u0435 \u0441\u0432\u0456\u0434\u0447\u0435\u043D\u043D\u044F \u043D\u0430 \u043C\u043E\u0434\u0435\u0440\u0430\u0446\u0456\u044E \u0432\u0456\u0434 " + u.name + ". \u0412\u0456\u0434\u043A\u0440\u0438\u0439\u0442\u0435 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043E\u043A \u2192 \u0429\u0435 \u2192 \u0410\u0434\u043C\u0456\u043D\u043A\u0430 \u2192 \u041C\u043E\u0434\u0435\u0440\u0430\u0446\u0456\u044F.");
    }, "testNew"),
    testDel: /* @__PURE__ */ __name(function(u, b) {
      var t = findBy("Tests", b.id);
      if (!t || String(t.userId) !== String(u.id) && u.role !== "admin") throw new Error("\u0421\u0432\u0456\u0434\u0447\u0435\u043D\u043D\u044F \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E");
      delRows("Tests", [t]);
    }, "testDel"),
    adNew: /* @__PURE__ */ __name(function(u, b) {
      var type = ["give", "need", "sell", "seek"].indexOf(b.type) >= 0 ? b.type : "give";
      addRow("Ads", { id: newId(), userId: u.id, type, text: needText(b.text, 400, "\u0429\u043E \u0441\u0430\u043C\u0435"), area: txt(b.area, 40), status: u.role === "admin" ? "active" : "pending", created: Date.now() });
      if (u.role !== "admin") notifyRoles(["admin"], "\u{1F4CC} \u041D\u043E\u0432\u0435 \u043E\u0433\u043E\u043B\u043E\u0448\u0435\u043D\u043D\u044F \u043D\u0430 \u043C\u043E\u0434\u0435\u0440\u0430\u0446\u0456\u044E \u0432\u0456\u0434 " + u.name + ".");
    }, "adNew"),
    adDel: /* @__PURE__ */ __name(function(u, b) {
      var a = findBy("Ads", b.id);
      if (!a || String(a.userId) !== String(u.id) && u.role !== "admin") throw new Error("\u041E\u0433\u043E\u043B\u043E\u0448\u0435\u043D\u043D\u044F \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E");
      delRows("Ads", [a]);
    }, "adDel"),
    request: /* @__PURE__ */ __name(function(u, b) {
      var kind = ["pastoral", "serve", "hello"].indexOf(b.kind) >= 0 ? b.kind : "pastoral";
      var topic = txt(b.topic, 200), contact = txt(b.contact, 60);
      addRow("Requests", { id: newId(), userId: u.id, kind, topic, contact, status: "new", created: Date.now() });
      var who = u.name + ", " + u.phone + (u.username ? ", @" + u.username : "");
      if (kind === "pastoral") notifyRoles(["minister", "admin"], "\u{1F54A} \u0417\u0430\u044F\u0432\u043A\u0430 \u043D\u0430 \u0440\u043E\u0437\u043C\u043E\u0432\u0443 \u0437 \u043F\u0430\u0441\u0442\u043E\u0440\u043E\u043C\n" + who + "\n\u0422\u0435\u043C\u0430: " + topic + "\n\u0417\u0432\u2019\u044F\u0437\u043E\u043A: " + contact);
      if (kind === "serve") notifyRoles(["admin"], "\u{1F64C} \u0425\u043E\u0447\u0435 \u0441\u043B\u0443\u0436\u0438\u0442\u0438: " + who + "\n\u041A\u043E\u043C\u0430\u043D\u0434\u0430: " + topic);
      if (kind === "hello") notifyRoles(["minister", "admin"], "\u{1F44B} \u041D\u043E\u0432\u0435\u043D\u044C\u043A\u0438\u0439 \u0445\u043E\u0447\u0435 \u043F\u043E\u0437\u043D\u0430\u0439\u043E\u043C\u0438\u0442\u0438\u0441\u044F: " + who);
    }, "request"),
    requestCancel: /* @__PURE__ */ __name(function(u, b) {
      var mine = rows("Requests").filter(function(r) {
        return String(r.userId) === String(u.id) && r.kind === b.kind && r.status === "new" && (!b.topic || r.topic === b.topic);
      });
      if (mine.length) delRows("Requests", mine);
    }, "requestCancel"),
    /** Пост для групи церкви: картинка, кілька рядків і кнопки. Адмін пересилає його в групу й закріплює (кнопки при пересиланні лишаються). */
    promoPost: /* @__PURE__ */ __name(function(u, b) {
      var l = b.lang === "ru" || b.lang === "en" ? b.lang : "uk", base = "https://mistosvitla.github.io/app/" + (l === "uk" ? "" : l + "/");
      var T2 = {
        uk: { cap: "<b>\u041C\u0456\u0441\u0442\u043E \u0421\u0432\u0456\u0442\u043B\u0430 \u0442\u0435\u043F\u0435\u0440 \u0443 Telegram</b> \u2728\n\n\u0420\u043E\u0437\u043A\u043B\u0430\u0434 \u0437\u0443\u0441\u0442\u0440\u0456\u0447\u0435\u0439, \u0411\u0456\u0431\u043B\u0456\u044F \u0437 \u043F\u043B\u0430\u043D\u043E\u043C \u0447\u0438\u0442\u0430\u043D\u043D\u044F, \u043C\u043E\u043B\u0438\u0442\u0432\u0430 \u0440\u0430\u0437\u043E\u043C \u0456 \u0431\u0456\u043D\u0433\u043E \u0434\u043E\u0431\u0440\u0438\u0445 \u0441\u043F\u0440\u0430\u0432 \u2014 \u0443\u0441\u0435 \u0432 \u043E\u0434\u043D\u043E\u043C\u0443 \u043C\u0456\u0441\u0446\u0456.\n\n\u0412\u0456\u0434\u043A\u0440\u0438\u0432\u0430\u0454\u0442\u044C\u0441\u044F \u0432 \u043E\u0434\u0438\u043D \u0434\u043E\u0442\u0438\u043A, \u043D\u0456\u0447\u043E\u0433\u043E \u0432\u0441\u0442\u0430\u043D\u043E\u0432\u043B\u044E\u0432\u0430\u0442\u0438 \u043D\u0435 \u0442\u0440\u0435\u0431\u0430 \u{1F447}", open: "\u2728 \u0412\u0456\u0434\u043A\u0440\u0438\u0442\u0438 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043E\u043A", share: "\u{1F49B} \u041F\u043E\u0434\u0456\u043B\u0438\u0442\u0438\u0441\u044F \u0437 \u0434\u0440\u0443\u0433\u043E\u043C", st: "\u0417\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043E\u043A \u043D\u0430\u0448\u043E\u0457 \u0446\u0435\u0440\u043A\u0432\u0438 \xAB\u041C\u0456\u0441\u0442\u043E \u0421\u0432\u0456\u0442\u043B\u0430\xBB \u0432 Telegram \u{1F447}" },
        ru: { cap: "<b>\u041C\u0456\u0441\u0442\u043E \u0421\u0432\u0456\u0442\u043B\u0430 \u0442\u0435\u043F\u0435\u0440\u044C \u0432 Telegram</b> \u2728\n\n\u0420\u0430\u0441\u043F\u0438\u0441\u0430\u043D\u0438\u0435 \u0432\u0441\u0442\u0440\u0435\u0447, \u0411\u0438\u0431\u043B\u0438\u044F \u0441 \u043F\u043B\u0430\u043D\u043E\u043C \u0447\u0442\u0435\u043D\u0438\u044F, \u043C\u043E\u043B\u0438\u0442\u0432\u0430 \u0432\u043C\u0435\u0441\u0442\u0435 \u0438 \u0431\u0438\u043D\u0433\u043E \u0434\u043E\u0431\u0440\u044B\u0445 \u0434\u0435\u043B \u2014 \u0432\u0441\u0451 \u0432 \u043E\u0434\u043D\u043E\u043C \u043C\u0435\u0441\u0442\u0435.\n\n\u041E\u0442\u043A\u0440\u044B\u0432\u0430\u0435\u0442\u0441\u044F \u0432 \u043E\u0434\u043D\u043E \u043A\u0430\u0441\u0430\u043D\u0438\u0435, \u043D\u0438\u0447\u0435\u0433\u043E \u0443\u0441\u0442\u0430\u043D\u0430\u0432\u043B\u0438\u0432\u0430\u0442\u044C \u043D\u0435 \u043D\u0443\u0436\u043D\u043E \u{1F447}", open: "\u2728 \u041E\u0442\u043A\u0440\u044B\u0442\u044C \u043F\u0440\u0438\u043B\u043E\u0436\u0435\u043D\u0438\u0435", share: "\u{1F49B} \u041F\u043E\u0434\u0435\u043B\u0438\u0442\u044C\u0441\u044F \u0441 \u0434\u0440\u0443\u0433\u043E\u043C", st: "\u041F\u0440\u0438\u043B\u043E\u0436\u0435\u043D\u0438\u0435 \u043D\u0430\u0448\u0435\u0439 \u0446\u0435\u0440\u043A\u0432\u0438 \xAB\u041C\u0456\u0441\u0442\u043E \u0421\u0432\u0456\u0442\u043B\u0430\xBB \u0432 Telegram \u{1F447}" },
        en: { cap: "<b>Misto Svitla is now in Telegram</b> \u2728\n\nMeeting times, a Bible reading plan, praying together and a good deeds bingo \u2014 all in one place.\n\nOpens in one tap, nothing to install \u{1F447}", open: "\u2728 Open the app", share: "\u{1F49B} Share with a friend", st: "Our church app \xABMisto Svitla\xBB in Telegram \u{1F447}" }
      }[l];
      var kb = { inline_keyboard: [[{ text: T2.open, url: "https://t.me/" + botName() + "?startapp=src_group" }], [{ text: T2.share, url: "https://t.me/share/url?url=" + encodeURIComponent(base) + "&text=" + encodeURIComponent(T2.st) }]] };
      var r = tgCall("sendPhoto", { chat_id: String(u.id), photo: base + "og.jpg", caption: T2.cap, parse_mode: "HTML", reply_markup: kb });
      if (!r || !r.ok) throw new Error("Telegram \u043D\u0435 \u043F\u0440\u0438\u0439\u043D\u044F\u0432 \u043F\u043E\u0441\u0442");
      return { light: { ok: true } };
    }, "promoPost"),
    sendImage: /* @__PURE__ */ __name(function(u, b) {
      var m = String(b.img || "").match(/^data:image\/(png|jpeg);base64,(.+)$/);
      if (!m) throw new Error("\u041D\u0435 \u0432\u0434\u0430\u043B\u043E\u0441\u044F \u043F\u0456\u0434\u0433\u043E\u0442\u0443\u0432\u0430\u0442\u0438 \u043A\u0430\u0440\u0442\u0438\u043D\u043A\u0443");
      var blob = Utilities.newBlob(Utilities.base64Decode(m[2]), "image/" + m[1], "verse." + (m[1] === "png" ? "png" : "jpg"));
      var r = UrlFetchApp.fetch("https://api.telegram.org/bot" + prop("BOT_TOKEN") + "/sendPhoto", { method: "post", payload: { chat_id: String(u.id), photo: blob, caption: txt(b.caption, 900) }, muteHttpExceptions: true });
      if (r.getResponseCode() !== 200) throw new Error("Telegram \u043D\u0435 \u043F\u0440\u0438\u0439\u043D\u044F\u0432 \u043A\u0430\u0440\u0442\u0438\u043D\u043A\u0443");
      return { light: { ok: true } };
    }, "sendImage"),
    presence: /* @__PURE__ */ __name(function(u, b) {
      var g = rows("Going").filter(function(x) {
        return x.key === b.key && String(x.userId) === String(b.userId);
      })[0];
      if (!g) throw new Error("\u041B\u044E\u0434\u0438\u043D\u0443 \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E \u0443 \u0441\u043F\u0438\u0441\u043A\u0443");
      g.present = b.on ? "1" : "";
      setRow("Going", g);
    }, "presence"),
    eventSave: /* @__PURE__ */ __name(function(u, b) {
      var e = b.event || {}, id = txt(e.id, 30) || "e" + newId();
      var type = e.type === "dates" ? "dates" : "weekly";
      var time = txt(e.time, 5);
      if (!/^([01]\d|2[0-3]):[0-5]\d$/.test(time)) throw new Error("\u0412\u043A\u0430\u0436\u0456\u0442\u044C \u0447\u0430\u0441 \u0443 \u0444\u043E\u0440\u043C\u0430\u0442\u0456 18:00");
      var dow = (e.dow || []).map(Number).filter(function(d2) {
        return d2 >= 0 && d2 <= 6;
      });
      var dates = (e.dates || []).map(function(d2) {
        return txt(d2, 10);
      }).filter(function(d2) {
        return /^\d{4}-\d{2}-\d{2}$/.test(d2);
      });
      if (type === "weekly" && !dow.length) throw new Error("\u041E\u0431\u0435\u0440\u0456\u0442\u044C \u0445\u043E\u0447\u0430 \u0431 \u043E\u0434\u0438\u043D \u0434\u0435\u043D\u044C \u0442\u0438\u0436\u043D\u044F");
      if (type === "dates" && !dates.length) throw new Error("\u0414\u043E\u0434\u0430\u0439\u0442\u0435 \u0445\u043E\u0447\u0430 \u0431 \u043E\u0434\u043D\u0443 \u0434\u0430\u0442\u0443");
      var o = findBy("Events", id) || { _new: true, order: String(rows("Events").length + 1) };
      o.id = id;
      o.type = type;
      o.dow = dow.join(",");
      o.dates = dates.join(",");
      o.time = time;
      o.kind = KINDS.indexOf(e.kind) >= 0 ? e.kind : "sunday";
      var t = e.title || {}, w = e.who || {}, p = e.where || {}, d = e.desc || {};
      o.title_uk = needText(t.uk, 80, "\u041D\u0430\u0437\u0432\u0430");
      o.title_ru = txt(t.ru, 80) || o.title_uk;
      o.who_uk = txt(w.uk, 80);
      o.who_ru = txt(w.ru, 80) || o.who_uk;
      o.where_uk = txt(p.uk, 120);
      o.where_ru = txt(p.ru, 120) || o.where_uk;
      o.desc_uk = txt(d.uk, 600);
      o.desc_ru = txt(d.ru, 600) || o.desc_uk;
      o.link = /^https?:\/\//.test(txt(e.link)) ? txt(e.link, 300) : "";
      o.active = e.active === false ? "0" : "1";
      if (o._new) addRow("Events", o);
      else setRow("Events", o);
      return { flash: { saved: id } };
    }, "eventSave"),
    verseAdd: /* @__PURE__ */ __name(function(u, b) {
      var n = Number(b.card), list = (b.verses || []).slice(0, 20), now = Date.now(), have = rows("CardVerses").filter(function(r) {
        return Number(r.card) === n;
      }).length;
      if (!(n >= 1 && n <= 60)) throw new Error("\u041D\u0435\u0432\u0456\u0434\u043E\u043C\u0430 \u043A\u0430\u0440\u0442\u043A\u0430");
      if (!list.length) throw new Error("\u0414\u043E\u0434\u0430\u0439\u0442\u0435 \u0445\u043E\u0447\u0430 \u0431 \u043E\u0434\u0438\u043D \u0432\u0456\u0440\u0448");
      if (have + list.length > 30) throw new Error("\u0414\u043E \u043A\u0430\u0440\u0442\u043A\u0438 \u043C\u043E\u0436\u043D\u0430 \u0434\u043E\u0434\u0430\u0442\u0438 \u0434\u043E 30 \u0432\u0456\u0440\u0448\u0456\u0432");
      list.forEach(function(v, i) {
        addRow("CardVerses", { id: newId(), card: String(n), ref: needText(v.ref, 40, "\u041C\u0456\u0441\u0446\u0435 \u041F\u0438\u0441\u0430\u043D\u043D\u044F"), text_uk: txt(v.uk, 900), text_ru: txt(v.ru, 900), userId: String(u.id), who: first(u.name), created: String(now + i) });
      });
    }, "verseAdd"),
    verseDel: /* @__PURE__ */ __name(function(u, b) {
      var r = findBy("CardVerses", b.id);
      if (!r) throw new Error("\u0412\u0456\u0440\u0448 \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E");
      delRows("CardVerses", [r]);
    }, "verseDel"),
    sermonSave: /* @__PURE__ */ __name(function(u, b) {
      var s = b.sermon || {}, id = txt(s.id, 30) || "s" + newId();
      var date = txt(s.date, 10);
      if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) throw new Error("\u0412\u043A\u0430\u0436\u0456\u0442\u044C \u0434\u0430\u0442\u0443 \u043F\u0440\u043E\u043F\u043E\u0432\u0456\u0434\u0456");
      var time = txt(s.time, 5);
      if (time && !/^([01]\d|2[0-3]):[0-5]\d$/.test(time)) throw new Error("\u0412\u043A\u0430\u0436\u0456\u0442\u044C \u0447\u0430\u0441 \u0443 \u0444\u043E\u0440\u043C\u0430\u0442\u0456 11:00");
      var o = findBy("Sermons", id) || { _new: true, created: String(Date.now()) };
      o.id = id;
      o.date = date;
      o.time = time || "11:00";
      o.title_uk = needText(s.title_uk, 120, "\u0422\u0435\u043C\u0430");
      o.title_ru = txt(s.title_ru, 120) || o.title_uk;
      o.speaker = txt(s.speaker, 80);
      o.verse = txt(s.verse, 80);
      o.ask = txt(s.ask, 600);
      o.text = txt(s.text, 8e3);
      o.video = txt(s.video, 300);
      if (o.video && !/^https:\/\/\S+$/.test(o.video)) throw new Error("\u041F\u043E\u0441\u0438\u043B\u0430\u043D\u043D\u044F \u043D\u0430 \u0432\u0456\u0434\u0435\u043E \u043C\u0430\u0454 \u043F\u043E\u0447\u0438\u043D\u0430\u0442\u0438\u0441\u044F \u0437 https://");
      o.vfrom = clockTxt(s.vfrom, "\u041F\u043E\u0447\u0430\u0442\u043E\u043A");
      o.vto = clockTxt(s.vto, "\u041A\u0456\u043D\u0435\u0446\u044C");
      if (o.vfrom && o.vto && clockSecs(o.vto) <= clockSecs(o.vfrom)) throw new Error("\u041A\u0456\u043D\u0435\u0446\u044C \u043F\u0440\u043E\u043F\u043E\u0432\u0456\u0434\u0456 \u043C\u0430\u0454 \u0431\u0443\u0442\u0438 \u043F\u0456\u0437\u043D\u0456\u0448\u0435 \u0437\u0430 \u043F\u043E\u0447\u0430\u0442\u043E\u043A");
      o.status = s.status === "published" ? "published" : "announce";
      if (o.status === "published" && !o.text) throw new Error("\u0414\u043E\u0434\u0430\u0439\u0442\u0435 \u0442\u0435\u043A\u0441\u0442 \u043F\u0456\u0434\u0441\u0443\u043C\u043A\u0443, \u0449\u043E\u0431 \u043E\u043F\u0443\u0431\u043B\u0456\u043A\u0443\u0432\u0430\u0442\u0438");
      if (o._new) addRow("Sermons", o);
      else setRow("Sermons", o);
      return { flash: { sermon: id } };
    }, "sermonSave"),
    sermonDel: /* @__PURE__ */ __name(function(u, b) {
      var r = findBy("Sermons", b.id);
      if (!r) throw new Error("\u041F\u0440\u043E\u043F\u043E\u0432\u0456\u0434\u044C \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E");
      delRows("Sermons", [r]);
    }, "sermonDel"),
    cheer: /* @__PURE__ */ __name(function(u, b) {
      var key = txt(b.key, 60), kind = b.kind === "pray" ? "pray" : "cheer", to = key.split(":")[0];
      if (!key || !to) throw new Error("\u041D\u0435\u0432\u0456\u0434\u043E\u043C\u0430 \u043F\u043E\u0434\u0456\u044F");
      if (to === String(u.id)) throw new Error("\u0421\u0435\u0431\u0435 \u043F\u0456\u0434\u0442\u0440\u0438\u043C\u0443\u0432\u0430\u0442\u0438 \u043D\u0435 \u0442\u0440\u0435\u0431\u0430, \u0442\u0438 \u0439 \u0442\u0430\u043A \u043C\u043E\u043B\u043E\u0434\u0435\u0446\u044C");
      var mine = rows("Cheers").filter(function(c) {
        return c.key === key && String(c.fromId) === String(u.id) && c.kind === kind;
      });
      if (mine.length) {
        delRows("Cheers", mine);
        return;
      }
      addRow("Cheers", { key, fromId: String(u.id), toId: to, kind, at: String(Date.now()) });
      var t = findUser(to);
      if (t) send(to, kind === "pray" ? "\u{1F64F} " + first(u.name) + " \u043C\u043E\u043B\u0438\u0442\u044C\u0441\u044F \u0437\u0430 \u0442\u0435\u0431\u0435 \u043D\u0430 \u0448\u043B\u044F\u0445\u0443 Mind DEVS." : "\u{1F525} " + first(u.name) + " \u043F\u0456\u0434\u0442\u0440\u0438\u043C\u0443\u0454 \u0442\u0435\u0431\u0435 \u043D\u0430 \u0448\u043B\u044F\u0445\u0443 Mind DEVS. \u0422\u0430\u043A \u0442\u0440\u0438\u043C\u0430\u0442\u0438!");
    }, "cheer"),
    bgSend: /* @__PURE__ */ __name(function(u, b) {
      var m = String(b.marks || "");
      if (!/^[01]{9}$/.test(m)) throw new Error("\u041D\u0435\u0432\u0456\u0434\u043E\u043C\u0430 \u043A\u0430\u0440\u0442\u043A\u0430");
      m = m.slice(0, 4) + "0" + m.slice(5);
      var wk = weekKey(), key = wk + ":" + u.id, r = rows("Bingo").filter(function(q) {
        return String(q.key) === key;
      })[0];
      if (!r) addRow("Bingo", { key, week: wk, userId: String(u.id), marks: m, at: String(Date.now()) });
      else {
        r.marks = m;
        r.at = String(Date.now());
        setRow("Bingo", r);
      }
    }, "bgSend"),
    eventDel: /* @__PURE__ */ __name(function(u, b) {
      var e = findBy("Events", b.id);
      if (!e) throw new Error("\u041F\u043E\u0434\u0456\u044E \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E");
      var gone = rows("Going").filter(function(g) {
        return String(g.key).split("@")[0] === String(e.id);
      });
      delRows("Events", [e]);
      if (gone.length) delRows("Going", gone);
    }, "eventDel"),
    settingsSave: /* @__PURE__ */ __name(function(u, b) {
      var s = b.settings || {}, all = rows("Settings"), k;
      for (k in s) {
        if (!(k in SETTINGS_DEFAULT)) continue;
        var v = txt(s[k], 3e3);
        if (k === "verseTime" && !/^([01]\d|2[0-3]):[0-5]\d$/.test(v)) throw new Error("\u0427\u0430\u0441 \u0432\u0456\u0440\u0448\u0430 \u0432\u043A\u0430\u0436\u0456\u0442\u044C \u0443 \u0444\u043E\u0440\u043C\u0430\u0442\u0456 07:30");
        if (k === "ytChannel" && v && !/^UC[\w-]{22}$/.test(v)) throw new Error("ID \u043A\u0430\u043D\u0430\u043B\u0443 YouTube \u043C\u0430\u0454 \u043F\u043E\u0447\u0438\u043D\u0430\u0442\u0438\u0441\u044F \u0437 UC \u0456 \u043C\u0430\u0442\u0438 24 \u0441\u0438\u043C\u0432\u043E\u043B\u0438");
        if (k === "monoJar" && v && !/^https:\/\/send\.monobank\.ua\//.test(v)) throw new Error("\u041F\u043E\u0441\u0438\u043B\u0430\u043D\u043D\u044F \u043D\u0430 \u0431\u0430\u043D\u043A\u0443 \u043C\u0430\u0454 \u043F\u043E\u0447\u0438\u043D\u0430\u0442\u0438\u0441\u044F \u0437 https://send.monobank.ua/");
        if (k === "cardStart" && !/^\d{4}-\d{2}-\d{2}$/.test(v)) throw new Error("\u0414\u0430\u0442\u0443 \u0441\u0442\u0430\u0440\u0442\u0443 \u043A\u0430\u0440\u0442\u043E\u043A \u0432\u043A\u0430\u0436\u0456\u0442\u044C \u044F\u043A 2026-11-09");
        var r = all.filter(function(x) {
          return x.key === k;
        })[0];
        if (r) {
          r.value = v;
          setRow("Settings", r);
        } else addRow("Settings", { key: k, value: v });
      }
    }, "settingsSave"),
    moderate: /* @__PURE__ */ __name(function(u, b) {
      var map = { test: "Tests", ad: "Ads", need: "Needs" }, name = map[b.kind];
      var o = name && findBy(name, b.id);
      if (!o) throw new Error("\u0417\u0430\u043F\u0438\u0441 \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E");
      var ok = { test: ["approved", "rejected"], ad: ["active", "rejected"], need: ["hidden", "active"] }[b.kind];
      if (ok.indexOf(b.status) < 0) throw new Error("\u041D\u0435\u0432\u0456\u0434\u043E\u043C\u0438\u0439 \u0441\u0442\u0430\u0442\u0443\u0441");
      o.status = b.status;
      setRow(name, o);
      if (b.kind === "test" && b.status === "approved") send(o.userId, "\u2728 \u0422\u0432\u043E\u0454 \u0441\u0432\u0456\u0434\u0447\u0435\u043D\u043D\u044F \u043E\u043F\u0443\u0431\u043B\u0456\u043A\u043E\u0432\u0430\u043D\u043E \u043D\u0430 \u0441\u0442\u0456\u043D\u0456 \u0432 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043A\u0443. \u0414\u044F\u043A\u0443\u0454\u043C\u043E, \u0449\u043E \u043F\u043E\u0434\u0456\u043B\u0438\u0432\u0441\u044F!");
      if (b.kind === "ad" && b.status === "active") send(o.userId, "\u{1F4CC} \u0422\u0432\u043E\u0454 \u043E\u0433\u043E\u043B\u043E\u0448\u0435\u043D\u043D\u044F \u043E\u043F\u0443\u0431\u043B\u0456\u043A\u043E\u0432\u0430\u043D\u043E. \u0412\u043E\u043D\u043E \u0431\u0443\u0434\u0435 \u0430\u043A\u0442\u0438\u0432\u043D\u0435 30 \u0434\u043D\u0456\u0432.");
    }, "moderate"),
    role: /* @__PURE__ */ __name(function(u, b) {
      var x = findUser(b.userId);
      if (!x) throw new Error("\u041B\u044E\u0434\u0438\u043D\u0443 \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E");
      if (ROLES.indexOf(b.role) < 0) throw new Error("\u041D\u0435\u0432\u0456\u0434\u043E\u043C\u0430 \u0440\u043E\u043B\u044C");
      x.role = b.role;
      setRow("Users", x);
    }, "role"),
    roleInvite: /* @__PURE__ */ __name(function(u, b) {
      if (INVITE_ROLES.indexOf(b.role) < 0) throw new Error("\u041D\u0435\u0432\u0456\u0434\u043E\u043C\u0430 \u0440\u043E\u043B\u044C");
      var k = "INV_" + b.role, code = prop(k);
      if (!code || b.reset) {
        code = newId().toLowerCase();
        PropertiesService.getScriptProperties().setProperty(k, code);
      }
      return { light: { role: b.role, link: "https://t.me/" + botName() + "?start=r_" + b.role + "_" + code } };
    }, "roleInvite"),
    requestDone: /* @__PURE__ */ __name(function(u, b) {
      var r = findBy("Requests", b.id);
      if (!r) throw new Error("\u0417\u0430\u044F\u0432\u043A\u0443 \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E");
      r.status = r.status === "done" ? "new" : "done";
      setRow("Requests", r);
    }, "requestDone"),
    broadcast: /* @__PURE__ */ __name(function(u, b) {
      var text = needText(b.text, 3500, "\u0422\u0435\u043A\u0441\u0442 \u0440\u043E\u0437\u0441\u0438\u043B\u043A\u0438");
      var to = rows("Users").filter(function(x) {
        return x.status === "ok";
      });
      var n = sendMany(to.map(function(x) {
        return { chat_id: String(x.id), text, reply_markup: appButton(T[langOf(x)].open) };
      }));
      return { flash: { sent: n } };
    }, "broadcast")
  };
  var ROOM_STAGES = ["welcome", "worship", "card", "talk", "prayer", "step"];
  var ROOM_TYPES = ["msg", "pray", "step", "hand", "comment"];
  var ROOM_REACTS = ["amen", "heart", "fire", "light"];
  function roomRow(key) {
    return rows("Rooms").filter(function(r) {
      return String(r.key) === String(key);
    })[0] || null;
  }
  __name(roomRow, "roomRow");
  function roomCache() {
    return CacheService.getScriptCache();
  }
  __name(roomCache, "roomCache");
  function roomBuild(key) {
    var r = roomRow(key);
    if (!r) return null;
    var x = eventByKey(key), byId = {};
    rows("Users").forEach(function(p) {
      byId[String(p.id)] = p;
    });
    var nm = /* @__PURE__ */ __name(function(id) {
      var p = byId[String(id)];
      return p ? first(p.name) : "?";
    }, "nm");
    var feed = rows("RoomFeed").filter(function(f) {
      return String(f.key) === String(key);
    }).map(function(f) {
      return { id: String(f.id), t: f.type, u: String(f.userId), n: nm(f.userId), x: String(f.text), at: Number(f.at) || 0, e: parseJ(f.extra, null) };
    }).sort(function(a, b) {
      return a.at - b.at;
    });
    var joined = {};
    feed.forEach(function(f) {
      if (f.t === "join") joined[f.u] = f.n;
    });
    return {
      key: String(key),
      status: String(r.status),
      card: Number(r.card) || 1,
      link: String(r.link || ""),
      stage: String(r.stage || "welcome"),
      pin: String(r.pin || ""),
      leaderId: String(r.leaderId),
      leader: nm(r.leaderId),
      opened: Number(r.opened) || 0,
      closed: Number(r.closed) || 0,
      reacts: parseJ(r.reacts, {}),
      summary: parseJ(r.summary, null),
      hands: parseJ(r.hands, []),
      title: x ? x.ev.title : { uk: "HeavenOS", ru: "HeavenOS" },
      who: x ? x.ev.who : { uk: "", ru: "" },
      time: x ? x.ev.time : "",
      date: x ? x.date : "",
      joined,
      feed: feed.filter(function(f) {
        return f.t !== "join";
      }).slice(-150)
    };
  }
  __name(roomBuild, "roomBuild");
  function roomState(key) {
    var c = roomCache(), s = c.get("R:" + key);
    if (s) return parseJ(s, null);
    var st = roomBuild(key);
    if (st) roomPut(st);
    return st;
  }
  __name(roomState, "roomState");
  function roomPut(st) {
    try {
      roomCache().put("R:" + st.key, JSON.stringify(st), 1800);
    } catch (e) {
      roomCache().remove && roomCache().remove("R:" + st.key);
    }
  }
  __name(roomPut, "roomPut");
  function roomOnline(st, uid) {
    var c = roomCache(), now = Date.now(), ids = Object.keys(st.joined || {});
    if (uid) c.put("P:" + st.key + ":" + uid, String(now), 60);
    var got = c.getAll ? c.getAll(ids.map(function(i) {
      return "P:" + st.key + ":" + i;
    })) : null, on = [];
    ids.forEach(function(i) {
      var v = got ? got["P:" + st.key + ":" + i] : c.get("P:" + st.key + ":" + i);
      if (v && now - Number(v) < 45e3) on.push(st.joined[i]);
    });
    return on;
  }
  __name(roomOnline, "roomOnline");
  function roomView(u, key) {
    var st = roomState(key);
    if (!st) return { room: null };
    var uid = String(u.id), isLeader = has(u.role, ["leader", "minister", "admin"]);
    var on = st.status === "live" ? roomOnline(st, st.joined[uid] ? uid : "") : [];
    var feed = st.feed.map(function(f) {
      var o = { id: f.id, t: f.t, n: f.n, x: f.x, at: f.at, mine: f.u === uid };
      if (f.t === "pray") {
        var pr = f.e && f.e.p || [];
        o.c = pr.length;
        o.prayed = pr.indexOf(uid) >= 0;
      }
      return o;
    });
    return { room: {
      key: st.key,
      status: st.status,
      card: st.card,
      link: st.link,
      stage: st.stage,
      pin: st.pin,
      leader: st.leader,
      mineLeader: st.leaderId === uid,
      reacts: st.reacts,
      summary: st.summary,
      title: st.title,
      who: st.who,
      time: st.time,
      date: st.date,
      opened: st.opened,
      closed: st.closed,
      joined: !!st.joined[uid],
      online: on,
      onlineN: on.length,
      joinedN: Object.keys(st.joined).length,
      hands: isLeader ? st.hands.map(function(h) {
        return { id: h, n: st.joined[h] || "?" };
      }) : [],
      handUp: st.hands.indexOf(uid) >= 0,
      feed,
      canLead: isLeader
    } };
  }
  __name(roomView, "roomView");
  function roomsList(myId, today) {
    var lim = Utilities.formatDate(new Date(Date.now() - 35 * 864e5), TZ, "yyyy-MM-dd"), out2 = [];
    rows("Rooms").forEach(function(r) {
      var d = String(r.key).split("@")[1];
      if (!d || d < lim) return;
      var x = eventByKey(r.key), sm = parseJ(r.summary, null);
      var st = roomCache().get("R:" + r.key), joined = 0, mine = false;
      if (st) {
        var o = parseJ(st, {});
        joined = Object.keys(o.joined || {}).length;
        mine = !!(o.joined || {})[myId];
      }
      out2.push({
        key: String(r.key),
        status: String(r.status),
        card: Number(r.card) || 1,
        date: d,
        title: x ? x.ev.title : null,
        who: x ? x.ev.who : null,
        time: x ? x.ev.time : "",
        joinedN: sm ? sm.online : joined,
        mine,
        summary: sm
      });
    });
    return out2.sort(function(a, b) {
      return a.date < b.date ? 1 : -1;
    });
  }
  __name(roomsList, "roomsList");
  function roomLive(key) {
    var st = roomState(key);
    if (!st) throw new Error("\u041A\u0456\u043C\u043D\u0430\u0442\u0443 \u0449\u0435 \u043D\u0435 \u0432\u0456\u0434\u043A\u0440\u0438\u0442\u043E");
    return st;
  }
  __name(roomLive, "roomLive");
  function roomAdd(st, u, type, text, extra) {
    var id = "f" + newId(), at = Date.now();
    addRow("RoomFeed", { id, key: st.key, userId: u.id, type, text, at, extra: extra ? JSON.stringify(extra) : "" });
    var item = { id, t: type, u: String(u.id), n: first(u.name), x: text, at, e: extra || null };
    if (type === "join") st.joined[String(u.id)] = first(u.name);
    else {
      st.feed.push(item);
      if (st.feed.length > 150) st.feed = st.feed.slice(-150);
    }
    return item;
  }
  __name(roomAdd, "roomAdd");
  function roomSaveRow(st, patch) {
    var r = roomRow(st.key);
    if (!r) return;
    for (var k in patch) r[k] = patch[k];
    setRow("Rooms", r);
  }
  __name(roomSaveRow, "roomSaveRow");
  function roomSlow(u) {
    var c = roomCache(), k = "S:" + u.id, last = Number(c.get(k) || 0), now = Date.now();
    if (now - last < 2500) throw new Error("\u0422\u0440\u043E\u0445\u0438 \u043F\u043E\u0432\u0456\u043B\u044C\u043D\u0456\u0448\u0435, \u0431\u0443\u0434\u044C \u043B\u0430\u0441\u043A\u0430");
    c.put(k, String(now), 30);
  }
  __name(roomSlow, "roomSlow");
  ACTIONS.roleInvite.admin = true;
  ACTIONS.promoPost.admin = true;
  function callOf(evId) {
    return prop("call:" + evId);
  }
  __name(callOf, "callOf");
  function callSave(evId, link) {
    PropertiesService.getScriptProperties().setProperty("call:" + evId, link);
  }
  __name(callSave, "callSave");
  function callLinks() {
    var o = {};
    rows("Events").forEach(function(e) {
      if (e.kind === "heaven") {
        var l = callOf(String(e.id));
        if (l) o[String(e.id)] = l;
      }
    });
    return o;
  }
  __name(callLinks, "callLinks");
  ACTIONS.roomOpen = function(u, b) {
    var x = eventByKey(b.key);
    if (!x || x.ev.kind !== "heaven" || !occursOn(x.ev, x.date)) throw new Error("\u041E\u0431\u0435\u0440\u0456\u0442\u044C \u0437\u0443\u0441\u0442\u0440\u0456\u0447 HeavenOS \u0437 \u0440\u043E\u0437\u043A\u043B\u0430\u0434\u0443");
    var card = Math.max(1, Math.min(36, Number(b.card) || 1));
    var link = /^https?:\/\//.test(txt(b.link)) ? txt(b.link, 300) : "";
    if (link) callSave(x.ev.id, link);
    else link = callOf(x.ev.id);
    var r = roomRow(b.key), now = Date.now(), first_ = !r;
    if (!r) addRow("Rooms", { key: b.key, status: "live", card, link, stage: "welcome", pin: "", leaderId: u.id, opened: now, closed: "", reacts: "{}", summary: "", hands: "[]" });
    else {
      r.status = "live";
      r.card = card;
      r.link = link;
      r.leaderId = u.id;
      if (!r.opened) r.opened = now;
      r.closed = "";
      r.summary = "";
      setRow("Rooms", r);
    }
    _cache = {};
    var st = roomBuild(b.key);
    if (!st.joined[String(u.id)]) roomAdd(st, u, "join", "");
    roomPut(st);
    if (first_ && b.notify !== false) roomNotify(b.key, x, u);
    return { flash: { room: b.key } };
  };
  ACTIONS.roomOpen.leader = true;
  function roomNotify(key, x, u) {
    var ids = {}, lim = Date.now() - 60 * 864e5;
    rows("Going").forEach(function(g) {
      if (g.key === key) ids[String(g.userId)] = 1;
    });
    rows("RoomFeed").forEach(function(f) {
      if (f.type === "join" && String(f.key).split("@")[0] === x.ev.id && Number(f.at) > lim) ids[String(f.userId)] = 1;
    });
    delete ids[String(u.id)];
    var list = rows("Users").filter(function(p) {
      return p.status === "ok" && ids[String(p.id)];
    }).map(function(p) {
      var t = T[langOf(p)];
      return { chat_id: String(p.id), text: t.roomLive, reply_markup: appButton(t.join, prop("APP_URL") + "#room=" + encodeURIComponent(key)) };
    });
    if (list.length) sendMany(list);
  }
  __name(roomNotify, "roomNotify");
  ACTIONS.roomJoin = function(u, b) {
    var st = roomLive(b.key);
    if (!st.joined[String(u.id)]) {
      roomAdd(st, u, "join", "");
      roomPut(st);
    }
    return { light: roomView(u, b.key) };
  };
  ACTIONS.roomPost = function(u, b) {
    var st = roomLive(b.key), type = ROOM_TYPES.indexOf(b.type) >= 0 ? b.type : "msg";
    if (st.status !== "live" && type !== "comment") throw new Error("\u0417\u0443\u0441\u0442\u0440\u0456\u0447 \u0437\u0430\u0432\u0435\u0440\u0448\u0435\u043D\u043E. \u041C\u043E\u0436\u043D\u0430 \u0437\u0430\u043B\u0438\u0448\u0438\u0442\u0438 \u043A\u043E\u043C\u0435\u043D\u0442\u0430\u0440");
    roomSlow(u);
    if (!st.joined[String(u.id)]) roomAdd(st, u, "join", "");
    if (type === "hand") {
      if (st.hands.indexOf(String(u.id)) < 0) st.hands.push(String(u.id));
      roomSaveRow(st, { hands: JSON.stringify(st.hands) });
      roomAdd(st, u, "hand", "");
    } else {
      var t = needText(b.text, 400, type === "pray" ? "\u041C\u043E\u043B\u0438\u0442\u043E\u0432\u043D\u0430 \u043F\u043E\u0442\u0440\u0435\u0431\u0430" : "\u041F\u043E\u0432\u0456\u0434\u043E\u043C\u043B\u0435\u043D\u043D\u044F");
      roomAdd(st, u, type, t, type === "pray" ? { p: [] } : null);
    }
    roomPut(st);
    return { light: roomView(u, b.key) };
  };
  ACTIONS.roomPray = function(u, b) {
    var st = roomLive(b.key), f = st.feed.filter(function(q) {
      return q.id === b.id && q.t === "pray";
    })[0];
    if (!f) throw new Error("\u041F\u043E\u0442\u0440\u0435\u0431\u0443 \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E");
    var p = f.e && f.e.p || [], i = p.indexOf(String(u.id));
    if (i < 0) p.push(String(u.id));
    else p.splice(i, 1);
    f.e = { p };
    var row = rows("RoomFeed").filter(function(q) {
      return q.id === b.id;
    })[0];
    if (row) {
      row.extra = JSON.stringify(f.e);
      setRow("RoomFeed", row);
    }
    roomPut(st);
    return { light: roomView(u, b.key) };
  };
  ACTIONS.roomReact = function(u, b) {
    var st = roomLive(b.key), k = ROOM_REACTS.indexOf(b.kind) >= 0 ? b.kind : "amen";
    var c = roomCache(), rk = "Q:" + st.key + ":" + u.id + ":" + k;
    if (c.get(rk)) return { light: roomView(u, b.key) };
    c.put(rk, "1", 3);
    st.reacts[k] = (Number(st.reacts[k]) || 0) + 1;
    roomSaveRow(st, { reacts: JSON.stringify(st.reacts) });
    roomPut(st);
    return { light: roomView(u, b.key) };
  };
  ACTIONS.roomDel = function(u, b) {
    var st = roomLive(b.key), isLeader = has(u.role, ["leader", "minister", "admin"]);
    var f = st.feed.filter(function(q) {
      return q.id === b.id;
    })[0];
    if (!f) throw new Error("\u041F\u043E\u0432\u0456\u0434\u043E\u043C\u043B\u0435\u043D\u043D\u044F \u043D\u0435 \u0437\u043D\u0430\u0439\u0434\u0435\u043D\u043E");
    if (f.u !== String(u.id) && !isLeader) throw new Error("\u041C\u043E\u0436\u043D\u0430 \u0432\u0438\u0434\u0430\u043B\u0438\u0442\u0438 \u043B\u0438\u0448\u0435 \u0441\u0432\u043E\u0454");
    st.feed = st.feed.filter(function(q) {
      return q.id !== b.id;
    });
    delRows("RoomFeed", rows("RoomFeed").filter(function(q) {
      return q.id === b.id;
    }));
    roomPut(st);
    return { light: roomView(u, b.key) };
  };
  ACTIONS.roomSet = function(u, b) {
    var st = roomLive(b.key), patch = {};
    if (st.status !== "live") throw new Error("\u0417\u0443\u0441\u0442\u0440\u0456\u0447 \u0443\u0436\u0435 \u0437\u0430\u0432\u0435\u0440\u0448\u0435\u043D\u043E");
    if (b.stage !== void 0) {
      if (ROOM_STAGES.indexOf(b.stage) < 0) throw new Error("\u041D\u0435\u0432\u0456\u0434\u043E\u043C\u0438\u0439 \u0435\u0442\u0430\u043F");
      st.stage = patch.stage = b.stage;
    }
    if (b.pin !== void 0) {
      st.pin = patch.pin = txt(b.pin, 300);
      if (st.pin) roomAdd(st, u, "pin", st.pin);
    }
    if (b.card !== void 0) {
      st.card = patch.card = Math.max(1, Math.min(36, Number(b.card) || 1));
    }
    if (b.link !== void 0) {
      st.link = patch.link = /^https?:\/\//.test(txt(b.link)) ? txt(b.link, 300) : "";
      if (st.link) callSave(String(st.key).split("@")[0], st.link);
    }
    if (b.handDone !== void 0) {
      st.hands = st.hands.filter(function(h) {
        return h !== String(b.handDone);
      });
      patch.hands = JSON.stringify(st.hands);
    }
    roomSaveRow(st, patch);
    roomPut(st);
    return { light: roomView(u, b.key) };
  };
  ACTIONS.roomSet.leader = true;
  ACTIONS.roomClose = function(u, b) {
    var st = roomLive(b.key);
    var going = rows("Going").filter(function(g) {
      return g.key === st.key;
    });
    var cnt = /* @__PURE__ */ __name(function(t) {
      return st.feed.filter(function(f) {
        return f.t === t;
      }).length;
    }, "cnt");
    var reacts = 0;
    for (var k in st.reacts) reacts += Number(st.reacts[k]) || 0;
    var sm = {
      card: st.card,
      hall: going.filter(function(g) {
        return String(g.present) === "1";
      }).length,
      going: going.length,
      online: Object.keys(st.joined).length,
      msgs: cnt("msg"),
      steps: cnt("step"),
      reacts,
      prayers: st.feed.filter(function(f) {
        return f.t === "pray";
      }).map(function(f) {
        return f.x;
      }).slice(0, 20),
      pins: st.feed.filter(function(f) {
        return f.t === "pin";
      }).map(function(f) {
        return f.x;
      }).slice(0, 10),
      text: txt(b.summary, 1500),
      by: first(u.name),
      minutes: st.opened ? Math.round((Date.now() - st.opened) / 6e4) : 0
    };
    st.status = "ended";
    st.summary = sm;
    st.closed = Date.now();
    st.hands = [];
    roomSaveRow(st, { status: "ended", summary: JSON.stringify(sm), closed: st.closed, hands: "[]" });
    roomPut(st);
    return { flash: { roomClosed: st.key } };
  };
  ACTIONS.roomClose.leader = true;
  ["sermonSave", "sermonDel", "eventSave", "eventDel", "settingsSave", "moderate", "role", "requestDone", "broadcast"].forEach(function(k) {
    ACTIONS[k].admin = true;
  });
  ACTIONS.presence.leader = true;
  ACTIONS.verseAdd.leader = true;
  ACTIONS.verseDel.leader = true;
  var T = {
    uk: {
      askName: "\u0412\u0456\u0442\u0430\u0454\u043C\u043E \u0432 \u0446\u0435\u0440\u043A\u0432\u0456 \xAB\u041C\u0456\u0441\u0442\u043E \u0421\u0432\u0456\u0442\u043B\u0430\xBB! \u{1F64C}\n\n\u0429\u043E\u0431 \u0443\u0432\u0456\u0439\u0442\u0438 \u0432 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043E\u043A, \u043F\u043E\u0442\u0440\u0456\u0431\u043D\u0456 \u043B\u0438\u0448\u0435 \u0434\u0432\u0456 \u0440\u0435\u0447\u0456. \u042F\u043A \u0442\u0435\u0431\u0435 \u0437\u0432\u0430\u0442\u0438? \u041D\u0430\u043F\u0438\u0448\u0438 \u0456\u043C\u2019\u044F \u0442\u0430 \u043F\u0440\u0456\u0437\u0432\u0438\u0449\u0435.",
      askContact: /* @__PURE__ */ __name(function(n) {
        return "\u0414\u044F\u043A\u0443\u0454\u043C\u043E, " + n + "! \u0422\u0435\u043F\u0435\u0440 \u043D\u0430\u0442\u0438\u0441\u043D\u0438 \u043A\u043D\u043E\u043F\u043A\u0443 \xAB\u041F\u043E\u0434\u0456\u043B\u0438\u0442\u0438\u0441\u044F \u043A\u043E\u043D\u0442\u0430\u043A\u0442\u043E\u043C\xBB \u043D\u0438\u0436\u0447\u0435. \u041D\u043E\u043C\u0435\u0440 \u0431\u0430\u0447\u0430\u0442\u044C \u043B\u0438\u0448\u0435 \u0441\u043B\u0443\u0436\u0438\u0442\u0435\u043B\u0456 \u0446\u0435\u0440\u043A\u0432\u0438.";
      }, "askContact"),
      pressContact: "\u041D\u0430\u0442\u0438\u0441\u043D\u0438 \u043A\u043D\u043E\u043F\u043A\u0443 \xAB\u041F\u043E\u0434\u0456\u043B\u0438\u0442\u0438\u0441\u044F \u043A\u043E\u043D\u0442\u0430\u043A\u0442\u043E\u043C\xBB \u043D\u0438\u0436\u0447\u0435 \u{1F447}",
      ownContact: "\u041F\u043E\u0434\u0456\u043B\u0438\u0441\u044C, \u0431\u0443\u0434\u044C \u043B\u0430\u0441\u043A\u0430, \u0441\u0430\u043C\u0435 \u0441\u0432\u043E\u0457\u043C \u043A\u043E\u043D\u0442\u0430\u043A\u0442\u043E\u043C \u043A\u043D\u043E\u043F\u043A\u043E\u044E \u043D\u0438\u0436\u0447\u0435.",
      share: "\u{1F4F1} \u041F\u043E\u0434\u0456\u043B\u0438\u0442\u0438\u0441\u044F \u043A\u043E\u043D\u0442\u0430\u043A\u0442\u043E\u043C",
      done: "\u0413\u043E\u0442\u043E\u0432\u043E, \u0440\u0435\u0454\u0441\u0442\u0440\u0430\u0446\u0456\u044E \u0437\u0430\u0432\u0435\u0440\u0448\u0435\u043D\u043E \u2705",
      roles: { prayer: "\u041C\u043E\u043B\u0438\u0442\u043E\u0432\u043D\u0430 \u043A\u043E\u043C\u0430\u043D\u0434\u0430", leader: "\u041B\u0456\u0434\u0435\u0440 \u0433\u0440\u0443\u043F\u0438", minister: "\u0421\u043B\u0443\u0436\u0438\u0442\u0435\u043B\u044C" },
      roleGiven: /* @__PURE__ */ __name(function(r) {
        return "\u{1F511} \u0422\u043E\u0431\u0456 \u043D\u0430\u0434\u0430\u043D\u043E \u0440\u043E\u043B\u044C \xAB" + r + "\xBB. \u041D\u043E\u0432\u0456 \u043C\u043E\u0436\u043B\u0438\u0432\u043E\u0441\u0442\u0456 \u0432\u0436\u0435 \u0432 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043A\u0443.";
      }, "roleGiven"),
      badInvite: "\u0426\u0435 \u0437\u0430\u043F\u0440\u043E\u0448\u0435\u043D\u043D\u044F \u0432\u0436\u0435 \u043D\u0435\u0434\u0456\u0439\u0441\u043D\u0435. \u041F\u043E\u043F\u0440\u043E\u0441\u0438 \u0430\u0434\u043C\u0456\u043D\u0456\u0441\u0442\u0440\u0430\u0442\u043E\u0440\u0430 \u043D\u0430\u0434\u0456\u0441\u043B\u0430\u0442\u0438 \u043D\u043E\u0432\u0435. \u0420\u0435\u0454\u0441\u0442\u0440\u0430\u0446\u0456\u044F \u043F\u0440\u0430\u0446\u044E\u0454 \u044F\u043A \u0437\u0432\u0438\u0447\u0430\u0439\u043D\u043E.",
      welcome: /* @__PURE__ */ __name(function(n) {
        return (n ? n + ", \u0440" : "\u0420") + "\u0430\u0434\u0456 \u0442\u0435\u0431\u0435 \u0431\u0430\u0447\u0438\u0442\u0438! \u0420\u043E\u0437\u043A\u043B\u0430\u0434, \u0411\u0456\u0431\u043B\u0456\u044F, HeavenOS \u0456 \u043C\u043E\u043B\u0438\u0442\u0432\u0430 \u2014 \u0443 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043A\u0443. \u0412\u043F\u0435\u0440\u0448\u0435 \u0442\u0443\u0442? \u0422\u043E\u0440\u043A\u043D\u0438\u0441\u044C \u0432\u0456\u0432\u0446\u0456 \u0411\u0435\u043D\u0456 \u043D\u0430 \u0433\u043E\u043B\u043E\u0432\u043D\u0456\u0439: \u0432\u043E\u043D\u0430 \u043F\u043E\u043A\u0430\u0436\u0435, \u0449\u043E \u0434\u0435.";
      }, "welcome"),
      open: "\u0412\u0456\u0434\u043A\u0440\u0438\u0442\u0438 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043E\u043A",
      verse: "\u0412\u0456\u0440\u0448 \u0434\u043D\u044F",
      read: "\u0427\u0438\u0442\u0430\u0442\u0438 \u0440\u043E\u0437\u0434\u0456\u043B",
      remind: /* @__PURE__ */ __name(function(t, time) {
        return "\u23F0 \u041D\u0430\u0433\u0430\u0434\u0443\u0432\u0430\u043D\u043D\u044F: \xAB" + t + "\xBB \u0441\u044C\u043E\u0433\u043E\u0434\u043D\u0456 \u043E " + time + ". \u0427\u0435\u043A\u0430\u0454\u043C\u043E \u0442\u0435\u0431\u0435!";
      }, "remind"),
      roomLive: "\u0414\u043E\u043C\u0430\u0448\u043D\u044F \u0433\u0440\u0443\u043F\u0430 HeavenOS \u0432\u0436\u0435 \u043F\u043E\u0447\u0430\u043B\u0430\u0441\u044C. \u041F\u0440\u0438\u0454\u0434\u043D\u0443\u0439\u0441\u044F \u043E\u043D\u043B\u0430\u0439\u043D: \u043A\u0430\u0440\u0442\u043A\u0430 \u0442\u0438\u0436\u043D\u044F, \u043F\u0438\u0442\u0430\u043D\u043D\u044F, \u043C\u043E\u043B\u0438\u0442\u0432\u0430.",
      join: "\u041F\u0440\u0438\u0454\u0434\u043D\u0430\u0442\u0438\u0441\u044F",
      prayed: /* @__PURE__ */ __name(function(n, lines) {
        return "\u{1F64F} \u0421\u044C\u043E\u0433\u043E\u0434\u043D\u0456 \u0437\u0430 \u0442\u0435\u0431\u0435 \u043F\u043E\u043C\u043E\u043B\u0438\u043B\u0438\u0441\u044F: " + n + " " + (n % 10 === 1 && n % 100 !== 11 ? "\u043B\u044E\u0434\u0438\u043D\u0430" : n % 10 >= 2 && n % 10 <= 4 && (n % 100 < 10 || n % 100 >= 20) ? "\u043B\u044E\u0434\u0438\u043D\u0438" : "\u043B\u044E\u0434\u0435\u0439") + "." + (lines ? "\n\n" + lines : "") + "\n\n\u0422\u0438 \u043D\u0435 \u0441\u0430\u043C. \u041A\u043E\u043B\u0438 \u0411\u043E\u0433 \u0432\u0456\u0434\u043F\u043E\u0432\u0456\u0441\u0442\u044C, \u043F\u043E\u0437\u043D\u0430\u0447 \u0446\u0435 \u0432 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043A\u0443.";
      }, "prayed"),
      answered: /* @__PURE__ */ __name(function(t) {
        return "\u{1F64C} \u0411\u043E\u0433 \u0432\u0456\u0434\u043F\u043E\u0432\u0456\u0432!\n\n\u0422\u0438 \u043C\u043E\u043B\u0438\u0432\u0441\u044F \u0437\u0430 \u043F\u043E\u0442\u0440\u0435\u0431\u0443 \xAB" + t + "\xBB. \u041B\u044E\u0434\u0438\u043D\u0430 \u043F\u043E\u0437\u043D\u0430\u0447\u0438\u043B\u0430, \u0449\u043E \u043C\u043E\u043B\u0438\u0442\u0432\u0430 \u043E\u0442\u0440\u0438\u043C\u0430\u043B\u0430 \u0432\u0456\u0434\u043F\u043E\u0432\u0456\u0434\u044C. \u0414\u044F\u043A\u0443\u0454\u043C\u043E, \u0449\u043E \u0442\u0438 \u043C\u043E\u043B\u0438\u0432\u0441\u044F!";
      }, "answered")
    },
    ru: {
      askName: "\u0414\u043E\u0431\u0440\u043E \u043F\u043E\u0436\u0430\u043B\u043E\u0432\u0430\u0442\u044C \u0432 \u0446\u0435\u0440\u043A\u043E\u0432\u044C \xAB\u041C\u0456\u0441\u0442\u043E \u0421\u0432\u0456\u0442\u043B\u0430\xBB! \u{1F64C}\n\n\u0427\u0442\u043E\u0431\u044B \u0432\u043E\u0439\u0442\u0438 \u0432 \u043F\u0440\u0438\u043B\u043E\u0436\u0435\u043D\u0438\u0435, \u043D\u0443\u0436\u043D\u044B \u0432\u0441\u0435\u0433\u043E \u0434\u0432\u0435 \u0432\u0435\u0449\u0438. \u041A\u0430\u043A \u0442\u0435\u0431\u044F \u0437\u043E\u0432\u0443\u0442? \u041D\u0430\u043F\u0438\u0448\u0438 \u0438\u043C\u044F \u0438 \u0444\u0430\u043C\u0438\u043B\u0438\u044E.",
      askContact: /* @__PURE__ */ __name(function(n) {
        return "\u0421\u043F\u0430\u0441\u0438\u0431\u043E, " + n + "! \u0422\u0435\u043F\u0435\u0440\u044C \u043D\u0430\u0436\u043C\u0438 \u043A\u043D\u043E\u043F\u043A\u0443 \xAB\u041F\u043E\u0434\u0435\u043B\u0438\u0442\u044C\u0441\u044F \u043A\u043E\u043D\u0442\u0430\u043A\u0442\u043E\u043C\xBB \u043D\u0438\u0436\u0435. \u041D\u043E\u043C\u0435\u0440 \u0432\u0438\u0434\u044F\u0442 \u0442\u043E\u043B\u044C\u043A\u043E \u0441\u043B\u0443\u0436\u0438\u0442\u0435\u043B\u0438 \u0446\u0435\u0440\u043A\u0432\u0438.";
      }, "askContact"),
      pressContact: "\u041D\u0430\u0436\u043C\u0438 \u043A\u043D\u043E\u043F\u043A\u0443 \xAB\u041F\u043E\u0434\u0435\u043B\u0438\u0442\u044C\u0441\u044F \u043A\u043E\u043D\u0442\u0430\u043A\u0442\u043E\u043C\xBB \u043D\u0438\u0436\u0435 \u{1F447}",
      ownContact: "\u041F\u043E\u0434\u0435\u043B\u0438\u0441\u044C, \u043F\u043E\u0436\u0430\u043B\u0443\u0439\u0441\u0442\u0430, \u0438\u043C\u0435\u043D\u043D\u043E \u0441\u0432\u043E\u0438\u043C \u043A\u043E\u043D\u0442\u0430\u043A\u0442\u043E\u043C \u043A\u043D\u043E\u043F\u043A\u043E\u0439 \u043D\u0438\u0436\u0435.",
      share: "\u{1F4F1} \u041F\u043E\u0434\u0435\u043B\u0438\u0442\u044C\u0441\u044F \u043A\u043E\u043D\u0442\u0430\u043A\u0442\u043E\u043C",
      done: "\u0413\u043E\u0442\u043E\u0432\u043E, \u0440\u0435\u0433\u0438\u0441\u0442\u0440\u0430\u0446\u0438\u044F \u0437\u0430\u0432\u0435\u0440\u0448\u0435\u043D\u0430 \u2705",
      roles: { prayer: "\u041C\u043E\u043B\u0438\u0442\u0432\u0435\u043D\u043D\u0430\u044F \u043A\u043E\u043C\u0430\u043D\u0434\u0430", leader: "\u041B\u0438\u0434\u0435\u0440 \u0433\u0440\u0443\u043F\u043F\u044B", minister: "\u0421\u043B\u0443\u0436\u0438\u0442\u0435\u043B\u044C" },
      roleGiven: /* @__PURE__ */ __name(function(r) {
        return "\u{1F511} \u0422\u0435\u0431\u0435 \u0432\u044B\u0434\u0430\u043D\u0430 \u0440\u043E\u043B\u044C \xAB" + r + "\xBB. \u041D\u043E\u0432\u044B\u0435 \u0432\u043E\u0437\u043C\u043E\u0436\u043D\u043E\u0441\u0442\u0438 \u0443\u0436\u0435 \u0432 \u043F\u0440\u0438\u043B\u043E\u0436\u0435\u043D\u0438\u0438.";
      }, "roleGiven"),
      badInvite: "\u042D\u0442\u043E \u043F\u0440\u0438\u0433\u043B\u0430\u0448\u0435\u043D\u0438\u0435 \u0443\u0436\u0435 \u043D\u0435\u0434\u0435\u0439\u0441\u0442\u0432\u0438\u0442\u0435\u043B\u044C\u043D\u043E. \u041F\u043E\u043F\u0440\u043E\u0441\u0438 \u0430\u0434\u043C\u0438\u043D\u0438\u0441\u0442\u0440\u0430\u0442\u043E\u0440\u0430 \u043F\u0440\u0438\u0441\u043B\u0430\u0442\u044C \u043D\u043E\u0432\u043E\u0435. \u0420\u0435\u0433\u0438\u0441\u0442\u0440\u0430\u0446\u0438\u044F \u0440\u0430\u0431\u043E\u0442\u0430\u0435\u0442 \u043A\u0430\u043A \u043E\u0431\u044B\u0447\u043D\u043E.",
      welcome: /* @__PURE__ */ __name(function(n) {
        return (n ? n + ", \u0440" : "\u0420") + "\u0430\u0434\u044B \u0442\u0435\u0431\u044F \u0432\u0438\u0434\u0435\u0442\u044C! \u0420\u0430\u0441\u043F\u0438\u0441\u0430\u043D\u0438\u0435, \u0411\u0438\u0431\u043B\u0438\u044F, HeavenOS \u0438 \u043C\u043E\u043B\u0438\u0442\u0432\u0430 \u2014 \u0432 \u043F\u0440\u0438\u043B\u043E\u0436\u0435\u043D\u0438\u0438. \u0412\u043F\u0435\u0440\u0432\u044B\u0435 \u0437\u0434\u0435\u0441\u044C? \u041A\u043E\u0441\u043D\u0438\u0441\u044C \u043E\u0432\u0446\u044B \u0411\u0435\u043D\u0438 \u043D\u0430 \u0433\u043B\u0430\u0432\u043D\u043E\u0439: \u043E\u043D\u0430 \u043F\u043E\u043A\u0430\u0436\u0435\u0442, \u0447\u0442\u043E \u0433\u0434\u0435.";
      }, "welcome"),
      open: "\u041E\u0442\u043A\u0440\u044B\u0442\u044C \u043F\u0440\u0438\u043B\u043E\u0436\u0435\u043D\u0438\u0435",
      verse: "\u0421\u0442\u0438\u0445 \u0434\u043D\u044F",
      read: "\u0427\u0438\u0442\u0430\u0442\u044C \u0433\u043B\u0430\u0432\u0443",
      remind: /* @__PURE__ */ __name(function(t, time) {
        return "\u23F0 \u041D\u0430\u043F\u043E\u043C\u0438\u043D\u0430\u043D\u0438\u0435: \xAB" + t + "\xBB \u0441\u0435\u0433\u043E\u0434\u043D\u044F \u0432 " + time + ". \u0416\u0434\u0451\u043C \u0442\u0435\u0431\u044F!";
      }, "remind"),
      roomLive: "\u0414\u043E\u043C\u0430\u0448\u043D\u044F\u044F \u0433\u0440\u0443\u043F\u043F\u0430 HeavenOS \u0443\u0436\u0435 \u043D\u0430\u0447\u0430\u043B\u0430\u0441\u044C. \u041F\u0440\u0438\u0441\u043E\u0435\u0434\u0438\u043D\u044F\u0439\u0441\u044F \u043E\u043D\u043B\u0430\u0439\u043D: \u043A\u0430\u0440\u0442\u043E\u0447\u043A\u0430 \u043D\u0435\u0434\u0435\u043B\u0438, \u0432\u043E\u043F\u0440\u043E\u0441\u044B, \u043C\u043E\u043B\u0438\u0442\u0432\u0430.",
      join: "\u041F\u0440\u0438\u0441\u043E\u0435\u0434\u0438\u043D\u0438\u0442\u044C\u0441\u044F",
      prayed: /* @__PURE__ */ __name(function(n, lines) {
        return "\u{1F64F} \u0421\u0435\u0433\u043E\u0434\u043D\u044F \u0437\u0430 \u0442\u0435\u0431\u044F \u043F\u043E\u043C\u043E\u043B\u0438\u043B\u0438\u0441\u044C: " + n + " " + (n % 10 === 1 && n % 100 !== 11 ? "\u0447\u0435\u043B\u043E\u0432\u0435\u043A" : n % 10 >= 2 && n % 10 <= 4 && (n % 100 < 10 || n % 100 >= 20) ? "\u0447\u0435\u043B\u043E\u0432\u0435\u043A\u0430" : "\u0447\u0435\u043B\u043E\u0432\u0435\u043A") + "." + (lines ? "\n\n" + lines : "") + "\n\n\u0422\u044B \u043D\u0435 \u043E\u0434\u0438\u043D. \u041A\u043E\u0433\u0434\u0430 \u0411\u043E\u0433 \u043E\u0442\u0432\u0435\u0442\u0438\u0442, \u043E\u0442\u043C\u0435\u0442\u044C \u044D\u0442\u043E \u0432 \u043F\u0440\u0438\u043B\u043E\u0436\u0435\u043D\u0438\u0438.";
      }, "prayed"),
      answered: /* @__PURE__ */ __name(function(t) {
        return "\u{1F64C} \u0411\u043E\u0433 \u043E\u0442\u0432\u0435\u0442\u0438\u043B!\n\n\u0422\u044B \u043C\u043E\u043B\u0438\u043B\u0441\u044F \u0437\u0430 \u043D\u0443\u0436\u0434\u0443 \xAB" + t + "\xBB. \u0427\u0435\u043B\u043E\u0432\u0435\u043A \u043E\u0442\u043C\u0435\u0442\u0438\u043B, \u0447\u0442\u043E \u043C\u043E\u043B\u0438\u0442\u0432\u0430 \u043F\u043E\u043B\u0443\u0447\u0438\u043B\u0430 \u043E\u0442\u0432\u0435\u0442. \u0421\u043F\u0430\u0441\u0438\u0431\u043E, \u0447\u0442\u043E \u0442\u044B \u043C\u043E\u043B\u0438\u043B\u0441\u044F!";
      }, "answered")
    },
    en: {
      askName: "Welcome to Misto Svitla church! \u{1F64C}\n\nTo get into the app we need just two things. What is your name? Type your first and last name.",
      askContact: /* @__PURE__ */ __name(function(n) {
        return "Thank you, " + n + "! Now tap \xABShare contact\xBB below. Only church ministers can see your number.";
      }, "askContact"),
      pressContact: "Tap the \xABShare contact\xBB button below \u{1F447}",
      ownContact: "Please share your own contact with the button below.",
      share: "\u{1F4F1} Share contact",
      done: "Done, you are registered \u2705",
      roles: { prayer: "Prayer team", leader: "Group leader", minister: "Minister" },
      roleGiven: /* @__PURE__ */ __name(function(r) {
        return "\u{1F511} You have been given the role \xAB" + r + "\xBB. New features are already in the app.";
      }, "roleGiven"),
      badInvite: "This invitation is no longer valid. Ask an admin for a new one. Registration works as usual.",
      welcome: /* @__PURE__ */ __name(function(n) {
        return (n ? n + ", g" : "G") + "ood to see you! Schedule, Bible, HeavenOS and prayer are in the app. New here? Tap Benya the sheep on the home screen and she will show you around.";
      }, "welcome"),
      open: "Open the app",
      verse: "Verse of the day",
      read: "Read the chapter",
      remind: /* @__PURE__ */ __name(function(t, time) {
        return "\u23F0 Reminder: \xAB" + t + "\xBB today at " + time + ". See you there!";
      }, "remind"),
      roomLive: "HeavenOS home group has started. Join online: card of the week, questions, prayer.",
      join: "Join",
      prayed: /* @__PURE__ */ __name(function(n, lines) {
        return "\u{1F64F} Today " + n + (n === 1 ? " person" : " people") + " prayed for you." + (lines ? "\n\n" + lines : "") + "\n\nYou are not alone. When God answers, mark it in the app.";
      }, "prayed"),
      answered: /* @__PURE__ */ __name(function(t) {
        return "\u{1F64C} God answered!\n\nYou prayed for \xAB" + t + "\xBB. The person marked that the prayer was answered. Thank you for praying!";
      }, "answered")
    }
  };
  var INVITE_ROLES = ["prayer", "leader", "minister"];
  function botName() {
    var n = prop("BOT_NAME");
    if (!n) {
      var me = tgCall("getMe", {});
      n = me && me.result && me.result.username || "";
      if (n) PropertiesService.getScriptProperties().setProperty("BOT_NAME", n);
    }
    return n;
  }
  __name(botName, "botName");
  function takeInvite(id, text) {
    var m = String(text).match(/^\/start\s+r_(prayer|leader|minister)_([a-z0-9]+)$/);
    if (!m) return null;
    if (prop("INV_" + m[1]) !== m[2]) return "bad";
    CacheService.getScriptCache().put("inv:" + id, m[1], 21600);
    return m[1];
  }
  __name(takeInvite, "takeInvite");
  function applyInvite(u, t) {
    var c = CacheService.getScriptCache(), role = c.get("inv:" + u.id);
    if (!role) return;
    c.put("inv:" + u.id, "", 1);
    if (ROLES.indexOf(role) <= ROLES.indexOf(roleOf(u))) return;
    u.role = role;
    setRow("Users", u);
    send(u.id, t.roleGiven(t.roles[role]));
    notifyRoles(["admin"], "\u{1F511} " + u.name + " \u043E\u0442\u0440\u0438\u043C\u0430\u0432(\u043B\u0430) \u0440\u043E\u043B\u044C \xAB" + T.uk.roles[role] + "\xBB \u0437\u0430 \u043F\u043E\u0441\u0438\u043B\u0430\u043D\u043D\u044F\u043C-\u0437\u0430\u043F\u0440\u043E\u0448\u0435\u043D\u043D\u044F\u043C.");
  }
  __name(applyInvite, "applyInvite");
  function onUpdate(up) {
    var m = up.message;
    if (!m || !m.chat || m.chat.type !== "private" || !m.from || m.from.is_bot) return;
    var id = String(m.from.id), lang = String(m.from.language_code || "").indexOf("ru") === 0 ? "ru" : "uk", t = T[lang];
    var text = String(m.text || "").trim(), u = findUser(id), inv = takeInvite(id, text), src = /^\/start\s/.test(text) ? srcOf(text) : "";
    if (u && src && !u.src && u.status !== "ok") {
      u.src = src;
      setRow("Users", u);
    }
    if (inv === "bad") {
      send(id, t.badInvite);
      inv = null;
    }
    if (m.contact) {
      if (!u) {
        addRow("Users", { id, name: "", phone: "", username: m.from.username || "", role: "member", status: "name", lang, created: Date.now(), src });
        send(id, t.askName, { remove_keyboard: true });
        return;
      }
      if (String(m.contact.user_id) !== id) {
        send(id, t.ownContact, contactKb(t));
        return;
      }
      var wasOk = u.status === "ok";
      if (!u.name) u.name = [m.from.first_name, m.from.last_name].filter(Boolean).join(" ");
      u.phone = (String(m.contact.phone_number).charAt(0) === "+" ? "" : "+") + m.contact.phone_number;
      u.username = m.from.username || "";
      u.status = "ok";
      u.lang = u.lang || lang;
      setRow("Users", u);
      var first2 = !wasOk && claimJoin(id);
      if (!wasOk && !first2) return;
      send(id, t.done, { remove_keyboard: true });
      applyInvite(u, t);
      welcome(id, u, t);
      if (first2) notifyRoles(["admin"], "\u{1F44B} \u041D\u043E\u0432\u0438\u0439 \u0443\u0447\u0430\u0441\u043D\u0438\u043A: " + u.name + ", " + u.phone + (u.username ? ", @" + u.username : "") + (u.src ? " (\u0434\u0436\u0435\u0440\u0435\u043B\u043E: " + srcName(u.src) + ")" : ""));
      return;
    }
    if (!u) {
      addRow("Users", { id, name: "", phone: "", username: m.from.username || "", role: "member", status: "name", lang, created: Date.now(), src });
      send(id, t.askName, { remove_keyboard: true });
      return;
    }
    if (u.status === "ok") {
      if (inv) applyInvite(u, t);
      welcome(id, u, t);
      return;
    }
    if (/^\/start/.test(text)) {
      u.status = "name";
      setRow("Users", u);
      send(id, t.askName, { remove_keyboard: true });
      return;
    }
    if (u.status === "name") {
      if (!text || text.charAt(0) === "/") {
        send(id, t.askName);
        return;
      }
      u.name = text.replace(/\s+/g, " ").slice(0, 60);
      u.status = "contact";
      u.username = m.from.username || "";
      setRow("Users", u);
      send(id, t.askContact(u.name), contactKb(t));
      return;
    }
    send(id, t.pressContact, contactKb(t));
  }
  __name(onUpdate, "onUpdate");
  function contactKb(t) {
    return { keyboard: [[{ text: t.share, request_contact: true }]], resize_keyboard: true, one_time_keyboard: true };
  }
  __name(contactKb, "contactKb");
  function appButton(label, url) {
    return { inline_keyboard: [[{ text: label, web_app: { url: url || prop("APP_URL") } }]] };
  }
  __name(appButton, "appButton");
  function welcome(id, u, t) {
    send(id, t.welcome(first(u.name)), appButton(t.open));
  }
  __name(welcome, "welcome");
  function tgCall(method, payload) {
    var r = UrlFetchApp.fetch("https://api.telegram.org/bot" + prop("BOT_TOKEN") + "/" + method, {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    });
    return parseJ(r.getContentText(), {});
  }
  __name(tgCall, "tgCall");
  function send(chatId, text, markup) {
    var p = { chat_id: String(chatId), text };
    if (markup) p.reply_markup = markup;
    return tgCall("sendMessage", p);
  }
  __name(send, "send");
  function sendMany(list) {
    var url = "https://api.telegram.org/bot" + prop("BOT_TOKEN") + "/sendMessage", ok = 0;
    for (var i = 0; i < list.length; i += 25) {
      var reqs = list.slice(i, i + 25).map(function(p) {
        return { url, method: "post", contentType: "application/json", payload: JSON.stringify(p), muteHttpExceptions: true };
      });
      UrlFetchApp.fetchAll(reqs).forEach(function(r) {
        if (r.getResponseCode() === 200) ok++;
      });
      if (i + 25 < list.length) Utilities.sleep(1100);
    }
    return ok;
  }
  __name(sendMany, "sendMany");
  function notifyRoles(roles, text) {
    var to = rows("Users").filter(function(x) {
      return x.status === "ok" && roles.indexOf(roleOf(x)) >= 0;
    });
    if (to.length) sendMany(to.map(function(x) {
      return { chat_id: String(x.id), text };
    }));
  }
  __name(notifyRoles, "notifyRoles");
  function minutesOf(hm) {
    var p = String(hm).split(":");
    return Number(p[0]) * 60 + Number(p[1]);
  }
  __name(minutesOf, "minutesOf");
  function verseOfDay(isoDate) {
    var p = isoDate.split("-"), n = Math.floor(Date.UTC(+p[0], +p[1] - 1, +p[2]) / 864e5);
    return VERSES[(n % VERSES.length + VERSES.length) % VERSES.length];
  }
  __name(verseOfDay, "verseOfDay");
  function tick() {
    if (cloudOn()) return;
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(2e4)) return;
    try {
      verseJob();
    } catch (e) {
      log("verse", e);
    }
    try {
      remindJob();
    } catch (e) {
      log("remind", e);
    }
    try {
      prayDigestJob();
    } catch (e) {
      log("prayDigest", e);
    }
    try {
      weekDigestJob();
    } catch (e) {
      log("weekDigest", e);
    } finally {
      lock.releaseLock();
    }
  }
  __name(tick, "tick");
  function verseJob() {
    var st = settingsAll(), now = /* @__PURE__ */ new Date(), today = kyivDate(now), props = PropertiesService.getScriptProperties();
    var nowMin = minutesOf(Utilities.formatDate(now, TZ, "HH:mm")), last = String(props.getProperty("verseLast") || "").split("|");
    var from = last[0] === today ? Number(last[1]) : last[0] ? -1 : nowMin - 16;
    props.setProperty("verseLast", today + "|" + nowMin);
    if (nowMin <= from) return;
    var def = /^\d{2}:\d{2}$/.test(st.verseTime) ? st.verseTime : "07:30";
    var v = null, base = prop("APP_URL"), link = "";
    var list = [];
    rows("Users").forEach(function(x) {
      if (x.status !== "ok") return;
      var pp = parseJ(x.personal, {});
      if (!pp.verseOn) return;
      var at = /^\d{2}:\d{2}$/.test(String(pp.verseAt || "")) ? pp.verseAt : def, m = minutesOf(at);
      if (m <= from || m > nowMin) return;
      if (!v) {
        v = verseOfDay(today);
        link = base + (base.indexOf("?") >= 0 ? "&" : "?") + "v=" + v.loc.join(":");
      }
      var l = langOf(x), t = T[l];
      list.push({ chat_id: String(x.id), text: "\u2728 " + t.verse + "\n\n\xAB" + v.t[l] + "\xBB\n\u2014 " + v.ref[l], reply_markup: appButton(t.read, link) });
    });
    if (list.length) sendMany(list);
  }
  __name(verseJob, "verseJob");
  function remindJob() {
    var st = settingsAll(), mins = Number(st.remind) || 0;
    if (mins <= 0) return;
    var now = Date.now(), users = {}, list = [];
    rows("Users").forEach(function(x) {
      users[String(x.id)] = x;
    });
    rows("Going").forEach(function(g) {
      if (String(g.reminded) === "1") return;
      var x = eventByKey(g.key);
      if (!x) return;
      var start = startOf(x.date, x.ev.time).getTime(), left = (start - now) / 6e4;
      if (left <= 0 || left > mins) return;
      var p = users[String(g.userId)];
      if (p && p.status === "ok") {
        var l = langOf(p);
        list.push({ chat_id: String(p.id), text: T[l].remind(x.ev.title[l] || x.ev.title.uk, x.ev.time), reply_markup: appButton(T[l].open) });
      }
      g.reminded = "1";
      setRow("Going", g);
    });
    if (list.length) sendMany(list);
    var old = kyivDate(new Date(now - 60 * 864e5));
    var stale = rows("Going").filter(function(g) {
      var d = String(g.key).split("@")[1];
      return d && d < old;
    });
    if (stale.length) delRows("Going", stale);
  }
  __name(remindJob, "remindJob");
  function onlineMark(id) {
    var c = CacheService.getScriptCache(), m = parseJ(c.get("online"), {}), now = Date.now(), o = {};
    for (var k in m) if (now - Number(m[k]) < 18e4) o[k] = m[k];
    o[String(id)] = now;
    c.put("online", JSON.stringify(o), 600);
    return Object.keys(o).length;
  }
  __name(onlineMark, "onlineMark");
  function quietLit(now) {
    var props = PropertiesService.getScriptProperties(), sum = 0;
    for (var i = 0; i < 7; i++) sum += Number(props.getProperty("qlit:" + kyivDate(new Date(now - i * 864e5)))) || 0;
    return sum;
  }
  __name(quietLit, "quietLit");
  function answeredNotify(n) {
    var ids = {};
    parseJ(n.prayers, []).forEach(function(p) {
      ids[String(p[0])] = 1;
    });
    delete ids[String(n.userId)];
    var short = String(n.text || "").length > 160 ? String(n.text).slice(0, 157) + "\u2026" : String(n.text || "");
    var list = rows("Users").filter(function(p) {
      return p.status === "ok" && ids[String(p.id)];
    }).map(function(p) {
      var t = T[langOf(p)];
      return { chat_id: String(p.id), text: t.answered(short), reply_markup: appButton(t.open, prop("APP_URL") + "#prayer") };
    });
    if (list.length) sendMany(list);
  }
  __name(answeredNotify, "answeredNotify");
  function prayDigestJob(now) {
    now = now || /* @__PURE__ */ new Date();
    var props = PropertiesService.getScriptProperties(), today = kyivDate(now);
    if (minutesOf(Utilities.formatDate(now, TZ, "HH:mm")) < 20 * 60 || props.getProperty("prayDigest") === today) return;
    var since = Number(props.getProperty("prayDigestAt")) || now.getTime() - 864e5;
    props.setProperty("prayDigest", today);
    props.setProperty("prayDigestAt", String(now.getTime()));
    var per = {};
    rows("Needs").forEach(function(n) {
      if (n.status === "answered") return;
      var who = {};
      parseJ(n.prayers, []).forEach(function(p) {
        if (Number(p[1]) > since && String(p[0]) !== String(n.userId)) who[String(p[0])] = 1;
      });
      var c = Object.keys(who).length;
      if (!c) return;
      var a = per[String(n.userId)] || (per[String(n.userId)] = { people: {}, needs: [] });
      Object.keys(who).forEach(function(k) {
        a.people[k] = 1;
      });
      a.needs.push({ text: String(n.text || ""), n: c });
    });
    var list = rows("Users").filter(function(p) {
      return p.status === "ok" && per[String(p.id)];
    }).map(function(p) {
      var a = per[String(p.id)], t = T[langOf(p)];
      var lines = a.needs.length > 1 ? a.needs.slice(0, 5).map(function(q) {
        return "\u2022 \xAB" + (q.text.length > 60 ? q.text.slice(0, 57) + "\u2026" : q.text) + "\xBB \u2014 " + q.n;
      }).join("\n") : "";
      return { chat_id: String(p.id), text: t.prayed(Object.keys(a.people).length, lines), reply_markup: appButton(t.open, prop("APP_URL") + "#prayer") };
    });
    if (list.length) sendMany(list);
  }
  __name(prayDigestJob, "prayDigestJob");
  function srcCount(list) {
    var c = {};
    list.forEach(function(x) {
      var k = String(x.src || "");
      c[k] = (c[k] || 0) + 1;
    });
    return Object.keys(c).sort(function(a, b) {
      return c[b] - c[a];
    }).map(function(k) {
      return srcName(k) + " " + c[k];
    }).join(", ");
  }
  __name(srcCount, "srcCount");
  function weekDigestJob(now) {
    now = now || /* @__PURE__ */ new Date();
    var props = PropertiesService.getScriptProperties(), today = kyivDate(now);
    if (Utilities.formatDate(now, TZ, "u") !== "7" || minutesOf(Utilities.formatDate(now, TZ, "HH:mm")) < 20 * 60 || props.getProperty("weekDigest") === today) return;
    props.setProperty("weekDigest", today);
    var weekAgo = now.getTime() - 7 * 864e5, users = rows("Users").filter(function(x) {
      return x.status === "ok";
    });
    var fresh = users.filter(function(x) {
      return Number(x.created) > weekAgo;
    });
    var prayers = 0, needs = 0, answered = 0;
    rows("Needs").forEach(function(n) {
      if (Number(n.created) > weekAgo) needs++;
      parseJ(n.prayers, []).forEach(function(p) {
        if (Number(p[1]) > weekAgo) prayers++;
      });
    });
    rows("Tests").forEach(function(t2) {
      if (Number(t2.created) > weekAgo && t2.needId) answered++;
    });
    var going = {}, from = kyivDate(new Date(now.getTime() - 6 * 864e5));
    rows("Going").forEach(function(g2) {
      var x = eventByKey(g2.key);
      if (!x || x.date < from || x.date > today) return;
      var k = x.ev.title.uk + " (" + x.date.slice(8, 10) + "." + x.date.slice(5, 7) + ")";
      going[k] = (going[k] || 0) + 1;
    });
    var pend = rows("Tests").filter(function(t2) {
      return t2.status === "pending";
    }).length + rows("Ads").filter(function(a) {
      return a.status === "pending";
    }).length;
    var reqs = rows("Requests").filter(function(r) {
      return r.status === "new";
    }).length;
    var g = Object.keys(going).map(function(k) {
      return "\u2022 " + k + ": " + going[k];
    }).join("\n");
    var text = "\u{1F4CA} \u0422\u0438\u0436\u0434\u0435\u043D\u044C \u0443 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043A\u0443\n\n\u{1F44B} \u041D\u043E\u0432\u0438\u0445 \u0443\u0447\u0430\u0441\u043D\u0438\u043A\u0456\u0432: " + fresh.length + (fresh.length ? " (" + fresh.slice(0, 8).map(function(x) {
      return first(x.name);
    }).join(", ") + (fresh.length > 8 ? "\u2026" : "") + ")" : "") + "\n" + (fresh.length ? "\u{1F9ED} \u0417\u0432\u0456\u0434\u043A\u0438: " + srcCount(fresh) + "\n" : "") + "\u{1F465} \u0423\u0441\u044C\u043E\u0433\u043E \u0443\u0447\u0430\u0441\u043D\u0438\u043A\u0456\u0432: " + users.length + "\n\u{1F64F} \u041C\u043E\u043B\u0438\u0442\u043E\u0432: " + (prayers + quietLit(now.getTime())) + ", \u043D\u043E\u0432\u0438\u0445 \u043F\u043E\u0442\u0440\u0435\u0431: " + needs + (answered ? ", \u0441\u0432\u0456\u0434\u0447\u0435\u043D\u044C \u043F\u0440\u043E \u0432\u0456\u0434\u043F\u043E\u0432\u0456\u0434\u044C: " + answered : "") + "\n" + (g ? "\n\u270B \u0412\u0456\u0434\u043C\u0456\u0442\u0438\u043B\u0438 \xAB\u042F \u0431\u0443\u0434\u0443\xBB:\n" + g + "\n" : "") + (pend || reqs ? "\n\u23F3 \u0427\u0435\u043A\u0430\u044E\u0442\u044C \u043D\u0430 \u0432\u0430\u0441: " + [pend ? "\u043C\u043E\u0434\u0435\u0440\u0430\u0446\u0456\u044F " + pend : "", reqs ? "\u0437\u0430\u044F\u0432\u043A\u0438 " + reqs : ""].filter(Boolean).join(", ") : "\n\u2705 \u041C\u043E\u0434\u0435\u0440\u0430\u0446\u0456\u044F \u0439 \u0437\u0430\u044F\u0432\u043A\u0438 \u0440\u043E\u0437\u0456\u0431\u0440\u0430\u043D\u0456");
    var to = users.filter(function(x) {
      return roleOf(x) === "admin";
    });
    if (to.length) sendMany(to.map(function(x) {
      return { chat_id: String(x.id), text, reply_markup: appButton("\u0410\u0434\u043C\u0456\u043D\u043A\u0430", prop("APP_URL") + "#admin") };
    }));
  }
  __name(weekDigestJob, "weekDigestJob");
  function cloudOn() {
    return prop("cloudOn") === "1" && !!prop("CLOUD_URL");
  }
  __name(cloudOn, "cloudOn");
  function cloudCall(sub, body) {
    body = body || {};
    body.key = prop("CLOUD_KEY");
    var r = UrlFetchApp.fetch(prop("CLOUD_URL") + "/cloud/" + sub, { method: "post", contentType: "application/json", payload: JSON.stringify(body), muteHttpExceptions: true });
    var j = parseJ(r.getContentText(), { error: r.getContentText().slice(0, 200) });
    if (j.error) throw new Error("Cloudflare: " + j.error);
    return j;
  }
  __name(cloudCall, "cloudCall");
  function cloudSheets() {
    var o = {};
    ss().getSheets().forEach(function(sh) {
      o[sh.getName()] = sh.getDataRange().getValues().map(function(row) {
        return row.map(function(v) {
          return v instanceof Date ? { $d: v.toISOString() } : v;
        });
      });
    });
    return o;
  }
  __name(cloudSheets, "cloudSheets");
  function cloudProps() {
    var P = PropertiesService.getScriptProperties().getProperties();
    ["cloudOn", "CLOUD_URL", "CLOUD_KEY"].forEach(function(k) {
      delete P[k];
    });
    return P;
  }
  __name(cloudProps, "cloudProps");
  function cloudIn(b) {
    if (!prop("CLOUD_KEY") || b.cloudKey !== prop("CLOUD_KEY")) return { error: "bad key" };
    try {
      if (b.cloudMirror) {
        Object.keys(b.cloudMirror).forEach(function(n) {
          cloudWrite(n, b.cloudMirror[n]);
        });
        return { ok: 1 };
      }
      if (b.cloudLoad) {
        var u = findUser(String(b.cloudLoad));
        if (!u) return { error: "no user" };
        u.role = roleOf(u);
        return buildD(u);
      }
      if (b.cloudPing) return { ok: 1, on: cloudOn() };
      if (b.cloudCopy) return cloudCopy();
      if (b.cloudStart) return cloudStart();
      if (b.cloudBack) return cloudBack();
    } catch (e) {
      return { error: String(e && e.message || e) };
    }
    return { error: "unknown" };
  }
  __name(cloudIn, "cloudIn");
  function cloudCopy() {
    var lock = LockService.getScriptLock();
    lock.waitLock(3e4);
    try {
      return cloudCall("import", { sheets: cloudSheets(), props: cloudProps(), replaceSheets: true, replaceProps: true });
    } finally {
      lock.releaseLock();
    }
  }
  __name(cloudCopy, "cloudCopy");
  function cloudStart() {
    var lock = LockService.getScriptLock(), r;
    lock.waitLock(3e4);
    try {
      r = cloudCall("import", { sheets: cloudSheets(), props: cloudProps(), replaceSheets: true, replaceProps: true, live: 1 });
      PropertiesService.getScriptProperties().setProperty("cloudOn", "1");
    } finally {
      lock.releaseLock();
    }
    var w = tgCall("setWebhook", { url: prop("CLOUD_URL"), allowed_updates: ["message"] });
    return { ok: 1, sheets: r.sheets, props: r.props, webhook: w };
  }
  __name(cloudStart, "cloudStart");
  function cloudBack() {
    cloudCall("mirror", { all: 1 });
    var r = cloudCall("export", {}), P = PropertiesService.getScriptProperties();
    Object.keys(r.props || {}).forEach(function(k) {
      if (["cloudOn", "CLOUD_URL", "CLOUD_KEY"].indexOf(k) < 0) P.setProperty(k, r.props[k]);
    });
    P.deleteProperty("cloudOn");
    cloudCall("stop", {});
    var w = tgCall("setWebhook", { url: prop("WEBAPP_URL"), allowed_updates: ["message"] });
    return { ok: 1, webhook: w };
  }
  __name(cloudBack, "cloudBack");
  function cloudWrite(name, list) {
    var sh = ss().getSheetByName(name);
    if (!sh) {
      sh = ss().insertSheet(name);
      sh.getRange(1, 1, sh.getMaxRows(), sh.getMaxColumns()).setNumberFormat("@");
    }
    var w = Math.max.apply(null, [1].concat(list.map(function(x) {
      return x.length;
    })));
    var v = list.map(function(x) {
      var o = x.map(function(c) {
        return c && typeof c === "object" && c.$d ? new Date(c.$d) : c === null || c === void 0 ? "" : c;
      });
      while (o.length < w) o.push("");
      return o;
    });
    sh.clearContents();
    if (v.length) sh.getRange(1, 1, v.length, w).setValues(v);
  }
  __name(cloudWrite, "cloudWrite");
  function setup() {
    Object.keys(SHEETS).forEach(sheet);
    if (!rows("Events").length) EVENTS_DEFAULT.forEach(function(e, i) {
      addRow("Events", {
        id: e.id,
        type: e.type,
        dow: e.dow.join(","),
        dates: e.dates.join(","),
        time: e.time,
        kind: e.kind,
        title_uk: e.title_uk,
        title_ru: e.title_ru,
        who_uk: e.who_uk || "",
        who_ru: e.who_ru || "",
        where_uk: e.where_uk || "",
        where_ru: e.where_ru || "",
        desc_uk: e.desc_uk || "",
        desc_ru: e.desc_ru || "",
        link: e.link || "",
        active: "1",
        order: String(i + 1)
      });
    });
    var have = rows("Settings").map(function(r) {
      return r.key;
    });
    Object.keys(SETTINGS_DEFAULT).forEach(function(k) {
      if (have.indexOf(k) < 0) addRow("Settings", { key: k, value: SETTINGS_DEFAULT[k] });
    });
    ScriptApp.getProjectTriggers().forEach(function(t) {
      if (t.getHandlerFunction() === "tick") ScriptApp.deleteTrigger(t);
    });
    ScriptApp.newTrigger("tick").timeBased().everyMinutes(15).create();
    var miss = ["BOT_TOKEN", "APP_URL", "ADMIN_IDS"].filter(function(k) {
      return !prop(k);
    });
    Logger.log(miss.length ? "\u0413\u043E\u0442\u043E\u0432\u043E, \u0430\u043B\u0435 \u043D\u0435 \u0437\u0430\u043F\u043E\u0432\u043D\u0435\u043D\u043E: " + miss.join(", ") : "\u0413\u043E\u0442\u043E\u0432\u043E. \u0422\u0435\u043F\u0435\u0440 Deploy \u2192 New deployment \u2192 Web app, \u0432\u043F\u0438\u0448\u0456\u0442\u044C WEBAPP_URL \u0456 \u0437\u0430\u043F\u0443\u0441\u0442\u0456\u0442\u044C connectBot().");
  }
  __name(setup, "setup");
  function connectBot() {
    var hook = prop("WEBAPP_URL");
    if (!/\/exec$/.test(hook)) throw new Error("\u0412\u043A\u0430\u0436\u0456\u0442\u044C WEBAPP_URL \u2014 \u0430\u0434\u0440\u0435\u0441\u0443 Web app, \u0449\u043E \u0437\u0430\u043A\u0456\u043D\u0447\u0443\u0454\u0442\u044C\u0441\u044F \u043D\u0430 /exec");
    Logger.log(JSON.stringify(tgCall("setWebhook", { url: hook, allowed_updates: ["message"], drop_pending_updates: true })));
    Logger.log(JSON.stringify(tgCall("setChatMenuButton", { menu_button: { type: "web_app", text: "\u0417\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043E\u043A", web_app: { url: prop("APP_URL") } } })));
    Logger.log(JSON.stringify(tgCall("setMyCommands", { commands: [{ command: "start", description: "\u0420\u0435\u0454\u0441\u0442\u0440\u0430\u0446\u0456\u044F / \u0432\u0456\u0434\u043A\u0440\u0438\u0442\u0438 \u0437\u0430\u0441\u0442\u043E\u0441\u0443\u043D\u043E\u043A" }] })));
    Logger.log(JSON.stringify(tgCall("getWebhookInfo", {})));
  }
  __name(connectBot, "connectBot");
  function checkBot() {
    Logger.log(JSON.stringify(tgCall("getWebhookInfo", {})));
  }
  __name(checkBot, "checkBot");
  ;
  return { doGet, publicOut, icsOut, doPost, out, prop, ss, sheet, rows, cell: cell2, rowValues, addRow, setRow, delRows, findUser, findBy, newId, parseJ, first, kyivDate, startOf, log, roleOf, has, srcOf, srcName, langOf, settingsAll, verifySigned, checkInit, claimJoin, contactFromApp, registerFromApp, handleApi, txt, needText, eventOut, eventByKey, occursOn, versesMap, clockTxt, clockSecs, sermonsOut, wayBuild, weekKey, bgMarks, bgHasLine, bingoOut, buildD, roomRow, roomCache, roomBuild, roomState, roomPut, roomOnline, roomView, roomsList, roomLive, roomAdd, roomSaveRow, roomSlow, callOf, callSave, callLinks, roomNotify, botName, takeInvite, applyInvite, onUpdate, contactKb, appButton, welcome, tgCall, send, sendMany, notifyRoles, minutesOf, verseOfDay, tick, verseJob, remindJob, onlineMark, quietLit, answeredNotify, prayDigestJob, srcCount, weekDigestJob, cloudOn, cloudCall, cloudSheets, cloudProps, cloudIn, cloudCopy, cloudStart, cloudBack, cloudWrite, setup, connectBot, checkBot };
}
__name(make, "make");

// src/index.js
var CORS = { "access-control-allow-origin": "*", "access-control-allow-methods": "GET,POST,OPTIONS", "access-control-allow-headers": "content-type" };
var json = /* @__PURE__ */ __name((o, st) => new Response(typeof o === "string" ? o : JSON.stringify(o), { status: st || 200, headers: Object.assign({ "content-type": "application/json; charset=utf-8" }, CORS) }), "json");
var CHUNK = 4e5;
function enc(k, v) {
  const raw = this[k];
  return raw instanceof Date ? { $d: raw.toISOString() } : v;
}
__name(enc, "enc");
var src_default = {
  async fetch(req, env) {
    if (req.method === "OPTIONS") return new Response(null, { headers: CORS });
    return env.CHURCH.get(env.CHURCH.idFromName("main")).fetch(req);
  },
  async scheduled(ev, env, ctx) {
    const stub = env.CHURCH.get(env.CHURCH.idFromName("main"));
    ctx.waitUntil(stub.fetch("https://do/cloud/cron", { method: "POST", body: JSON.stringify({ key: env.CLOUD_KEY }) }));
  }
};
var Church = class extends DurableObject {
  static {
    __name(this, "Church");
  }
  constructor(ctx, env) {
    super(ctx, env);
    this.env = env;
    this.wb = null;
    this.mem = /* @__PURE__ */ new Map();
    const sql = ctx.storage.sql;
    sql.exec("CREATE TABLE IF NOT EXISTS sheets (name TEXT, part INTEGER, data TEXT, PRIMARY KEY (name, part))");
    sql.exec("CREATE TABLE IF NOT EXISTS props (k TEXT PRIMARY KEY, v TEXT)");
    sql.exec("CREATE TABLE IF NOT EXISTS meta (k TEXT PRIMARY KEY, v TEXT)");
  }
  meta(k, v) {
    const sql = this.ctx.storage.sql;
    if (v === void 0) {
      const r = [...sql.exec("SELECT v FROM meta WHERE k = ?", k)];
      return r.length ? JSON.parse(r[0].v) : null;
    }
    sql.exec("INSERT OR REPLACE INTO meta (k, v) VALUES (?, ?)", k, JSON.stringify(v));
  }
  load() {
    if (this.wb) return;
    const sql = this.ctx.storage.sql, parts2 = {};
    for (const r of sql.exec("SELECT name, part, data FROM sheets ORDER BY name, part")) (parts2[r.name] = parts2[r.name] || []).push(r.data);
    const sheets = /* @__PURE__ */ new Map();
    for (const n in parts2) sheets.set(n, { rows: JSON.parse(parts2[n].join(""), (k, v) => revive(v)) });
    const props = /* @__PURE__ */ new Map();
    for (const r of sql.exec("SELECT k, v FROM props")) props.set(r.k, r.v);
    this.wb = { sheets, props, dirty: /* @__PURE__ */ new Set(), pdirty: /* @__PURE__ */ new Set(), dropped: /* @__PURE__ */ new Set(), remote: /* @__PURE__ */ new Set(), rops: [] };
  }
  // зберегти змінене (SQLite у Durable Object — синхронно й надійно) і позначити аркуші для копії в Google
  save() {
    const wb = this.wb, sql = this.ctx.storage.sql, mirror = new Set(this.meta("mirror") || []);
    for (const n of wb.dropped) sql.exec("DELETE FROM sheets WHERE name = ?", n);
    for (const n of wb.dirty) {
      sql.exec("DELETE FROM sheets WHERE name = ?", n);
      const s = wb.sheets.get(n);
      if (!s) continue;
      const txt = JSON.stringify(s.rows, enc);
      for (let i = 0, p = 0; i < txt.length; i += CHUNK, p++) sql.exec("INSERT INTO sheets (name, part, data) VALUES (?, ?, ?)", n, p, txt.slice(i, i + CHUNK));
      mirror.add(n);
    }
    for (const k of wb.pdirty) {
      if (wb.props.has(k)) sql.exec("INSERT OR REPLACE INTO props (k, v) VALUES (?, ?)", k, wb.props.get(k));
      else sql.exec("DELETE FROM props WHERE k = ?", k);
    }
    if (wb.dirty.size) this.meta("mirror", [...mirror]);
    wb.dirty.clear();
    wb.pdirty.clear();
    wb.dropped.clear();
  }
  // відкат: перечитати з SQLite, лише якщо запит щось змінив і впав
  rollback() {
    const w = this.wb;
    if (w && (w.dirty.size || w.pdirty.size || w.dropped.size)) this.wb = null;
  }
  // один «прогін» Code.gs: свіжий екземпляр; запити в інтернет (Telegram) — після відповіді
  api() {
    this.load();
    const run = { queue: [], triggers: [] };
    run.G = makeGlobals(this.wb, { queue: run.queue, mem: this.mem, prefetched: null, triggers: run.triggers });
    run.api = make(run.G);
    return run;
  }
  finish(run, ok) {
    if (ok) this.save();
    else this.rollback();
    if (!run.queue.length) return;
    if (run.queue.length > 25 && run.queue.every((q) => typeof q.o.payload !== "object")) {
      this.meta("outbox", (this.meta("outbox") || []).concat(run.queue));
      this.ctx.storage.setAlarm(Date.now() + 100);
    } else this.ctx.waitUntil(flushFetches(run.queue));
  }
  async alarm() {
    const q = this.meta("outbox") || [];
    if (!q.length) return;
    const part = q.slice(0, 200);
    this.meta("outbox", q.slice(200));
    await flushFetches(part);
    if (q.length > 200) this.ctx.storage.setAlarm(Date.now() + 500);
  }
  out(o) {
    if (o && o._text !== void 0) {
      const m = o._mime || "text/plain", ct = /json/.test(m) ? "application/json; charset=utf-8" : /calendar/.test(m) ? "text/calendar; charset=utf-8" : /html/.test(m) ? "text/html; charset=utf-8" : "text/plain; charset=utf-8";
      return new Response(o._text, { headers: Object.assign({ "content-type": ct }, CORS) });
    }
    return json(o);
  }
  async fetch(req) {
    const url = new URL(req.url), m = url.pathname.match(/^\/cloud\/(\w+)/);
    try {
      if (m) {
        const b = JSON.parse(await req.text() || "{}");
        if (!this.env.CLOUD_KEY || b.key !== this.env.CLOUD_KEY) return json({ error: "bad key" }, 403);
        return json(await this.admin(m[1], b));
      }
      if (req.method === "GET") {
        const run2 = this.api();
        const o2 = run2.api.doGet({ parameter: Object.fromEntries(url.searchParams) });
        this.finish(run2, true);
        return this.out(o2);
      }
      const body = await req.text();
      const run = this.api();
      const o = run.api.doPost({ postData: { contents: body } });
      this.finish(run, !/^\{"error":/.test(o && o._text || ""));
      return this.out(o);
    } catch (e) {
      this.rollback();
      return json({ error: String(e && e.message || e) });
    }
  }
  async admin(sub, b) {
    this.load();
    const wb = this.wb;
    if (sub === "cron") return this.cron();
    if (sub === "import") {
      const S = b.sheets || {};
      if (b.replaceSheets) {
        for (const n of [...wb.sheets.keys()]) if (!S[n]) {
          wb.sheets.delete(n);
          wb.dropped.add(n);
        }
      }
      Object.keys(S).forEach((n) => {
        wb.sheets.set(n, { rows: JSON.parse(JSON.stringify(S[n]), (k, v) => revive(v)) });
        wb.dirty.add(n);
      });
      if (b.props) {
        if (b.replaceProps) {
          for (const k of wb.props.keys()) wb.pdirty.add(k);
          wb.props.clear();
        }
        Object.keys(b.props).forEach((k) => {
          wb.props.set(k, String(b.props[k]));
          wb.pdirty.add(k);
        });
      }
      this.save();
      this.meta("mirror", []);
      this.meta("live", !!b.live);
      this.mem.clear();
      return { ok: 1, sheets: Object.keys(S).length, props: b.props ? Object.keys(b.props).length : 0 };
    }
    if (sub === "export") return { props: Object.fromEntries(wb.props) };
    if (sub === "stop") {
      this.meta("live", false);
      return { ok: 1 };
    }
    if (sub === "stat") return { sheets: [...wb.sheets.keys()].map((n) => [n, wb.sheets.get(n).rows.length]), props: wb.props.size, live: !!this.meta("live"), mirror: this.meta("mirror") || [], outbox: (this.meta("outbox") || []).length, lastCron: this.meta("lastCron") };
    if (sub === "mirror") return this.mirror(!!b.all);
    if (sub === "load") {
      const run = this.api(), A = run.api, u = A.findUser(String(b.uid));
      if (!u) {
        this.finish(run, false);
        return { error: "no user" };
      }
      u.role = A.roleOf(u);
      const r = A.buildD(u);
      this.finish(run, false);
      return r;
    }
    if (sub === "run") {
      const run = this.api(), fn = run.api[b.fn];
      const r = fn ? fn.apply(null, b.args || []) : { error: "no fn" };
      this.finish(run, !b.dry);
      return { ok: 1, r: r === void 0 ? null : r, sent: run.queue.length };
    }
    return { error: "unknown" };
  }
  // копія змінених аркушів у Google-таблицю (для перегляду й запасу)
  async mirror(all) {
    this.load();
    const wb = this.wb, gas = wb.props.get("WEBAPP_URL"), key = this.env.CLOUD_KEY;
    let names = all ? [...wb.sheets.keys()] : this.meta("mirror") || [];
    if (!gas || !names.length) return { ok: 1, sent: 0 };
    this.meta("mirror", []);
    let sent = 0;
    try {
      for (const n of names) {
        const s = wb.sheets.get(n);
        if (!s) {
          sent++;
          continue;
        }
        let r = await fetch(gas, { method: "POST", headers: { "content-type": "text/plain;charset=utf-8" }, body: JSON.stringify({ cloudKey: key, cloudMirror: { [n]: s.rows } }, enc), redirect: "manual" });
        if (r.status >= 300 && r.status < 400 && r.headers.get("location")) r = await fetch(r.headers.get("location"));
        const j = await r.json().catch(() => ({ error: "not json" }));
        if (j.error) throw new Error("Google: " + j.error);
        sent++;
      }
    } catch (e) {
      const m = new Set(this.meta("mirror") || []);
      names.slice(sent).forEach((n) => m.add(n));
      this.meta("mirror", [...m]);
      return { ok: 0, sent, error: String(e.message || e) };
    }
    return { ok: 1, sent };
  }
  // раз на 5 хв: розсилки (вірш дня, нагадування, підсумки) і копія в Google
  async cron() {
    if (!this.meta("live")) return { skipped: "not live" };
    const out = {}, run = this.api();
    try {
      run.api.tick();
      this.finish(run, true);
      out.tick = run.queue.length;
    } catch (e) {
      this.finish(run, false);
      out.tickErr = String(e.message || e);
    }
    out.mirror = await this.mirror(false);
    this.meta("lastCron", { at: (/* @__PURE__ */ new Date()).toISOString(), out });
    return out;
  }
};

// ../../../../tmp/claude-0/-home-user/0de8bc2d-0e33-59d6-8064-286e54115c2d/scratchpad/cf/wr/node_modules/wrangler/templates/middleware/middleware-ensure-req-body-drained.ts
var drainBody = /* @__PURE__ */ __name(async (request, env, _ctx, middlewareCtx) => {
  try {
    return await middlewareCtx.next(request, env);
  } finally {
    try {
      if (request.body !== null && !request.bodyUsed) {
        const reader = request.body.getReader();
        while (!(await reader.read()).done) {
        }
      }
    } catch (e) {
      console.error("Failed to drain the unused request body.", e);
    }
  }
}, "drainBody");
var middleware_ensure_req_body_drained_default = drainBody;

// ../../../../tmp/claude-0/-home-user/0de8bc2d-0e33-59d6-8064-286e54115c2d/scratchpad/cf/wr/node_modules/wrangler/templates/middleware/middleware-scheduled.ts
var scheduled = /* @__PURE__ */ __name(async (request, env, _ctx, middlewareCtx) => {
  const url = new URL(request.url);
  if (url.pathname === "/__scheduled") {
    const cron = url.searchParams.get("cron") ?? "";
    await middlewareCtx.dispatch("scheduled", { cron });
    return new Response("Ran scheduled event");
  }
  const resp = await middlewareCtx.next(request, env);
  if (request.headers.get("referer")?.endsWith("/__scheduled") && url.pathname === "/favicon.ico" && resp.status === 500) {
    return new Response(null, { status: 404 });
  }
  return resp;
}, "scheduled");
var middleware_scheduled_default = scheduled;

// ../../../../tmp/claude-0/-home-user/0de8bc2d-0e33-59d6-8064-286e54115c2d/scratchpad/cf/wr/node_modules/wrangler/templates/middleware/middleware-miniflare3-json-error.ts
function reduceError(e) {
  return {
    name: e?.name,
    message: e?.message ?? String(e),
    stack: e?.stack,
    cause: e?.cause === void 0 ? void 0 : reduceError(e.cause)
  };
}
__name(reduceError, "reduceError");
var jsonError = /* @__PURE__ */ __name(async (request, env, _ctx, middlewareCtx) => {
  try {
    return await middlewareCtx.next(request, env);
  } catch (e) {
    const error = reduceError(e);
    const body = JSON.stringify(error);
    const headers = {
      "Content-Type": "application/json",
      "MF-Experimental-Error-Stack": "true"
    };
    const encoded = encodeURIComponent(body);
    if (encoded.length <= 8192) {
      headers["MF-Experimental-Error-Stack-Payload"] = encoded;
    }
    return new Response(body, { status: 500, headers });
  }
}, "jsonError");
var middleware_miniflare3_json_error_default = jsonError;

// .wrangler/tmp/bundle-xLhmML/middleware-insertion-facade.js
var __INTERNAL_WRANGLER_MIDDLEWARE__ = [
  middleware_ensure_req_body_drained_default,
  middleware_scheduled_default,
  middleware_miniflare3_json_error_default
];
var middleware_insertion_facade_default = src_default;

// ../../../../tmp/claude-0/-home-user/0de8bc2d-0e33-59d6-8064-286e54115c2d/scratchpad/cf/wr/node_modules/wrangler/templates/middleware/common.ts
var __facade_middleware__ = [];
function __facade_register__(...args) {
  __facade_middleware__.push(...args.flat());
}
__name(__facade_register__, "__facade_register__");
function __facade_invokeChain__(request, env, ctx, dispatch, middlewareChain) {
  const [head, ...tail] = middlewareChain;
  const middlewareCtx = {
    dispatch,
    next(newRequest, newEnv) {
      return __facade_invokeChain__(newRequest, newEnv, ctx, dispatch, tail);
    }
  };
  return head(request, env, ctx, middlewareCtx);
}
__name(__facade_invokeChain__, "__facade_invokeChain__");
function __facade_invoke__(request, env, ctx, dispatch, finalMiddleware) {
  return __facade_invokeChain__(request, env, ctx, dispatch, [
    ...__facade_middleware__,
    finalMiddleware
  ]);
}
__name(__facade_invoke__, "__facade_invoke__");

// .wrangler/tmp/bundle-xLhmML/middleware-loader.entry.ts
var __Facade_ScheduledController__ = class ___Facade_ScheduledController__ {
  constructor(scheduledTime, cron, noRetry) {
    this.scheduledTime = scheduledTime;
    this.cron = cron;
    this.#noRetry = noRetry;
  }
  scheduledTime;
  cron;
  static {
    __name(this, "__Facade_ScheduledController__");
  }
  #noRetry;
  noRetry() {
    if (!(this instanceof ___Facade_ScheduledController__)) {
      throw new TypeError("Illegal invocation");
    }
    this.#noRetry();
  }
};
function wrapExportedHandler(worker) {
  if (__INTERNAL_WRANGLER_MIDDLEWARE__ === void 0 || __INTERNAL_WRANGLER_MIDDLEWARE__.length === 0) {
    return worker;
  }
  for (const middleware of __INTERNAL_WRANGLER_MIDDLEWARE__) {
    __facade_register__(middleware);
  }
  const fetchDispatcher = /* @__PURE__ */ __name(function(request, env, ctx) {
    if (worker.fetch === void 0) {
      throw new Error("Handler does not export a fetch() function.");
    }
    return worker.fetch(request, env, ctx);
  }, "fetchDispatcher");
  return {
    ...worker,
    fetch(request, env, ctx) {
      const dispatcher = /* @__PURE__ */ __name(function(type, init) {
        if (type === "scheduled" && worker.scheduled !== void 0) {
          const controller = new __Facade_ScheduledController__(
            Date.now(),
            init.cron ?? "",
            () => {
            }
          );
          return worker.scheduled(controller, env, ctx);
        }
      }, "dispatcher");
      return __facade_invoke__(request, env, ctx, dispatcher, fetchDispatcher);
    }
  };
}
__name(wrapExportedHandler, "wrapExportedHandler");
function wrapWorkerEntrypoint(klass) {
  if (__INTERNAL_WRANGLER_MIDDLEWARE__ === void 0 || __INTERNAL_WRANGLER_MIDDLEWARE__.length === 0) {
    return klass;
  }
  for (const middleware of __INTERNAL_WRANGLER_MIDDLEWARE__) {
    __facade_register__(middleware);
  }
  return class extends klass {
    #fetchDispatcher = /* @__PURE__ */ __name((request, env, ctx) => {
      this.env = env;
      this.ctx = ctx;
      if (super.fetch === void 0) {
        throw new Error("Entrypoint class does not define a fetch() function.");
      }
      return super.fetch(request);
    }, "#fetchDispatcher");
    #dispatcher = /* @__PURE__ */ __name((type, init) => {
      if (type === "scheduled" && super.scheduled !== void 0) {
        const controller = new __Facade_ScheduledController__(
          Date.now(),
          init.cron ?? "",
          () => {
          }
        );
        return super.scheduled(controller);
      }
    }, "#dispatcher");
    fetch(request) {
      return __facade_invoke__(
        request,
        this.env,
        this.ctx,
        this.#dispatcher,
        this.#fetchDispatcher
      );
    }
  };
}
__name(wrapWorkerEntrypoint, "wrapWorkerEntrypoint");
var WRAPPED_ENTRY;
if (typeof middleware_insertion_facade_default === "object") {
  WRAPPED_ENTRY = wrapExportedHandler(middleware_insertion_facade_default);
} else if (typeof middleware_insertion_facade_default === "function") {
  WRAPPED_ENTRY = wrapWorkerEntrypoint(middleware_insertion_facade_default);
}
var middleware_loader_entry_default = WRAPPED_ENTRY;
export {
  Church,
  __INTERNAL_WRANGLER_MIDDLEWARE__,
  middleware_loader_entry_default as default
};
//# sourceMappingURL=index.js.map
