// «Місто Світла» на Cloudflare: той самий Code.gs (church.js) у Durable Object, дані — у його SQLite.
// Схема як в ОСББ «Гавань». Google Apps Script лишається копією таблиці (раз на 5 хв) і запасним сервером.
//   POST /            — застосунок і бот Telegram (вебхук), як doPost
//   GET  /?ics=…|pub=1 — як doGet
//   POST /cloud/<дія> — службові дії з ключем CLOUD_KEY: import, export, stat, mirror, load, run
import { DurableObject } from 'cloudflare:workers';
import { makeGlobals, flushFetches, revive } from './gas.js';
import { make } from './church.js';

const CORS = { 'access-control-allow-origin': '*', 'access-control-allow-methods': 'GET,POST,OPTIONS', 'access-control-allow-headers': 'content-type' };
const json = (o, st) => new Response(typeof o === 'string' ? o : JSON.stringify(o), { status: st || 200, headers: Object.assign({ 'content-type': 'application/json; charset=utf-8' }, CORS) });
const CHUNK = 4e5;
function enc(k, v) { const raw = this[k]; return raw instanceof Date ? { $d: raw.toISOString() } : v; }

export default {
  async fetch(req, env) {
    if (req.method === 'OPTIONS') return new Response(null, { headers: CORS });
    return env.CHURCH.get(env.CHURCH.idFromName('main')).fetch(req);
  },
  async scheduled(ev, env, ctx) {
    const stub = env.CHURCH.get(env.CHURCH.idFromName('main'));
    ctx.waitUntil(stub.fetch('https://do/cloud/cron', { method: 'POST', body: JSON.stringify({ key: env.CLOUD_KEY }) }));
  }
};

export class Church extends DurableObject {
  constructor(ctx, env) {
    super(ctx, env);
    this.env = env; this.wb = null; this.mem = new Map();
    const sql = ctx.storage.sql;
    sql.exec('CREATE TABLE IF NOT EXISTS sheets (name TEXT, part INTEGER, data TEXT, PRIMARY KEY (name, part))');
    sql.exec('CREATE TABLE IF NOT EXISTS props (k TEXT PRIMARY KEY, v TEXT)');
    sql.exec('CREATE TABLE IF NOT EXISTS meta (k TEXT PRIMARY KEY, v TEXT)');
  }
  meta(k, v) {
    const sql = this.ctx.storage.sql;
    if (v === undefined) { const r = [...sql.exec('SELECT v FROM meta WHERE k = ?', k)]; return r.length ? JSON.parse(r[0].v) : null; }
    sql.exec('INSERT OR REPLACE INTO meta (k, v) VALUES (?, ?)', k, JSON.stringify(v));
  }
  load() {
    if (this.wb) return;
    const sql = this.ctx.storage.sql, parts = {};
    for (const r of sql.exec('SELECT name, part, data FROM sheets ORDER BY name, part')) (parts[r.name] = parts[r.name] || []).push(r.data);
    const sheets = new Map();
    for (const n in parts) sheets.set(n, { rows: JSON.parse(parts[n].join(''), (k, v) => revive(v)) });
    const props = new Map();
    for (const r of sql.exec('SELECT k, v FROM props')) props.set(r.k, r.v);
    this.wb = { sheets, props, dirty: new Set(), pdirty: new Set(), dropped: new Set(), remote: new Set(), rops: [] };
  }
  // зберегти змінене (SQLite у Durable Object — синхронно й надійно) і позначити аркуші для копії в Google
  save() {
    const wb = this.wb, sql = this.ctx.storage.sql, mirror = new Set(this.meta('mirror') || []);
    for (const n of wb.dropped) sql.exec('DELETE FROM sheets WHERE name = ?', n);
    for (const n of wb.dirty) {
      sql.exec('DELETE FROM sheets WHERE name = ?', n);
      const s = wb.sheets.get(n); if (!s) continue;
      const txt = JSON.stringify(s.rows, enc);
      for (let i = 0, p = 0; i < txt.length; i += CHUNK, p++) sql.exec('INSERT INTO sheets (name, part, data) VALUES (?, ?, ?)', n, p, txt.slice(i, i + CHUNK));
      mirror.add(n);
    }
    for (const k of wb.pdirty) {
      if (wb.props.has(k)) sql.exec('INSERT OR REPLACE INTO props (k, v) VALUES (?, ?)', k, wb.props.get(k));
      else sql.exec('DELETE FROM props WHERE k = ?', k);
    }
    if (wb.dirty.size) this.meta('mirror', [...mirror]);
    wb.dirty.clear(); wb.pdirty.clear(); wb.dropped.clear();
  }
  // відкат: перечитати з SQLite, лише якщо запит щось змінив і впав
  rollback() { const w = this.wb; if (w && (w.dirty.size || w.pdirty.size || w.dropped.size)) this.wb = null; }
  // один «прогін» Code.gs: свіжий екземпляр; запити в інтернет (Telegram) — після відповіді
  api() {
    this.load();
    const run = { queue: [], triggers: [] };
    run.G = makeGlobals(this.wb, { queue: run.queue, mem: this.mem, prefetched: null, triggers: run.triggers });
    run.api = make(run.G);
    return run;
  }
  finish(run, ok) {
    if (ok) this.save(); else this.rollback();
    if (!run.queue.length) return;
    // велика розсилка — частинами через alarm, щоб не впертися в ліміт часу одного запиту
    if (run.queue.length > 25 && run.queue.every(q => typeof q.o.payload !== 'object')) { this.meta('outbox', (this.meta('outbox') || []).concat(run.queue)); this.ctx.storage.setAlarm(Date.now() + 100); }
    else this.ctx.waitUntil(flushFetches(run.queue));
  }
  async alarm() {
    const q = this.meta('outbox') || [];
    if (!q.length) return;
    const part = q.slice(0, 200);
    this.meta('outbox', q.slice(200));
    await flushFetches(part);
    if (q.length > 200) this.ctx.storage.setAlarm(Date.now() + 500);
  }
  out(o) {
    if (o && o._text !== undefined) {
      const m = o._mime || 'text/plain', ct = /json/.test(m) ? 'application/json; charset=utf-8' : /calendar/.test(m) ? 'text/calendar; charset=utf-8' : /html/.test(m) ? 'text/html; charset=utf-8' : 'text/plain; charset=utf-8';
      return new Response(o._text, { headers: Object.assign({ 'content-type': ct }, CORS) });
    }
    return json(o);
  }
  async fetch(req) {
    const url = new URL(req.url), m = url.pathname.match(/^\/cloud\/(\w+)/);
    try {
      if (m) {
        const b = JSON.parse((await req.text()) || '{}');
        if (!this.env.CLOUD_KEY || b.key !== this.env.CLOUD_KEY) return json({ error: 'bad key' }, 403);
        return json(await this.admin(m[1], b));
      }
      if (req.method === 'GET') {
        const run = this.api();
        const o = run.api.doGet({ parameter: Object.fromEntries(url.searchParams) });
        this.finish(run, true);
        return this.out(o);
      }
      const body = await req.text();
      // повідомлення від Telegram приймаємо лише із секретом вебхука (інакше будь-хто міг би підробити «контакт» чи реєстрацію)
      if (/"update_id"\s*:/.test(body)) {
        this.load();
        const sec = this.wb.props.get('HOOK_SECRET');
        if (sec && req.headers.get('x-telegram-bot-api-secret-token') !== sec) return new Response('forbidden', { status: 403, headers: CORS });
      }
      const run = this.api();
      const o = run.api.doPost({ postData: { contents: body } });
      this.finish(run, !/^\{"error":/.test(o && o._text || ''));
      return this.out(o);
    } catch (e) {
      this.rollback();
      return json({ error: String(e && e.message || e) });
    }
  }
  async admin(sub, b) {
    this.load();
    const wb = this.wb;
    if (sub === 'cron') return this.cron();
    if (sub === 'import') {
      const S = b.sheets || {};
      if (b.replaceSheets) for (const n of [...wb.sheets.keys()]) if (!S[n]) { wb.sheets.delete(n); wb.dropped.add(n); }
      Object.keys(S).forEach(n => { wb.sheets.set(n, { rows: JSON.parse(JSON.stringify(S[n]), (k, v) => revive(v)) }); wb.dirty.add(n); });
      if (b.props) {
        if (b.replaceProps) { for (const k of wb.props.keys()) wb.pdirty.add(k); wb.props.clear(); }
        Object.keys(b.props).forEach(k => { wb.props.set(k, String(b.props[k])); wb.pdirty.add(k); });
      }
      this.save();
      this.meta('mirror', []);   // щойно прийшло з Google — копіювати назад нема чого
      this.meta('live', !!b.live);   // пробна копія — без розсилок і без копії в Google; cloudStart вмикає
      this.mem.clear();
      return { ok: 1, sheets: Object.keys(S).length, props: b.props ? Object.keys(b.props).length : 0 };
    }
    if (sub === 'export') return { props: Object.fromEntries(wb.props) };
    if (sub === 'stop') { this.meta('live', false); return { ok: 1 }; }   // повернулись на Google
    if (sub === 'stat') return { sheets: [...wb.sheets.keys()].map(n => [n, wb.sheets.get(n).rows.length]), props: wb.props.size, live: !!this.meta('live'), mirror: this.meta('mirror') || [], outbox: (this.meta('outbox') || []).length, lastCron: this.meta('lastCron') };
    if (sub === 'mirror') return this.mirror(!!b.all);
    if (sub === 'load') {   // звірка з Google: те саме, що бачить людина з цим id
      const run = this.api(), A = run.api, u = A.findUser(String(b.uid));
      if (!u) { this.finish(run, false); return { error: 'no user' }; }
      u.role = A.roleOf(u); const r = A.buildD(u);
      this.finish(run, false);
      return r;
    }
    if (sub === 'run') {
      const run = this.api(), fn = run.api[b.fn];
      const r = fn ? fn.apply(null, b.args || []) : { error: 'no fn' };
      this.finish(run, !b.dry);
      return { ok: 1, r: r === undefined ? null : r, sent: run.queue.length };
    }
    return { error: 'unknown' };
  }
  // копія змінених аркушів у Google-таблицю (для перегляду й запасу)
  async mirror(all) {
    this.load();
    const wb = this.wb, gas = wb.props.get('WEBAPP_URL'), key = this.env.CLOUD_KEY;
    let names = all ? [...wb.sheets.keys()] : (this.meta('mirror') || []);
    if (!gas || !names.length) return { ok: 1, sent: 0 };
    this.meta('mirror', []);
    let sent = 0;
    try {
      for (const n of names) {
        const s = wb.sheets.get(n); if (!s) { sent++; continue; }
        let r = await fetch(gas, { method: 'POST', headers: { 'content-type': 'text/plain;charset=utf-8' }, body: JSON.stringify({ cloudKey: key, cloudMirror: { [n]: s.rows } }, enc), redirect: 'manual' });
        if (r.status >= 300 && r.status < 400 && r.headers.get('location')) r = await fetch(r.headers.get('location'));
        const j = await r.json().catch(() => ({ error: 'not json' }));
        if (j.error) throw new Error('Google: ' + j.error);
        sent++;
      }
    } catch (e) {
      const m = new Set(this.meta('mirror') || []); names.slice(sent).forEach(n => m.add(n)); this.meta('mirror', [...m]);
      return { ok: 0, sent, error: String(e.message || e) };
    }
    return { ok: 1, sent };
  }
  // раз на 5 хв: розсилки (вірш дня, нагадування, підсумки) і копія в Google
  async cron() {
    if (!this.meta('live')) return { skipped: 'not live' };
    const out = {}, run = this.api();
    try { run.api.tick(); this.finish(run, true); out.tick = run.queue.length; }
    catch (e) { this.finish(run, false); out.tickErr = String(e.message || e); }
    out.mirror = await this.mirror(false);
    this.meta('lastCron', { at: new Date().toISOString(), out });
    return out;
  }
}
