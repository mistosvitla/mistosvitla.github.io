// Викладка воркера «Місто Світла» на Cloudflare через API (без wrangler).
//   CLOUDFLARE_API_TOKEN=… CLOUDFLARE_ACCOUNT_ID=… node cloud/deploy.js [--key <CLOUD_KEY>]
// Збирає src/church.js із server/Code.gs, завантажує модулі, ставить розклад (кожні 5 хв) і вмикає адресу *.workers.dev.
// --key потрібен лише першого разу (або щоб змінити ключ); інакше секрет лишається як був.
const fs = require('fs'), path = require('path');
require('./build.js');
const NAME = 'misto-svitla-api', ACC = process.env.CLOUDFLARE_ACCOUNT_ID, TOKEN = process.env.CLOUDFLARE_API_TOKEN || 'proxy-injected';
const API = 'https://api.cloudflare.com/client/v4/accounts/' + ACC + '/workers/scripts/' + NAME;
const H = { authorization: 'Bearer ' + TOKEN };
const ki = process.argv.indexOf('--key'), KEY = ki > 0 ? process.argv[ki + 1] : '';
async function call(method, url, body, headers) {
  const r = await fetch(url, { method, headers: Object.assign({}, H, headers || {}), body });
  const j = await r.json().catch(() => ({}));
  if (!j.success) throw new Error(method + ' ' + url.replace(API, '') + ': ' + JSON.stringify(j.errors || j).slice(0, 400));
  return j.result;
}
(async () => {
  if (!ACC) throw new Error('CLOUDFLARE_ACCOUNT_ID?');
  const cur = await fetch(API + '/settings', { headers: H }).then(r => r.json()).catch(() => ({}));
  const exists = !!cur.success;
  const meta = {
    main_module: 'index.js', compatibility_date: '2026-11-01',
    bindings: [{ type: 'durable_object_namespace', name: 'CHURCH', class_name: 'Church' }],
    keep_bindings: ['secret_text']
  };
  if (!exists) meta.migrations = { new_tag: 'v1', new_sqlite_classes: ['Church'] };
  const fd = new FormData();
  fd.append('metadata', new Blob([JSON.stringify(meta)], { type: 'application/json' }));
  for (const f of ['index.js', 'gas.js', 'church.js']) fd.append(f, new Blob([fs.readFileSync(path.join(__dirname, 'src', f))], { type: 'application/javascript+module' }), f);
  const up = await call('PUT', API, fd);
  console.log('uploaded', NAME, up.etag ? 'etag ' + up.etag.slice(0, 8) : '');
  if (KEY) { await call('PUT', API + '/secrets', JSON.stringify({ name: 'CLOUD_KEY', text: KEY, type: 'secret_text' }), { 'content-type': 'application/json' }); console.log('secret CLOUD_KEY set'); }
  await call('PUT', API + '/schedules', JSON.stringify([{ cron: '*/5 * * * *' }]), { 'content-type': 'application/json' });
  await call('POST', API + '/subdomain', JSON.stringify({ enabled: true }), { 'content-type': 'application/json' });
  const sub = await call('GET', 'https://api.cloudflare.com/client/v4/accounts/' + ACC + '/workers/subdomain');
  console.log('live: https://' + NAME + '.' + sub.subdomain + '.workers.dev');
})().catch(e => { console.error('DEPLOY FAILED:', e.message); process.exit(1); });
