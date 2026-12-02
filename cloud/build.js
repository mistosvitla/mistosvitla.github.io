// Збирає cloud/src/church.js із server/Code.gs: той самий код, сервіси Google підставляє cloud/src/gas.js.
// Запуск: node cloud/build.js (робить і cloud/deploy.js)
const fs = require('fs'), path = require('path');
const src = fs.readFileSync(path.join(__dirname, '..', 'server', 'Code.gs'), 'utf8');
const names = [...new Set([...src.matchAll(/^function\s+([A-Za-z_$][\w$]*)\s*\(/gm)].map(m => m[1]))];
const out = '// АВТОЗГЕНЕРОВАНО з server/Code.gs (node cloud/build.js) — не редагувати вручну\n' +
  'export function make(__G) {\n' +
  '  const { SpreadsheetApp, PropertiesService, CacheService, LockService, ContentService, HtmlService, UrlFetchApp, Utilities, ScriptApp, Logger } = __G;\n' +
  src + '\n;return { ' + names.join(', ') + ' };\n}\n';
fs.writeFileSync(path.join(__dirname, 'src', 'church.js'), out);
console.log('church.js: ' + names.length + ' functions, ' + Math.round(out.length / 1024) + ' KB');
