# Місто Світла — Telegram Mini App церкви

- Корень репозитория — само приложение (GitHub Pages): `index.html`, `devs.js`, `guide.js`, `en.js`, папки `bible/`, `books/`, `cards/`. Адрес: https://mistosvitla.github.io/ (репозиторий mistosvitla/mistosvitla.github.io; старый адрес anubisshaman.github.io/misto-svitla переадресует сюда)
- `server/` — Google Apps Script (`Code.gs`, `appsscript.json`). Секретов в коде нет: BOT_TOKEN, APP_URL, WEBAPP_URL, ADMIN_IDS лежат в Script properties.
- `tools/test-gs.js` — тесты сервера: `node tools/test-gs.js` должен напечатать `ALL GOOD`.
- Бот: @svitla_misto_bot. В `index.html` есть `var CONFIG={API_URL:'https://misto-svitla-api.gavanka.workers.dev',BOT_USERNAME:'svitla_misto_bot'}` — не стирать (с 02.12.2026 сервер на Cloudflare; Google /exec — запасной).
- Языки интерфейса: украинский, русский, английский (`x(uk,ru,en)`).
- После изменения `server/Code.gs`: вставить в Apps Script и сделать «Управление развертываниями → Новая версия».
- `cloud/` — тот же Code.gs на Cloudflare Workers (как в ОСББ «Гавань»): Durable Object `Church`, данные в его SQLite, раз в 5 мин копия в Google-таблицу и рассылки (`tick`). Адрес: https://misto-svitla-api.gavanka.workers.dev. После изменения Code.gs ещё и `NODE_USE_ENV_PROXY=1 CLOUDFLARE_ACCOUNT_ID=… node cloud/deploy.js`. Тесты на облачных перехідниках: `node tools/test-cloud.mjs`. Переключение (ключ CLOUD_KEY в Script properties): cloudCopy → cloudStart, назад — cloudBack.
- Владелец общается по-русски, коротко и просто.
