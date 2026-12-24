# Місто Світла — Telegram Mini App церкви

- Корень репозитория — само приложение (GitHub Pages): `index.html`, `devs.js`, `guide.js`, `en.js`, папки `bible/`, `books/`, `cards/`. Адрес: https://mistosvitla.github.io/ (репозиторий mistosvitla/mistosvitla.github.io; старый адрес anubisshaman.github.io/misto-svitla переадресует сюда)
- `server/` — Google Apps Script (`Code.gs`, `appsscript.json`). Секретов в коде нет: BOT_TOKEN, APP_URL, WEBAPP_URL, ADMIN_IDS лежат в Script properties.
- `tools/test-gs.js` — тесты сервера: `node tools/test-gs.js` должен напечатать `ALL GOOD`.
- Бот: @svitla_misto_bot. В `index.html` есть `var CONFIG={API_URL:'https://misto-svitla-api.gavanka.workers.dev',BOT_USERNAME:'svitla_misto_bot'}` — не стирать (с 02.12.2026 сервер на Cloudflare; Google /exec — запасной).
- Языки интерфейса: украинский, русский, английский (`x(uk,ru,en)`).
- После изменения `server/Code.gs`: вставить в Apps Script и сделать «Управление развертываниями → Новая версия».
- `cloud/` — тот же Code.gs на Cloudflare Workers (как в ОСББ «Гавань»): `cloud/src/index.js` (Worker + Durable Object `Church`, данные в его SQLite), `cloud/src/gas.js` (перехідник), `cloud/build.js` (server/Code.gs → `cloud/src/church.js`, файл в git — собирать после каждой правки Code.gs), `cloud/wrangler.toml` (cron `*/5 * * * *`: копия в Google-таблицу и `tick` — вірш дня, нагадування, рассылки; в Google-версии тот же `tick` раз в 15 мин). Адрес: https://misto-svitla-api.gavanka.workers.dev.
  - Выкладка: `node cloud/deploy.js` (сам вызывает build.js, грузит через API Cloudflare без wrangler). Нужны `CLOUDFLARE_ACCOUNT_ID` и `CLOUDFLARE_API_TOKEN`; без токена работает только за прокси (`NODE_USE_ENV_PROXY=1`, токен подставляет прокси). `--key <CLOUD_KEY>` — только первый раз или чтобы сменить ключ.
  - Тесты на облачных перехідниках: `node tools/test-cloud.mjs` (тоже `ALL GOOD`). Переключение (ключ CLOUD_KEY в Script properties): cloudCopy → cloudStart, назад — cloudBack.
  - Бот на вебхуке с секретом: `hookSecret()` (Script property `HOOK_SECRET`, создаётся сам), `connectHook(url)`; Worker отвечает 403 на запросы без заголовка `X-Telegram-Bot-Api-Secret-Token`. Вебхук ставить только через `connectHook` (или `cloudStart`/`setup`): без секрета Telegram получит 403 и бот замолчит.
  - `cloud/.wrangler/` — временные файлы `wrangler dev`, в git не кладём (`.gitignore`).
- `app/` — лендинги с превью для ссылок: `app/index.html` (укр), `app/en/`, `app/ru/`, у каждого свой `og.jpg`.
- `img/` — фото заставки `sp-dawn|day|dusk|night.jpg` (CC0, источники в README) и 3D-Беня (`benya-3d.webp`, `img/benya/*.webp`, генератор `tools/benya-blender.py`, см. README).
- Нижняя панель: Сьогодні · Біблія · Провідник · Зростання · Молитва; слева от «Сьогодні» (свайп вправо) — «Розділи» (`more`), между вкладками — свайпы, как в «Гавани». Подэкраны (`SUBS`) возвращаются в родителя через `PARENT`.
- План чтения церкви на год (16.02.2027–15.02.2028, 365 дней): Біблія → План. Данные — одна и та же строка в `index.html` (`YP`) и `server/Code.gs` (`PLAN`), тест сверяет. Номера глав — как в CUV; `ypLocs` переводит их в нумерацию открытой Библии (псалмы у Огиенко и в Синодальном сдвинуты). Отметки — `state.yp`, вечернее сообщение бота в 21:00 на завтра — `planJob` (только тем, кто включил: `planOn`), ссылка `?startapp=plan`.
- План «Чотири Євангелія» (Біблія → План → Євангелія): 89 глав, старт в любой день, темп 1–3 главы; данные в `state.gp`, функции `gp*`, без сервера.
- Владелец общается по-русски, коротко и просто.
