/**
 * Telegram-бот: присланный email записывается на лист «Задача 2» этой таблицы.
 * Скрипт привязан к Google Таблице (Расширения → Apps Script).
 *
 * Настройка:
 * 1. Настройки проекта → Свойства скрипта: BOT_TOKEN (из @BotFather).
 * 2. Развернуть → Веб-приложение: запуск от моего имени, доступ «Все».
 * 3. Свойство WEBAPP_URL: адрес развёртывания, который заканчивается на /exec.
 * 4. Запустить функцию setup один раз.
 */
const SHEET_NAME = 'Задача 2';
const EMAIL_RE = /[a-z0-9][a-z0-9._%+-]*@(?:[a-z0-9](?:[a-z0-9-]*[a-z0-9])?\.)+[a-z]{2,}/gi;

function props_() { return PropertiesService.getScriptProperties(); }

function setup() {
  const p = props_();
  const url = p.getProperty('WEBAPP_URL');
  if (!p.getProperty('BOT_TOKEN') || !/\/exec$/.test(url || '')) {
    throw new Error('Заполните свойства BOT_TOKEN и WEBAPP_URL (адрес на /exec).');
  }
  if (!p.getProperty('HOOK_KEY')) p.setProperty('HOOK_KEY', Utilities.getUuid());
  sheet_();
  // Защита от чужого токена: проверяем имя бота и уже занятый вебхук.
  const me = tg_('getMe', {});
  if (!me.ok) throw new Error('Токен не принят: ' + me.description);
  console.log('Бот: @' + me.result.username);
  if (!/^iloyou/i.test(me.result.username)) throw new Error('Имя бота должно начинаться с iloyou.');
  const hook = tg_('getWebhookInfo', {}).result.url;
  if (hook && hook.indexOf(url) !== 0) throw new Error('У бота уже есть другой вебхук.');
  const res = tg_('setWebhook', {
    url: url + '?key=' + p.getProperty('HOOK_KEY'),
    allowed_updates: ['message'],
    drop_pending_updates: true,
    max_connections: 5,
  });
  console.log(res.ok ? 'Готово: вебхук подключён.' : 'Ошибка: ' + res.description);
}

function doPost(e) {
  // HtmlService отвечает кодом 200. ContentService делает редирект,
  // и Telegram присылал бы одно сообщение повторно.
  const done = HtmlService.createHtmlOutput('ok');
  if (!e || e.parameter.key !== props_().getProperty('HOOK_KEY')) return done;
  try {
    const update = JSON.parse(e.postData.contents);
    const cache = CacheService.getScriptCache();
    const id = 'u' + update.update_id;
    if (cache.get(id)) return done;
    cache.put(id, '1', 21600);
    if (update.message) handle_(update.message);
  } catch (err) {
    console.error(err.message);
  }
  return done;
}

function handle_(msg) {
  const text = msg.text || '';
  const reply = (t) => tg_('sendMessage', { chat_id: msg.chat.id, text: t });

  if (/^\/start/.test(text)) {
    return reply('Здравствуйте! Пришлите email, и я запишу его в таблицу.\n\nТаблица тестового задания открыта по ссылке, поэтому лучше использовать тестовый адрес.');
  }
  const emails = [...new Set((text.match(EMAIL_RE) || []).map((x) => x.toLowerCase()))];
  if (!emails.length) return reply('Не вижу здесь email. Пришлите адрес в виде name@example.com.');

  const added = save_(emails);
  const old = emails.filter((x) => !added.includes(x));
  reply([
    added.length ? 'Записал в таблицу: ' + added.join(', ') : '',
    old.length ? 'Уже есть в таблице: ' + old.join(', ') : '',
  ].filter(Boolean).join('\n'));
}

/** Добавляет только новые адреса и возвращает их. */
function save_(emails) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_();
    const n = sh.getLastRow() - 1;
    const known = new Set(n > 0 ? sh.getRange(2, 2, n, 1).getValues().map((r) => String(r[0]).toLowerCase()) : []);
    const fresh = emails.filter((x) => !known.has(x));
    if (fresh.length) {
      const now = Utilities.formatDate(new Date(), 'Europe/Moscow', 'dd.MM.yyyy HH:mm:ss');
      const range = sh.getRange(sh.getLastRow() + 1, 1, fresh.length, 2);
      range.setNumberFormat('@').setValues(fresh.map((x) => [now, x]));
      SpreadsheetApp.flush();
    }
    return fresh;
  } finally {
    lock.releaseLock();
  }
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) {
    sh.appendRow(['Дата и время (МСК)', 'Email']);
    sh.setFrozenRows(1);
  }
  return sh;
}

function tg_(method, payload) {
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + props_().getProperty('BOT_TOKEN') + '/' + method, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true,
  });
  return JSON.parse(res.getContentText());
}
