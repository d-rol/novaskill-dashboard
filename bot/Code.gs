/**
 * Telegram-бот для тестового LENIVINS.AI (задача 2).
 * Пользователь присылает боту email → бот дописывает строку на лист «Задача 2» Google Таблицы.
 *
 * Где живёт: отдельный проект Google Apps Script (script.google.com), не привязанный к таблице,
 * чтобы при открытом доступе к таблице никто не увидел код и токен.
 *
 * Свойства скрипта (Настройки проекта → Свойства скрипта):
 *   BOT_TOKEN    — токен от @BotFather
 *   SHEET_ID     — id таблицы (часть ссылки между /d/ и /edit)
 *   WEB_APP_URL  — адрес веб-приложения после «Развернуть» (оканчивается на /exec)
 *
 * Порядок запуска: setup() → «Развернуть» как веб-приложение → setWebhook() → проверить ботом.
 */

const SHEET_TASK2 = 'Задача 2';
const SHEET_TASK1 = 'Задание №1';
const EMAIL_RE = /[A-Z0-9._%+\-]+@[A-Z0-9.\-]+\.[A-Z]{2,}/gi;

function prop_(name) {
  const v = PropertiesService.getScriptProperties().getProperty(name);
  if (!v) throw new Error('Не задано свойство скрипта ' + name);
  return v.trim();
}

function api_(method, payload) {
  const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + prop_('BOT_TOKEN') + '/' + method, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload || {}),
    muteHttpExceptions: true
  });
  return JSON.parse(res.getContentText());
}

function sheet_(name) {
  const ss = SpreadsheetApp.openById(prop_('SHEET_ID'));
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

/** Входящие обновления от Telegram (вебхук). */
function doPost(e) {
  try {
    if (e && e.postData && e.postData.contents) {
      handleUpdate_(JSON.parse(e.postData.contents));
    }
  } catch (err) {
    console.error(err);
  }
  return ContentService.createTextOutput('ok');
}

/** Открытие адреса веб-приложения в браузере — просто проверка, что оно живо. */
function doGet() {
  return ContentService.createTextOutput('Bot is running');
}

function handleUpdate_(update) {
  // Telegram может прислать одно и то же обновление повторно — пишем его только один раз.
  const cache = CacheService.getScriptCache();
  const key = 'upd_' + update.update_id;
  if (cache.get(key)) return;
  cache.put(key, '1', 21600);

  const msg = update.message || update.edited_message;
  if (!msg || !msg.chat) return;
  const chatId = msg.chat.id;
  const text = String(msg.text || '').trim();

  if (/^\/(start|help)\b/.test(text)) {
    reply_(chatId, 'Привет! Пришлите любой email — я запишу его в Google Таблицу на лист «Задача 2». Ответ приходит в течение минуты.');
    return;
  }

  const emails = text.match(EMAIL_RE);
  if (!emails) {
    reply_(chatId, 'Не вижу email в сообщении. Пришлите адрес вида name@example.com');
    return;
  }

  const user = msg.from || {};
  const who = user.username ? '@' + user.username : [user.first_name, user.last_name].filter(Boolean).join(' ');
  const unique = emails.map(function (m) { return m.toLowerCase(); })
    .filter(function (m, i, arr) { return arr.indexOf(m) === i; });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = sheet_(SHEET_TASK2);
    if (sh.getLastRow() === 0) sh.appendRow(['Дата и время', 'Email', 'Кто прислал', 'Chat ID']);
    unique.forEach(function (email) {
      sh.appendRow([new Date(), email, who, String(chatId)]);
    });
  } finally {
    lock.releaseLock();
  }

  reply_(chatId, (unique.length === 1 ? 'Записал в таблицу: ' : 'Записал в таблицу ' + unique.length + ' адреса: ') + unique.join(', ') + ' ✅');
}

function reply_(chatId, text) {
  api_('sendMessage', { chat_id: chatId, text: text });
}

/** 1. Один раз: готовит листы в таблице. */
function setup() {
  const ss = SpreadsheetApp.openById(prop_('SHEET_ID'));

  let t1 = ss.getSheetByName(SHEET_TASK1);
  if (!t1) {
    const first = ss.getSheets()[0];
    if (first.getLastRow() === 0 && ss.getSheets().length === 1) {
      t1 = first.setName(SHEET_TASK1);
    } else {
      t1 = ss.insertSheet(SHEET_TASK1, 0);
    }
  }

  const t2 = ss.getSheetByName(SHEET_TASK2) || ss.insertSheet(SHEET_TASK2);
  if (t2.getLastRow() === 0) {
    t2.appendRow(['Дата и время', 'Email', 'Кто прислал', 'Chat ID']);
  }
  t2.getRange('1:1').setFontWeight('bold');
  t2.setFrozenRows(1);
  t2.setColumnWidth(1, 160);
  t2.setColumnWidth(2, 240);
  t2.setColumnWidth(3, 160);

  console.log('Готово: листы «' + SHEET_TASK1 + '» и «' + SHEET_TASK2 + '» на месте.');
}

/** 2. После «Развернуть → Веб-приложение»: подключает бота к скрипту. */
function setWebhook() {
  const res = api_('setWebhook', {
    url: prop_('WEB_APP_URL'),
    allowed_updates: ['message', 'edited_message'],
    drop_pending_updates: true
  });
  console.log(JSON.stringify(res));
  api_('setMyCommands', { commands: [{ command: 'start', description: 'Как пользоваться ботом' }] });
  checkWebhook();
}

/** Проверка: что Telegram думает о вебхуке. */
function checkWebhook() {
  console.log(JSON.stringify(api_('getWebhookInfo'), null, 2));
}

/* ---------- Запасной режим: опрос раз в минуту вместо вебхука ----------
 * Нужен, только если вебхук не заработал (checkWebhook показывает ошибку,
 * а сообщения не доходят). Запустите startPolling(); вернуть вебхук — stopPolling(), затем setWebhook().
 */

function startPolling() {
  api_('deleteWebhook', { drop_pending_updates: false });
  stopPolling();
  ScriptApp.newTrigger('poll').timeBased().everyMinutes(1).create();
  poll();
  console.log('Опрос включён: бот проверяет сообщения раз в минуту.');
}

function stopPolling() {
  ScriptApp.getProjectTriggers()
    .filter(function (t) { return t.getHandlerFunction() === 'poll'; })
    .forEach(function (t) { ScriptApp.deleteTrigger(t); });
}

function poll() {
  const props = PropertiesService.getScriptProperties();
  const offset = Number(props.getProperty('OFFSET') || 0);
  const res = api_('getUpdates', { offset: offset, timeout: 0, allowed_updates: ['message', 'edited_message'] });
  if (!res.ok) { console.error(JSON.stringify(res)); return; }
  res.result.forEach(function (u) {
    try { handleUpdate_(u); } catch (err) { console.error(err); }
    props.setProperty('OFFSET', String(u.update_id + 1));
  });
}
