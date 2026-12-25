// Telegram-бот: присланный email попадает на лист «Задача 2» этой таблицы.
// Токен хранится только в свойствах скрипта: BOT_TOKEN.
const SHEET = 'Задача 2';
const EMAIL = /[A-Z0-9._%+-]+@[A-Z0-9-]+(?:\.[A-Z0-9-]+)*\.[A-Z]{2,}/gi;
const props = () => PropertiesService.getScriptProperties();

// Запустить один раз после развёртывания веб-приложения (свойство WEBAPP_URL).
function setup() {
  const secret = Utilities.getUuid();
  props().setProperties({ SECRET: secret, SHEET_ID: SpreadsheetApp.getActive().getId() });
  getSheet_();
  const r = api_('setWebhook', {
    url: props().getProperty('WEBAPP_URL') + '?s=' + secret,
    allowed_updates: ['message'],
    drop_pending_updates: true,
  });
  Logger.log(r.getContentText());
}

function doPost(e) {
  // HtmlService отвечает кодом 200; ContentService дал бы редирект, и Telegram слал бы повторы.
  const ok = HtmlService.createHtmlOutput('ok');
  if (!e || !e.parameter.s || e.parameter.s !== props().getProperty('SECRET')) return ok;
  const u = JSON.parse(e.postData.contents);
  if (!u.message) return ok;

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const cache = CacheService.getScriptCache();
    if (cache.get('u' + u.update_id)) return ok;
    const text = u.message.text || '';
    const found = [...new Set((text.match(EMAIL) || []).map(x => x.toLowerCase()))];
    let answer = 'Не вижу email. Пришлите адрес в формате name@example.com';
    if (text.startsWith('/start')) {
      answer = 'Здравствуйте! Пришлите email, я сохраню его в таблицу.';
    } else if (found.length) {
      const sheet = getSheet_();
      const last = sheet.getLastRow();
      const old = last > 1 ? sheet.getRange(2, 2, last - 1, 1).getValues().flat() : [];
      const fresh = found.filter(x => !old.includes(x));
      fresh.forEach(x => sheet.appendRow([new Date(), x]));
      SpreadsheetApp.flush();
      answer = fresh.length ? 'Сохранил: ' + fresh.join(', ') : 'Этот email уже есть в таблице.';
    }
    cache.put('u' + u.update_id, '1', 21600);
    api_('sendMessage', { chat_id: u.message.chat.id, text: answer });
  } finally {
    lock.releaseLock();
  }
  return ok;
}

function getSheet_() {
  const book = SpreadsheetApp.openById(props().getProperty('SHEET_ID'));
  let sheet = book.getSheetByName(SHEET);
  if (!sheet) {
    sheet = book.insertSheet(SHEET);
    sheet.appendRow(['Когда', 'Email']);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function api_(method, payload) {
  return UrlFetchApp.fetch('https://api.telegram.org/bot' + props().getProperty('BOT_TOKEN') + '/' + method,
    { method: 'post', contentType: 'application/json', payload: JSON.stringify(payload), muteHttpExceptions: true });
}
