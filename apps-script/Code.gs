/**
 * NovaSkill · Тестовое задание LENIVINS.AI · v2 (надёжный вебхук + диагностика)
 * Google Apps Script: заполняет Google-таблицу итогами (лист «Задание №1»)
 * и принимает email от Telegram-бота в лист «Задача 2».
 *
 * КАК ЗАПУСТИТЬ (в таблице: Расширения → Apps Script):
 * 1. Вставьте этот код, впишите BOT_TOKEN и WEBAPP_URL в CONFIG.
 * 2. Выполните setup() (кнопка ▶) — создаются листы и итоги.
 * 3. Развернуть → Новое развёртывание → Веб-приложение:
 *    «Запуск от имени: я», «У кого есть доступ: Все». Скопируйте URL /exec.
 * 4. Впишите URL в CONFIG.WEBAPP_URL → сохраните → выполните setWebhook().
 * 5. Напишите боту /start и любой email — он появится на листе «Задача 2».
 *
 * ВАЖНО ПРИ ЛЮБОМ ИЗМЕНЕНИИ КОДА: Развернуть → Управление развёртываниями →
 * карандаш → Версия: НОВАЯ → Развернуть. Иначе вебхук работает на старом снапшоте.
 *
 * ДИАГНОСТИКА: getWebhookInfo() (очередь и ошибки Telegram), testDoPost()
 * (прогон логики без Telegram), doGet (откройте URL /exec в браузере — должно
 * показать {"ok":true}).
 */

var CONFIG = {
  BOT_TOKEN: 'PASTE_BOT_TOKEN_HERE',          // токен от @BotFather
  WEBAPP_URL: 'PASTE_WEBAPP_URL_HERE',        // URL развёртывания, заканчивается на /exec
  SITE_URL: 'https://libragoat.github.io/novaskillsoul/',
  REPO_URL: 'https://github.com/LibraGoat/novaskillsoul',
  SHEET_SUMMARY: 'Задание №1',
  SHEET_EMAILS: 'Задача 2',
  TIME_SPENT: 'уточняется в конце работы',    // фактическое время работы
  AI_TOOLS: 'Qwen Code (CLI-агент, модель Qwen3-Coder) — аналитика, вёрстка, JS, Apps Script; встроенный skill dataviz — палитра графиков'
};

var CONCLUSION =
  'Переходить к собственной команде стоит: за июнь–август поток тёплых контактов вырос на 91% ' +
  '(92 → 176/день), горячих заявок — на 100% (9 → 18/день), а аутсорс отвечает медианно за 8 ч 40 мин ' +
  'и отдаёт 65% первых касаний автоматике. Проблема не в численности (9,2 чел × 6,2 ч = 57 ч активности ' +
  'при потребности ~48 ч), а в вечернем покрытии: 64% лидов приходят в 18:30–22:30. Рекомендуем штат ' +
  '10 менеджеров при 5/2 (≈7 в смене) + 2–3 в резерве (итого 12–13), усиленную вечернюю смену и SLA ' +
  '≤ 15 минут на горячие заявки; аутсорс сохранить как флекс на 2 дня живых запусков (420–690 контактов).';

/* ---------- Создание и заполнение таблицы ---------- */

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var s1 = ss.getSheetByName(CONFIG.SHEET_SUMMARY);
  if (!s1) s1 = ss.insertSheet(CONFIG.SHEET_SUMMARY);
  s1.clear();
  s1.getRange('A1:B1').setValues([['Тестовое задание LENIVINS.AI — AI Intern Product Builder', '']]);
  s1.getRange('A1:B1').merge().setFontWeight('bold').setFontSize(13);
  s1.getRange('A2:B8').setValues([
    ['Параметр', 'Значение'],
    ['Ссылка на опубликованную страницу (Задание №1)', CONFIG.SITE_URL],
    ['Ссылка на исходный код', CONFIG.REPO_URL],
    ['Краткий вывод (стоит ли переходить и почему)', CONCLUSION],
    ['Фактическое время работы', CONFIG.TIME_SPENT],
    ['AI-инструменты и конструкторы', CONFIG.AI_TOOLS],
    ['Дата выполнения', Utilities.formatDate(new Date(), 'Europe/Moscow', 'dd.MM.yyyy')]
  ]);
  s1.getRange('A2:B2').setFontWeight('bold').setBackground('#c8f031');
  s1.setColumnWidth(1, 340);
  s1.setColumnWidth(2, 720);
  s1.getRange('B5').setWrap(true);
  s1.getRange('A2:B8').setBorder(true, true, true, true, true, true);

  ensureEmailSheet_();

  var def = ss.getSheetByName('Лист1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 2 && def.getLastRow() === 0) ss.deleteSheet(def);

  return 'Готово: листы «' + CONFIG.SHEET_SUMMARY + '» и «' + CONFIG.SHEET_EMAILS + '» созданы и заполнены.';
}

// Лёгкое создание листа email без UI-методов — безопасно внутри вебхука.
function ensureEmailSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var s2 = ss.getSheetByName(CONFIG.SHEET_EMAILS);
  if (!s2) {
    s2 = ss.insertSheet(CONFIG.SHEET_EMAILS);
    s2.appendRow(['Дата/время (MSK)', 'Email', 'Текст сообщения', 'Отправитель', 'Chat ID']);
    s2.getRange('A1:E1').setFontWeight('bold').setBackground('#c8f031');
    s2.setColumnWidth(1, 160);
    s2.setColumnWidth(2, 260);
    s2.setColumnWidth(3, 360);
  }
  return s2;
}

/* ---------- Telegram webhook ---------- */

function doGet() {
  // Откройте URL /exec в браузере: {"ok":true} = деплой живой и отвечает.
  return ok();
}

function doPost(e) {
  try {
    var update = JSON.parse(e.postData.contents);
    var msg = update.message || update.edited_message;
    if (!msg || !msg.text) return ok();

    var chatId = msg.chat.id;
    var text = String(msg.text).trim();
    var from = msg.from ? (msg.from.username ? '@' + msg.from.username : (msg.from.first_name || '')) : '';

    // Дедупликация: Telegram может повторно доставить то же обновление.
    // Отвечаем на каждый update_id ровно один раз — это гасит любой цикл приветствий.
    var uid = update.update_id;
    if (uid !== undefined) {
      var cache = CacheService.getScriptCache();
      if (cache.get('upd_' + uid)) {
        logWebhook_(uid, chatId, text, 'дубликат — пропущен');
        console.log('doPost: дубликат update_id=' + uid + ' — пропущен');
        return ok();
      }
      cache.put('upd_' + uid, '1', 21600);
    }
    logWebhook_(uid, chatId, text, 'обработан');
    console.log('doPost: update_id=' + uid + ' chat=' + chatId + ' text=' + text);

    if (/^\/start/.test(text)) {
      sendMessage(chatId,
        'Привет! Пришлите мне любой email — я сохраню его в Google-таблицу итогов ' +
        '(лист «Задача 2»). Например: test@example.com');
      return ok();
    }

    var emails = text.match(/[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}/g);
    if (emails && emails.length) {
      var sheet = ensureEmailSheet_();
      var now = Utilities.formatDate(new Date(), 'Europe/Moscow', 'dd.MM.yyyy HH:mm:ss');
      emails.forEach(function (email) {
        sheet.appendRow([now, email.toLowerCase(), text, from, String(chatId)]);
      });
      console.log('saved: ' + emails.join(', '));
      sendMessage(chatId, '✅ Сохранено в таблицу: ' + emails.join(', '));
    } else {
      sendMessage(chatId, 'Это не похоже на email 🤔 Пришлите адрес вида name@example.com — он попадёт в таблицу.');
    }
  } catch (err) {
    console.error('doPost error: ' + (err && err.stack ? err.stack : err));
  }
  // Всегда 200, иначе Telegram ретраит обновление бесконечно.
  return ok();
}

// Журнал входящих обновлений — лист «Лог вебхука» (создаётся автоматически).
function logWebhook_(uid, chatId, text, status) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var s = ss.getSheetByName('Лог вебхука');
    if (!s) {
      s = ss.insertSheet('Лог вебхука');
      s.appendRow(['Время (MSK)', 'update_id', 'chat_id', 'Текст', 'Статус']);
      s.getRange('A1:E1').setFontWeight('bold').setBackground('#c8f031');
    }
    s.appendRow([Utilities.formatDate(new Date(), 'Europe/Moscow', 'dd.MM HH:mm:ss'),
      String(uid), String(chatId), text, status]);
  } catch (e) { console.error('logWebhook: ' + e); }
}

function ok() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

function sendMessage(chatId, text) {
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + CONFIG.BOT_TOKEN + '/sendMessage', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ chat_id: chatId, text: text }),
    muteHttpExceptions: true
  });
  if (res.getResponseCode() !== 200) {
    console.error('sendMessage failed: ' + res.getResponseCode() + ' ' + res.getContentText());
  }
}

/* ---------- Управление вебхуком ---------- */

function setWebhook() {
  var url = CONFIG.WEBAPP_URL;
  if (!url || url.indexOf('/exec') === -1) {
    var auto = ScriptApp.getService().getUrl();
    if (auto && auto.indexOf('/exec') !== -1) url = auto;
  }
  console.log('setWebhook: ставлю URL = ' + url);
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + CONFIG.BOT_TOKEN + '/setWebhook', {
    method: 'post',
    contentType: 'application/json',
    // drop_pending_updates сбрасывает застрявшую очередь ретраев (лечит «бесконечный /start»)
    payload: JSON.stringify({ url: url, allowed_updates: ['message'], drop_pending_updates: true }),
    muteHttpExceptions: true
  });
  var body = res.getContentText();
  console.log('setWebhook ответ: ' + body);
  return body;
}

function getWebhookInfo() {
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + CONFIG.BOT_TOKEN + '/getWebhookInfo',
    { muteHttpExceptions: true });
  var body = res.getContentText();
  console.log('getWebhookInfo: ' + body);
  return body;
}

function deleteWebhook() {
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + CONFIG.BOT_TOKEN + '/deleteWebhook',
    { muteHttpExceptions: true });
  var body = res.getContentText();
  console.log('deleteWebhook ответ: ' + body);
  return body;
}

/* ---------- Диагностика ---------- */

// Полный HTTP-тест вебхука изнутри Google: POST на собственный /exec
// (UrlFetchApp корректно следует редиректам). Ожидание: HTTP 200, тело {"ok":true}.
// Побочный эффект: строка selftest-...@example.com на листе «Задача 2» — это тест.
function selfTestWebhook() {
  var url = CONFIG.WEBAPP_URL;
  if (!url || url.indexOf('/exec') === -1) url = ScriptApp.getService().getUrl();
  var payload = { update_id: Date.now(), message: {
    message_id: 1, chat: { id: 0, type: 'private' },
    from: { id: 0, first_name: 'SELF-TEST' }, text: 'selftest-' + Date.now() + '@example.com' } };
  var res = UrlFetchApp.fetch(url, {
    method: 'post', contentType: 'application/json',
    payload: JSON.stringify(payload), muteHttpExceptions: true, followRedirects: true
  });
  var report = 'selfTestWebhook: HTTP ' + res.getResponseCode() +
    ' | тело: ' + res.getContentText().substring(0, 200);
  console.log(report);
  return report;
}

// Показывает, КАКОЙ бот привязан к токену в CONFIG (username, id, имя).
// Сравните username с тем ботом, в котором вы переписываетесь!
function whoAmI() {
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + CONFIG.BOT_TOKEN + '/getMe',
    { muteHttpExceptions: true });
  var body = res.getContentText();
  console.log('whoAmI: ' + body);
  return body;
}

// Прогон логики вебхука без Telegram: имитирует /start и email.
// Ожидаемо: в логе 'saved: test@example.com', на листе «Задача 2» новая строка.
function testDoPost() {
  var fakeStart = { postData: { contents: JSON.stringify({
    message: { chat: { id: 0 }, from: { first_name: 'TEST' }, text: '/start' } }) } };
  var fakeEmail = { postData: { contents: JSON.stringify({
    message: { chat: { id: 0 }, from: { first_name: 'TEST' }, text: 'test@example.com' } }) } };
  doPost(fakeStart);
  doPost(fakeEmail);
  var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(CONFIG.SHEET_EMAILS);
  return 'testDoPost завершён. Строк на листе «' + CONFIG.SHEET_EMAILS + '»: ' +
    (sheet ? sheet.getLastRow() : 'лист не найден') +
    '. sendMessage в тесте шлёт в chat 0 и ожидаемо логирует ошибку 400 — это нормально.';
}