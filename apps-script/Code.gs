/**
 * NovaSkill · Тестовое задание LENIVINS.AI
 * Google Apps Script: заполняет Google-таблицу итогами (лист «Задание №1»)
 * и принимает email от Telegram-бота в лист «Задача 2».
 *
 * КАК ЗАПУСТИТЬ (в таблице: Расширения → Apps Script):
 * 1. Вставьте этот код, заменив BOT_TOKEN, SITE_URL, REPO_URL в CONFIG.
 * 2. Запустите функцию setup() (кнопка ▶) — создаются листы и итоги.
 * 3. Деплой: «Развернуть» → «Новое развёртывание» → тип «Веб-приложение»,
 *    «Запуск от имени: я», «Доступ: все». Скопируйте URL /exec.
 * 4. Вставьте URL в WEBAPP_URL ниже и запустите setWebhook().
 * 5. Напишите боту любой email — он появится на листе «Задача 2».
 */

var CONFIG = {
  BOT_TOKEN: 'PASTE_BOT_TOKEN_HERE',          // токен от @BotFather
  WEBAPP_URL: 'PASTE_WEBAPP_URL_HERE',        // URL развёртывания, заканчивается на /exec
  SITE_URL: 'PASTE_SITE_URL_HERE',            // ссылка на опубликованный лендинг
  REPO_URL: 'PASTE_REPO_URL_HERE',            // ссылка на репозиторий с кодом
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

  var s2 = ss.getSheetByName(CONFIG.SHEET_EMAILS);
  if (!s2) s2 = ss.insertSheet(CONFIG.SHEET_EMAILS);
  if (s2.getLastRow() === 0) {
    s2.appendRow(['Дата/время (MSK)', 'Email', 'Текст сообщения', 'Отправитель', 'Chat ID']);
    s2.getRange('A1:E1').setFontWeight('bold').setBackground('#c8f031');
    s2.setColumnWidth(1, 160);
    s2.setColumnWidth(2, 260);
    s2.setColumnWidth(3, 360);
  }

  // убрать дефутный пустой лист, если он остался единственным лишним
  var def = ss.getSheetByName('Лист1') || ss.getSheetByName('Sheet1');
  if (def && ss.getSheets().length > 2 && def.getLastRow() === 0) ss.deleteSheet(def);

  ss.setActiveSheet(s1);
  return 'Готово: листы «' + CONFIG.SHEET_SUMMARY + '» и «' + CONFIG.SHEET_EMAILS + '» созданы и заполнены.';
}

/* ---------- Telegram webhook ---------- */

function doPost(e) {
  try {
    var update = JSON.parse(e.postData.contents);
    var msg = update.message || update.edited_message;
    if (!msg || !msg.text) return ok();

    var chatId = msg.chat.id;
    var text = String(msg.text).trim();
    var from = msg.from ? (msg.from.username ? '@' + msg.from.username : (msg.from.first_name || '')) : '';

    if (/^\/start/.test(text)) {
      sendMessage(chatId,
        'Привет! Пришлите мне любой email — я сохраню его в Google-таблицу итогов ' +
        '(лист «Задача 2»). Например: test@example.com');
      return ok();
    }

    var emails = text.match(/[A-Za-z0-9._%+\-]+@[A-Za-z0-9.\-]+\.[A-Za-z]{2,}/g);
    if (emails && emails.length) {
      var ss = SpreadsheetApp.getActiveSpreadsheet();
      var sheet = ss.getSheetByName(CONFIG.SHEET_EMAILS);
      if (!sheet) { setup(); sheet = ss.getSheetByName(CONFIG.SHEET_EMAILS); }
      var now = Utilities.formatDate(new Date(), 'Europe/Moscow', 'dd.MM.yyyy HH:mm:ss');
      emails.forEach(function (email) {
        sheet.appendRow([now, email.toLowerCase(), text, from, String(chatId)]);
      });
      sendMessage(chatId, '✅ Сохранено в таблицу: ' + emails.join(', '));
    } else {
      sendMessage(chatId, 'Это не похоже на email 🤔 Пришлите адрес вида name@example.com — он попадёт в таблицу.');
    }
  } catch (err) {
    // не роняем вебхук: логируем и отвечаем 200
    console.error(err);
  }
  return ok();
}

function ok() {
  return ContentService.createTextOutput(JSON.stringify({ ok: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

function sendMessage(chatId, text) {
  UrlFetchApp.fetch('https://api.telegram.org/bot' + CONFIG.BOT_TOKEN + '/sendMessage', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ chat_id: chatId, text: text }),
    muteHttpExceptions: true
  });
}

/* ---------- Управление вебхуком ---------- */

function setWebhook() {
  var url = CONFIG.WEBAPP_URL;
  if (!url || url.indexOf('/exec') === -1) {
    var auto = ScriptApp.getService().getUrl();
    if (auto && auto.indexOf('/exec') !== -1) url = auto;
  }
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + CONFIG.BOT_TOKEN + '/setWebhook', {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify({ url: url, allowed_updates: ['message'] }),
    muteHttpExceptions: true
  });
  return res.getContentText();
}

function getWebhookInfo() {
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + CONFIG.BOT_TOKEN + '/getWebhookInfo',
    { muteHttpExceptions: true });
  return res.getContentText();
}

function deleteWebhook() {
  var res = UrlFetchApp.fetch('https://api.telegram.org/bot' + CONFIG.BOT_TOKEN + '/deleteWebhook',
    { muteHttpExceptions: true });
  return res.getContentText();
}