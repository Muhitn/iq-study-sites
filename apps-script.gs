// IQ Study: заявки с сайтов в эту Google-таблицу + счётчик регистраций за сегодня.
// Вставьте этот код в Расширения → Apps Script, сохраните и разверните как веб-приложение (см. ИНСТРУКЦИЯ.md).
var SHEET_NAME = 'Заявки';
var TZ_OFFSET_HOURS = 5; // Астана, UTC+5

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) sh.appendRow(['Дата и время (Астана)', 'День', 'Тип', 'Имя', 'Телефон', 'Тариф', 'Страница', 'utm_source', 'utm_campaign', 'utm_content']);
  return sh;
}
function astana_(d) { return new Date(d.getTime() + TZ_OFFSET_HOURS * 3600 * 1000); }
function dayKey_(d) { return Utilities.formatDate(astana_(d), 'UTC', 'yyyy-MM-dd'); }

function doPost(e) {
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
    var data = JSON.parse(e.postData.contents || '{}');
    var now = new Date();
    sheet_().appendRow([Utilities.formatDate(astana_(now), 'UTC', 'yyyy-MM-dd HH:mm:ss'), "'" + dayKey_(now), String(data.type || ''), String(data.name || ''), "'" + String(data.phone || ''), String(data.tariff || ''), String(data.page || ''), String(data.utm_source || ''), String(data.utm_campaign || ''), String(data.utm_content || '')]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  } finally { lock.releaseLock(); }
}

function doGet(e) {
  var today = dayKey_(new Date()), count = 0;
  var sh = sheet_(), n = sh.getLastRow();
  if (n > 1) {
    var rows = sh.getRange(2, 2, n - 1, 2).getValues(); // День, Тип
    for (var i = 0; i < rows.length; i++) if (String(rows[i][0]) === today && rows[i][1] === 'webinar') count++;
  }
  return ContentService.createTextOutput(JSON.stringify({ count: count })).setMimeType(ContentService.MimeType.JSON);
}
