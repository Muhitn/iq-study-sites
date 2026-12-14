// IQ Study: заявки с сайтов + посещения сайта вебинара в эту Google-таблицу.
// Вставьте этот код в Расширения → Apps Script вместо старого, сохраните и обновите развертывание (см. ИНСТРУКЦИЯ.md).
var SHEET_NAME = 'Заявки';
var VISITS_SHEET = 'Посещения';
var TZ_OFFSET_HOURS = 5; // Астана, UTC+5
var DAY_END_HOUR = 21;   // «день» посещений длится с 21:00 до 21:00

function sheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(SHEET_NAME) || ss.insertSheet(SHEET_NAME);
  if (sh.getLastRow() === 0) sh.appendRow(['Дата и время (Астана)', 'День', 'Тип', 'Имя', 'Телефон', 'Тариф', 'Страница', 'utm_source', 'utm_campaign', 'utm_content']);
  return sh;
}
function visitsSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(VISITS_SHEET) || ss.insertSheet(VISITS_SHEET);
  if (sh.getLastRow() === 0) sh.appendRow(['Дата и время (Астана)', 'День (21:00–21:00)', 'Посетитель', 'Устройство', 'utm_source', 'utm_campaign', 'utm_content', 'Откуда пришёл']);
  return sh;
}
function astana_(d) { return new Date(d.getTime() + TZ_OFFSET_HOURS * 3600 * 1000); }
function dayKey_(d) { return Utilities.formatDate(astana_(d), 'UTC', 'yyyy-MM-dd'); }
// День посещений: визит в 21:30 13-го числа относится к 14-му (окно 13.12 21:00 – 14.12 21:00).
function visitDayKey_(d) { return Utilities.formatDate(new Date(astana_(d).getTime() + (24 - DAY_END_HOUR) * 3600 * 1000), 'UTC', 'yyyy-MM-dd'); }
function s_(v, max) { return String(v == null ? '' : v).slice(0, max || 200); }

function doPost(e) {
  var data = JSON.parse(e.postData.contents || '{}');
  var now = new Date();
  if (data.type === 'visit') {
    // Посещение: без блокировки, чтобы не мешать заявкам.
    visitsSheet_().appendRow([Utilities.formatDate(astana_(now), 'UTC', 'yyyy-MM-dd HH:mm:ss'), "'" + visitDayKey_(now), s_(data.vid, 40), s_(data.device, 20), s_(data.utm_source), s_(data.utm_campaign), s_(data.utm_content), s_(data.ref, 300)]);
    return ContentService.createTextOutput(JSON.stringify({ ok: true })).setMimeType(ContentService.MimeType.JSON);
  }
  var lock = LockService.getScriptLock(); lock.waitLock(10000);
  try {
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
  return ContentService.createTextOutput(JSON.stringify({ count: count, visits: 1 })).setMimeType(ContentService.MimeType.JSON);
}
