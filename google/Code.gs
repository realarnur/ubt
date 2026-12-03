/**
 * Арқан тартыс · оқушы нәтижелерін Google Кестеге жинау
 * Бұл кодты өзгертудің қажеті жоқ. Тек көшіріп, қойыңыз.
 */
var SHEET_NAME = 'Нәтижелер';
var HEADERS = [
  'Күні мен уақыты', 'Аты-жөні', 'Тақырып', 'Режим', 'Сұрақ саны',
  'Дұрыс', 'Қате', 'Пайыз (%)', 'Баға', 'Уақыт шегі', 'Үздік серия', 'Қате жауап берген сұрақтары'
];

// Оқушылар ашатын сілтеме: ойынды көрсетеді
function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('Арқан тартыс')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// GitHub сайтынан келген нәтижені қабылдайды
function doPost(e) {
  var data = {};
  try {
    data = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    data = {};
  }
  if (data && data.name) saveResult(data);
  return ContentService.createTextOutput('ok');
}

// Ойын аяқталғанда нәтижені кестеге жазады
function saveResult(r) {
  r = r || {};
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var sheet = getSheet_();
    if (r.id && alreadySaved_(sheet, r.id)) return true;
    sheet.appendRow([
      new Date(),
      clean_(r.name),
      clean_(r.topic),
      clean_(r.mode),
      num_(r.total),
      num_(r.correct),
      num_(r.wrong),
      num_(r.percent),
      clean_(r.grade),
      clean_(r.seconds),
      num_(r.best),
      clean_(r.mistakes)
    ]);
    var row = sheet.getLastRow();
    sheet.getRange(row, 1).setNumberFormat('dd.MM.yyyy HH:mm');
    sheet.getRange(row, 13).setValue(clean_(r.id)).setFontColor('#ffffff');
    return true;
  } finally {
    lock.releaseLock();
  }
}

function getSheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME, 0);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold').setBackground('#fff2cc');
    sheet.setColumnWidth(2, 200);
    sheet.setColumnWidth(3, 240);
    sheet.setColumnWidth(12, 520);
    sheet.getRange('L:L').setWrap(true);
  }
  return sheet;
}

// Бір нәтиже екі рет жазылмауы үшін
function alreadySaved_(sheet, id) {
  var last = sheet.getLastRow();
  if (last < 2) return false;
  var from = Math.max(2, last - 300);
  var ids = sheet.getRange(from, 13, last - from + 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (String(ids[i][0]) === String(id)) return true;
  return false;
}

function clean_(v) {
  v = String(v == null ? '' : v).slice(0, 20000);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

function num_(v) {
  var n = Number(v);
  return isFinite(n) ? n : '';
}
