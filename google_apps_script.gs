/**
 * Общий обработчик номеров «Вывода из оборота».
 * Вставить в редактор Apps Script таблицы, сохранить, развернуть как веб-приложение.
 * Ключ CLOUD_KEY задаётся в свойствах скрипта. В ячейки таблицы ключ не пишется.
 */
var SHEETS = {
  numbers: "Нумерация документов",
  reserve: "Резервирование номеров",
  history: "История изменений"
};

var HEADERS = {
  "Нумерация документов": ["ИНН организации", "Товарная группа", "Последний использованный номер", "Следующий номер", "Дата изменения", "Пользователь", "Компьютер", "Статус"],
  "Резервирование номеров": ["Идентификатор операции", "ИНН", "Товарная группа", "Номер", "Статус", "Пользователь", "Компьютер", "Дата"],
  "История изменений": ["Дата", "Лист", "Что изменено", "Пользователь", "Компьютер"]
};

var ALL_SHEETS = [
  "Организации", "Склады", "Товарные группы", "Нумерация документов", "Вывод из оборота",
  "Отправленные документы", "Коды маркировки", "Журнал операций", "Пользователи",
  "История изменений", "Резервирование номеров"
];

var STATUSES = ["Зарезервирован", "Подписан", "Отправлен", "Принят ЧЗ", "Отклонён ЧЗ", "Отменён", "Требуется проверка"];

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var req = JSON.parse((e && e.postData && e.postData.contents) || "{}");
    var key = PropertiesService.getScriptProperties().getProperty("CLOUD_KEY") || "";
    if (!key || String(req.key || "") !== key) {
      return json_({ok: false, error: "нет доступа"});
    }
    var action = String(req.action || "");
    if (action === "ensure") return json_(ensure_());
    if (action === "peek") return json_(peek_(req));
    if (action === "reserve") return json_(reserve_(req));
    if (action === "status") return json_(status_(req));
    if (action === "raise_last") return json_(raise_(req));
    if (action === "set_next") return json_(setNext_(req));
    return json_({ok: false, error: "неизвестное действие"});
  } catch (err) {
    return json_({ok: false, error: String(err)});
  } finally {
    lock.releaseLock();
  }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function book_() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

function sheet_(name) {
  var ss = book_();
  var sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  return sh;
}

function ensure_() {
  var ss = book_();
  ALL_SHEETS.forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    if (HEADERS[name] && sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, HEADERS[name].length).setValues([HEADERS[name]]);
    }
  });
  ["Нумерация документов", "Резервирование номеров", "Коды маркировки"].forEach(function (name) {
    var sh = ss.getSheetByName(name);
    if (!sh) return;
    var protections = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    if (!protections.length) {
      var p = sh.protect().setDescription("Счётчики меняет только программа");
      p.setWarningOnly(false);
    }
  });
  return {ok: true, sheets: ALL_SHEETS};
}

function rows_(name) {
  var sh = sheet_(name);
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, sh.getLastColumn()).getValues();
}

function findNumberRow_(inn, pg) {
  var sh = sheet_(SHEETS.numbers);
  var data = rows_(SHEETS.numbers);
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === inn && String(data[i][1]) === pg) return {sheet: sh, row: i + 2, values: data[i]};
  }
  return {sheet: sh, row: 0, values: null};
}

function lastOf_(inn, pg) {
  var found = findNumberRow_(inn, pg);
  if (!found.values) return 0;
  var n = parseInt(found.values[2], 10);
  return isNaN(n) ? 0 : n;
}

function writeNumber_(inn, pg, last, user, computer, status) {
  var found = findNumberRow_(inn, pg);
  var line = [inn, pg, last, last + 1, stamp_(), user || "", computer || "", status || ""];
  if (found.row) found.sheet.getRange(found.row, 1, 1, line.length).setValues([line]);
  else found.sheet.appendRow(line);
  sheet_(SHEETS.history).appendRow([stamp_(), SHEETS.numbers, pg + " последний " + last, user || "", computer || ""]);
}

function stamp_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone() || "Europe/Moscow", "yyyy-MM-dd HH:mm:ss");
}

function pair_(req) {
  var inn = String(req.inn || "").replace(/\D/g, "");
  var pg = String(req.pg || "").trim();
  if (!inn || !pg) throw new Error("Нужны ИНН и товарная группа.");
  return {inn: inn, pg: pg};
}

function peek_(req) {
  var p = pair_(req);
  var last = lastOf_(p.inn, p.pg);
  return {ok: true, last: last, next: last + 1, inn: p.inn, pg: p.pg};
}

function reserve_(req) {
  var op = String(req.op_id || "").trim();
  if (!op) return {ok: false, error: "нет идентификатора операции"};
  var data = rows_(SHEETS.reserve);
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === op) {
      return {ok: true, number: Number(data[i][3]), status: String(data[i][4]), op_id: op, again: true};
    }
  }
  var p = pair_(req);
  var number = lastOf_(p.inn, p.pg) + 1;
  writeNumber_(p.inn, p.pg, number, req.user, req.computer, "Зарезервирован");
  sheet_(SHEETS.reserve).appendRow([op, p.inn, p.pg, number, "Зарезервирован", req.user || "", req.computer || "", stamp_()]);
  return {ok: true, number: number, status: "Зарезервирован", op_id: op, again: false, last: number, next: number + 1};
}

function status_(req) {
  var op = String(req.op_id || "");
  var status = String(req.status || "");
  if (STATUSES.indexOf(status) < 0) return {ok: false, error: "неизвестный статус"};
  var sh = sheet_(SHEETS.reserve);
  var data = rows_(SHEETS.reserve);
  for (var i = 0; i < data.length; i++) {
    if (String(data[i][0]) === op) {
      sh.getRange(i + 2, 5).setValue(status);
      return {ok: true, number: Number(data[i][3]), status: status, op_id: op};
    }
  }
  return {ok: false, error: "резерв не найден"};
}

function raise_(req) {
  var p = pair_(req);
  var want = parseInt(req.last, 10);
  if (isNaN(want)) return {ok: false, error: "нет номера"};
  var current = lastOf_(p.inn, p.pg);
  if (want > current) {
    writeNumber_(p.inn, p.pg, want, req.user, req.computer, "Сверен");
    current = want;
  }
  return {ok: true, last: current, next: current + 1};
}

function setNext_(req) {
  var p = pair_(req);
  var next = parseInt(req.next, 10);
  if (isNaN(next) || next < 1) return {ok: false, error: "номер должен быть больше нуля"};
  var current = lastOf_(p.inn, p.pg);
  if (next <= current && !req.force) {
    return {ok: false, error: "уже использован №" + current, last: current, next: current + 1};
  }
  writeNumber_(p.inn, p.pg, next - 1, req.user, req.computer, "Задан вручную");
  return {ok: true, last: next - 1, next: next};
}
