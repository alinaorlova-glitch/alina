/**
 * ПЗ №24–25 · Apps Script для Google Таблицы
 * Таблица: 1VAfCNIJtrY9G6HqRP9fCff__D1r7cotv4XKjcQj821w
 *
 * Поддерживает оба формата:
 * 1) ПЗ №25, модуль 4: JSON { module, fields } -> лист "Журнал".
 * 2) ПЗ №24, модули 1–3: форма с полем payload -> лист "Результаты".
 */

const SPREADSHEET_ID = '1VAfCNIJtrY9G6HqRP9fCff__D1r7cotv4XKjcQj821w';

function doGet() {
  return ContentService
    .createTextOutput('OK: Google Sheets API работает')
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    if (!e) throw new Error('Запрос не содержит данных.');

    let data;

    // ПЗ №24: старый дашборд отправляет JSON внутри поля HTML-формы payload.
    if (e.parameter && e.parameter.payload) {
      data = JSON.parse(e.parameter.payload);
    }
    // ПЗ №25: новый модуль отправляет JSON-тело fetch-запроса.
    else if (e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
    } else {
      throw new Error('Не получено тело запроса.');
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);

    // Формат ПЗ №25: отдельный журнал с динамическими столбцами формы.
    if (data && data.fields && typeof data.fields === 'object') {
      appendModule4Record_(ss, data);
    }
    // Формат ПЗ №24: сохранить результаты расчётных модулей на прежний лист.
    else if (data && (Object.prototype.hasOwnProperty.call(data, 'object') ||
                      Object.prototype.hasOwnProperty.call(data, 'result'))) {
      appendDashboardRecord_(ss, data);
    } else {
      throw new Error('Неверный формат данных.');
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'success' }))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (error) {
    console.error('doPost error: ' + error.message);
    return ContentService
      .createTextOutput(JSON.stringify({
        status: 'error',
        message: String(error.message)
      }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function appendModule4Record_(ss, data) {
  const sheetName = 'Журнал';
  let sheet = ss.getSheetByName(sheetName);
  const fields = data.fields;
  const baseHeaders = ['Дата и время', 'Модуль'];
  const neededHeaders = baseHeaders.concat(Object.keys(fields));

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.getRange(1, 1, 1, neededHeaders.length).setValues([neededHeaders]);
  } else if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    sheet.getRange(1, 1, 1, neededHeaders.length).setValues([neededHeaders]);
  } else {
    const existing = sheet
      .getRange(1, 1, 1, sheet.getLastColumn())
      .getValues()[0]
      .filter(String);
    const missing = neededHeaders.filter(header => existing.indexOf(header) === -1);
    if (missing.length) {
      sheet.getRange(1, sheet.getLastColumn() + 1, 1, missing.length)
        .setValues([missing]);
    }
  }

  const finalHeaders = sheet
    .getRange(1, 1, 1, sheet.getLastColumn())
    .getValues()[0];

  const row = finalHeaders.map(header => {
    if (header === 'Дата и время') return new Date();
    if (header === 'Модуль') return data.module || '—';
    return Object.prototype.hasOwnProperty.call(fields, header) ? fields[header] : '';
  });

  sheet.appendRow(row);
}

function appendDashboardRecord_(ss, data) {
  const sheetName = 'Результаты';
  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
  }

  const headers = ['Дата', 'Объект', 'Результат', 'Исходные данные'];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  } else {
    const current = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1))
      .getValues()[0];
    const missing = headers.filter(header => current.indexOf(header) === -1);
    if (missing.length) {
      sheet.getRange(1, sheet.getLastColumn() + 1, 1, missing.length)
        .setValues([missing]);
    }
  }

  sheet.appendRow([
    new Date(),
    data.object || 'Без названия',
    data.result == null ? '' : data.result,
    JSON.stringify(data.input || {})
  ]);
}
