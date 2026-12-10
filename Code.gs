/**
 * Google Apps Script для ПЗ №24 и ПЗ №25 (вариант 18).
 * Одна Google Таблица, два отдельных листа:
 *   - Результаты: расчётные модули ПЗ №24;
 *   - Журнал: Модуль 4 «Инструктажи по безопасности» ПЗ №25.
 */

const SPREADSHEET_ID = '1VAfCNIJtrY9G6HqRP9fCff__D1r7cotv4XKjcQj821w';

function doGet() {
  return ContentService
    .createTextOutput('OK: Google Sheets API работает')
    .setMimeType(ContentService.MimeType.TEXT);
}

function doPost(e) {
  try {
    if (!e) throw new Error('Пустой запрос.');

    let data;

    // Поддержка прежнего варианта ПЗ №24, если данные приходят через поле payload.
    if (e.parameter && e.parameter.payload) {
      data = JSON.parse(e.parameter.payload);
    } else if (e.postData && e.postData.contents) {
      data = JSON.parse(e.postData.contents);
    } else {
      throw new Error('Не получено тело запроса.');
    }

    const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);

    // Мини-проект ПЗ №27–30: инженерный инструмент передаёт variant/toolName/inputs/results.
    if (data && data.toolName && data.inputs && data.results) {
      saveEngineeringRecord_(spreadsheet, data);
    }
    // ПЗ №25: модуль инструктажей передаёт объект { module, fields }.
    else if (data && data.fields && typeof data.fields === 'object') {
      saveBriefingRecord_(spreadsheet, data);
    }
    // ПЗ №24: старые расчётные модули передают object/result/input.
    else if (data && (Object.prototype.hasOwnProperty.call(data, 'object') ||
                      Object.prototype.hasOwnProperty.call(data, 'result'))) {
      saveDashboardResult_(spreadsheet, data);
    } else {
      throw new Error('Неверный формат данных.');
    }

    return ContentService
      .createTextOutput(JSON.stringify({ status: 'success' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (error) {
    console.error('doPost error: ' + error.message);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: String(error.message) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/** Добавляет поля инструктажа в отдельный лист «Журнал». */
function saveBriefingRecord_(spreadsheet, data) {
  const fields = data.fields;
  const participantCount = Number(fields['Участников']);

  if (!fields['Дата'] || !String(fields['Тема'] || '').trim() ||
      !String(fields['Подразделение'] || '').trim()) {
    throw new Error('Заполните дату, тему и подразделение.');
  }
  if (!Number.isInteger(participantCount) || participantCount < 0) {
    throw new Error('Количество участников должно быть целым числом ≥ 0.');
  }

  let sheet = spreadsheet.getSheetByName('Журнал');
  const headers = ['Дата и время', 'Модуль', 'Дата', 'Тема', 'Подразделение', 'Участников'];

  if (!sheet) {
    sheet = spreadsheet.insertSheet('Журнал');
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  } else {
    // Добавляем отсутствующие заголовки, не затрагивая существующие строки.
    const existing = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].filter(String);
    const missing = headers.filter(header => existing.indexOf(header) === -1);
    if (missing.length) {
      sheet.getRange(1, sheet.getLastColumn() + 1, 1, missing.length).setValues([missing]);
    }
  }

  const finalHeaders = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const row = finalHeaders.map(header => {
    if (header === 'Дата и время') return new Date();
    if (header === 'Модуль') return data.module || 'Вариант 18. Инструктажи по безопасности';
    return Object.prototype.hasOwnProperty.call(fields, header) ? fields[header] : '';
  });
  sheet.appendRow(row);
}

/** Сохраняет результаты прежнего дашборда ПЗ №24 на лист «Результаты». */
function saveDashboardResult_(spreadsheet, data) {
  let sheet = spreadsheet.getSheetByName('Результаты');
  const headers = ['Дата', 'Объект', 'Результат', 'Исходные данные'];

  if (!sheet) sheet = spreadsheet.insertSheet('Результаты');
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
  } else {
    const existing = sheet.getRange(1, 1, 1, Math.max(sheet.getLastColumn(), 1)).getValues()[0];
    const missing = headers.filter(header => existing.indexOf(header) === -1);
    if (missing.length) {
      sheet.getRange(1, sheet.getLastColumn() + 1, 1, missing.length).setValues([missing]);
    }
  }

  sheet.appendRow([
    new Date(),
    data.object || 'Без названия',
    data.result == null ? '' : data.result,
    JSON.stringify(data.input || {})
  ]);
}

/** Ручная проверка доступа к таблице из редактора Apps Script. */
function testSpreadsheetWrite() {
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet = spreadsheet.getSheetByName('Журнал');
  if (!sheet) {
    sheet = spreadsheet.insertSheet('Журнал');
    sheet.appendRow(['Дата и время', 'Модуль', 'Дата', 'Тема', 'Подразделение', 'Участников']);
    sheet.setFrozenRows(1);
  }
  sheet.appendRow([
    new Date(),
    'ТЕСТ ПОДКЛЮЧЕНИЯ',
    new Date(),
    'Проверка записи из Apps Script',
    'Тестовое подразделение',
    0
  ]);
  Logger.log('Тестовая строка добавлена на лист «Журнал».');
}

/** Сохраняет расчёт мини-проекта ПЗ №27–30 на отдельный лист. */
function saveEngineeringRecord_(spreadsheet, data) {
  let sheet = spreadsheet.getSheetByName('Инженерный_помощник');
  const headers = [
    'Дата и время',
    'Вариант',
    'Инструмент',
    'Входные данные (JSON)',
    'Результаты (JSON)',
    'Заключение',
    'Предупреждения'
  ];

  if (!sheet) {
    sheet = spreadsheet.insertSheet('Инженерный_помощник');
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  } else if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
  } else {
    const existing = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].filter(String);
    const missing = headers.filter(header => existing.indexOf(header) === -1);
    if (missing.length) {
      sheet.getRange(1, sheet.getLastColumn() + 1, 1, missing.length).setValues([missing]);
    }
  }

  sheet.appendRow([
    new Date(),
    data.variant || 18,
    data.toolName || 'Осадка фундамента',
    JSON.stringify(data.inputs || {}),
    JSON.stringify(data.results || {}),
    data.conclusion || '—',
    data.warnings || '—'
  ]);
}
