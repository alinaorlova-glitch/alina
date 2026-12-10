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


/**
 * Подготовка копии журнала для ПЗ №26 (вариант 18).
 * Запускать один раз из редактора Apps Script: prepareAnalysisPZ26.
 * Исходный лист «Журнал» не изменяется.
 * Если лист «Анализ_ПЗ26» уже существует, функция остановится,
 * чтобы не удалить ранее подготовленный анализ.
 */
function prepareAnalysisPZ26() {
  const spreadsheetId = SPREADSHEET_ID;
  const ss = SpreadsheetApp.openById(spreadsheetId);
  const source = ss.getSheetByName('Журнал');
  if (!source) throw new Error('Не найден исходный лист «Журнал».');

  if (ss.getSheetByName('Анализ_ПЗ26')) {
    throw new Error('Лист «Анализ_ПЗ26» уже существует. Удалите старую копию вручную, если хотите создать её заново.');
  }

  const analysis = source.copyTo(ss);
  analysis.setName('Анализ_ПЗ26');

  const lastCol = analysis.getLastColumn();
  if (!lastCol) throw new Error('В листе «Журнал» нет заголовков.');
  let headers = analysis.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(v => String(v).trim());
  const participantCol = headers.indexOf('Участников') + 1;
  if (!participantCol) throw new Error('В листе «Журнал» не найден столбец «Участников».');

  let noteCol = headers.indexOf('Примечание') + 1;
  if (!noteCol) {
    noteCol = headers.length + 1;
    analysis.getRange(1, noteCol).setValue('Примечание');
    headers.push('Примечание');
  }

  const col = name => headers.indexOf(name) + 1;
  const get = (row, name, fallback) => {
    const c = col(name);
    return c ? analysis.getRange(row, c).getValue() : fallback;
  };

  const originalLastRow = analysis.getLastRow();
  if (originalLastRow >= 2) {
    for (let r = 2; r <= originalLastRow; r++) {
      const existingNote = analysis.getRange(r, noteCol).getValue();
      if (!existingNote) analysis.getRange(r, noteCol).setValue('Исходная запись из ПЗ №25');
    }
  }

  let validCount = 0;
  for (let r = 2; r <= analysis.getLastRow(); r++) {
    const participant = analysis.getRange(r, participantCol).getValue();
    const topic = String(get(r, 'Тема', '') || '').toLowerCase();
    const department = String(get(r, 'Подразделение', '') || '').toLowerCase();
    const module = String(get(r, 'Модуль', '') || '').toLowerCase();
    const isTest = topic.includes('проверка записи') || topic.includes('тест') ||
      department.includes('тестовое подразделение') || module.includes('тест подключения');
    if (typeof participant === 'number' && participant >= 0 && !isTest) validCount++;
  }

  const trainingRows = [
    { topic: 'Повторный инструктаж по работе с инструментом', department: 'Учебная бригада № 2', participants: 4 },
    { topic: 'Электробезопасность', department: 'Технический участок', participants: 6 }
  ];
  let trainingIndex = 0;
  while (validCount < 5 && trainingIndex < trainingRows.length) {
    const item = trainingRows[trainingIndex++];
    const row = new Array(headers.length).fill('');
    const put = (name, value) => { const c = col(name); if (c) row[c - 1] = value; };
    put('Дата и время', new Date());
    put('Модуль', 'Вариант 18. Инструктажи по безопасности');
    put('Дата', new Date(2026, 11, 10));
    put('Тема', item.topic);
    put('Подразделение', item.department);
    put('Участников', item.participants);
    put('Примечание', 'Дополнительная учебная строка для достижения минимума 5 записей');
    analysis.appendRow(row);
    validCount++;
  }

  const anomalyRow = new Array(headers.length).fill('');
  const putAnomaly = (name, value) => { const c = col(name); if (c) anomalyRow[c - 1] = value; };
  putAnomaly('Дата и время', new Date());
  putAnomaly('Модуль', 'Вариант 18. Инструктажи по безопасности');
  putAnomaly('Дата', new Date(2026, 11, 10));
  putAnomaly('Тема', 'Проверка данных');
  putAnomaly('Подразделение', 'Учебная запись');
  putAnomaly('Участников', -2);
  putAnomaly('Примечание', 'Учебная аномалия');
  analysis.appendRow(anomalyRow);

  const finalRow = analysis.getLastRow();
  analysis.setFrozenRows(1);
  analysis.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#17365D').setFontColor('#FFFFFF');
  analysis.getRange(finalRow, 1, 1, headers.length).setBackground('#FEE2E2');
  analysis.getRange(finalRow, participantCol).setFontColor('#B91C1C').setFontWeight('bold');
  analysis.autoResizeColumns(1, headers.length);
  SpreadsheetApp.flush();

  Logger.log('Создан лист «Анализ_ПЗ26». Корректных строк: ' + validCount + '; учебная аномалия: строка ' + finalRow + ' (Участников = -2).');
}
