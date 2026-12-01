const SPREADSHEET_ID = '10hzyBEUpXIo3E8yQf-jmYiotIxU3f1kvVYVOFiu15xI';
const TZ = 'Asia/Hong_Kong';

function doGet(e) {
  try {
    requireToken_(e);
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const transactions = readRecords_(ss.getSheetByName('Transactions'), true);
    const budget = readRecords_(ss.getSheetByName('Budget'), false);
    return json_({ status: 'ok', transactions: transactions, budget: budget });
  } catch (err) {
    return json_({ status: 'error', message: String(err && err.message ? err.message : err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    requireToken_(e);
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    lock.waitLock(10000);

    if (body.action === 'append') {
      if (!Array.isArray(body.rows) || body.rows.length === 0) {
        throw new Error('rows 必須是非空陣列');
      }
      const sheet = ss.getSheetByName('Transactions');
      if (!sheet) throw new Error('找不到 Transactions 分頁');
      sheet.getRange(sheet.getLastRow() + 1, 1, body.rows.length, body.rows[0].length)
        .setValues(body.rows);
      return json_({ status: 'ok', appended: body.rows.length });
    }

    if (body.action === 'delete') {
      const row = Number(body.row_index);
      const sheet = ss.getSheetByName('Transactions');
      if (!sheet) throw new Error('找不到 Transactions 分頁');
      if (!Number.isInteger(row) || row < 2 || row > sheet.getLastRow()) {
        throw new Error('row_index 無效');
      }
      sheet.deleteRow(row);
      return json_({ status: 'ok', deleted_row: row });
    }

    throw new Error('不支援的 action');
  } catch (err) {
    return json_({ status: 'error', message: String(err && err.message ? err.message : err) });
  } finally {
    if (lock.hasLock()) lock.releaseLock();
  }
}

function requireToken_(e) {
  const expected = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  const supplied = e && e.parameter ? e.parameter.token : '';
  if (!expected) throw new Error('尚未設定 Script Property API_TOKEN');
  if (!supplied || supplied !== expected) throw new Error('未授權的請求');
}

function readRecords_(sheet, includeSheetRow) {
  if (!sheet) throw new Error('找不到必要的工作表');
  const values = sheet.getDataRange().getValues();
  if (!values.length) return [];
  const headers = values[0].map(function (value) { return String(value).trim(); });
  return values.slice(1).map(function (row, index) {
    const record = {};
    headers.forEach(function (header, column) {
      if (!header) return;
      let value = row[column];
      if (value instanceof Date) {
        value = Utilities.formatDate(value, TZ, 'yyyy-MM-dd');
      }
      record[header] = value;
    });
    if (includeSheetRow) record.SheetRow = index + 2;
    return record;
  }).filter(function (record) {
    return Object.keys(record).some(function (key) { return key !== 'SheetRow' && record[key] !== ''; });
  });
}

function json_(object) {
  return ContentService.createTextOutput(JSON.stringify(object))
    .setMimeType(ContentService.MimeType.JSON);
}
