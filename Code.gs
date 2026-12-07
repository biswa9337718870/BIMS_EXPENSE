/**
 * @OnlyCurrentDoc
 */
const SHEET_NAME = 'Transactions';
const HEADERS = ['id', 'date', 'particulars', 'byWhom', 'type', 'amount'];

const PREVIOUS_TRANSACTIONS = [
  ['1', '2026-12-05', 'Opening Balance', '', 'credit', 5000],
  ['2', '2026-12-05', 'Expense 1', '', 'debit', 4300],
  ['3', '2026-12-05', 'Expense 2', '', 'debit', 430],
  ['4', '2026-12-05', 'Expense 3', '', 'debit', 340],
  ['5', '2026-12-05', 'Expense 4', '', 'debit', 200]
];

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open this script from Extensions > Apps Script inside your Google Sheet.');
  let sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    PREVIOUS_TRANSACTIONS.forEach(row => sheet.appendRow(row));
  }
  return sheet;
}

function seedPreviousTransactions() {
  const sheet = getSheet_();
  if (sheet.getLastRow() <= 1) {
    if (sheet.getLastRow() === 0) sheet.appendRow(HEADERS);
    PREVIOUS_TRANSACTIONS.forEach(row => sheet.appendRow(row));
  }
}

function jsonOut_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function formatDateCell_(val) {
  if (Object.prototype.toString.call(val) === '[object Date]' && !isNaN(val.getTime())) {
    return Utilities.formatDate(val, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  const s = String(val || '').trim();
  if (/^\d{4}-\d{2}-\d{2}/.test(s)) return s.slice(0, 10);
  if (/\b(19|20)\d{2}\b/.test(s)) {
    const d = new Date(s);
    if (!isNaN(d.getTime())) {
      return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    }
  }
  return s.slice(0, 10);
}

function doGet() {
  try {
    const sheet = getSheet_();
    const rows = sheet.getDataRange().getValues();
    const entries = [];
    for (let i = 1; i < rows.length; i++) {
      const [id, date, particulars, byWhom, type, amount] = rows[i];
      if (!id && !particulars && !amount) continue;
      entries.push({
        id: String(id || (i + 1)),
        date: formatDateCell_(date),
        particulars: String(particulars || ''),
        byWhom: String(byWhom || ''),
        type: String(type || 'debit').toLowerCase() === 'credit' ? 'credit' : 'debit',
        amount: Number(amount) || 0
      });
    }
    return jsonOut_({ ok: true, entries });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const sheet = getSheet_();

    if (payload.action === 'add') {
      const item = payload.entry || {};
      const amount = Number(item.amount);
      if (!(amount > 0)) return jsonOut_({ ok: false, error: 'Invalid amount' });
      sheet.appendRow([
        String(item.id || Date.now()),
        String(item.date || ''),
        String(item.particulars || ''),
        String(item.byWhom || ''),
        item.type === 'credit' ? 'credit' : 'debit',
        Math.round(amount * 100) / 100
      ]);
      return jsonOut_({ ok: true });
    }

    if (payload.action === 'deleteOne') {
      const targetId = String(payload.id || '');
      const rows = sheet.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0] || (i + 1)) === targetId) {
          sheet.deleteRow(i + 1);
          return jsonOut_({ ok: true });
        }
      }
      return jsonOut_({ ok: false, error: 'Entry not found' });
    }

    if (payload.action === 'updateOne') {
      const item = payload.entry || {};
      const targetId = String(item.id || '');
      const amount = Number(item.amount);
      if (!targetId) return jsonOut_({ ok: false, error: 'Missing entry id' });
      if (!(amount > 0)) return jsonOut_({ ok: false, error: 'Invalid amount' });
      const rows = sheet.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0] || (i + 1)) === targetId) {
          sheet.getRange(i + 1, 1, 1, 6).setValues([[
            targetId,
            String(item.date || ''),
            String(item.particulars || ''),
            String(item.byWhom || ''),
            item.type === 'credit' ? 'credit' : 'debit',
            Math.round(amount * 100) / 100
          ]]);
          return jsonOut_({ ok: true });
        }
      }
      return jsonOut_({ ok: false, error: 'Entry not found' });
    }

    return jsonOut_({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return jsonOut_({ ok: false, error: err.message });
  } finally {
    lock.releaseLock();
  }
}

