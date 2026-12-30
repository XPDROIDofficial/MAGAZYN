/**
 * MAGAZYN — jednolity punkt zapisu przez Google Apps Script.
 * Wymagania: projekt powiązany z arkuszem magazynowym, LockService,
 * Script property SECRET_KEY oraz opcjonalne ARKUSZ1_NAME/HISTORIA_NAME.
 */

function props_() {
  return PropertiesService.getScriptProperties();
}

function secretKey_() {
  return props_().getProperty('SECRET_KEY') || '';
}

function arkusz1Name_() {
  return props_().getProperty('ARKUSZ1_NAME') || 'Arkusz1';
}

function historiaName_() {
  return props_().getProperty('HISTORIA_NAME') || 'HISTORIA_OPERACJI';
}

function opLogName_() {
  return props_().getProperty('OP_LOG_NAME') || 'USTAWIENIA';
}

function normCode_(x) {
  return String(x === null || x === undefined ? '' : x).trim().replace(/ /g, '').toUpperCase();
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function ensureSheet_(ss, name, headers) {
  var sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  }
  return sheet;
}

function opLogSheet_(ss) {
  return ensureSheet_(ss, opLogName_(), ['KLUCZ', 'WARTOŚĆ', 'OPIS']);
}

function historySheet_(ss) {
  return ensureSheet_(ss, historiaName_(), [
    'Data i godzina', 'Typ operacji', 'ID Dokumentu', 'Kod części', 'Nazwa części',
    'Magazyn', 'Ilość', 'Stan po operacji', 'Stanowisko'
  ]);
}

function checkKey_(payload) {
  var expected = secretKey_();
  if (!expected) return 'SECRET_KEY_NIEUSTAWIONY';
  if (!payload || payload.key !== expected) return 'NIEPRAWIDLOWY_KLUCZ';
  return null;
}

function doPost(e) {
  try {
    var payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    var keyError = checkKey_(payload);
    if (keyError) return json_({ ok: false, error: keyError });
    if (payload.action === 'find') return json_(actionFind_(payload));
    if (payload.action === 'nextDoc') return json_(actionNextDoc_(payload));
    if (payload.action === 'apply') return json_(actionApply_(payload));
    return json_({ ok: false, error: 'NEZNANA_AKCJA' });
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

function findPartRow_(ss, code) {
  var sheet = ss.getSheetByName(arkusz1Name_());
  if (!sheet) throw new Error('BRAK_ARKUSZA_ARKUSZ1');
  var values = sheet.getDataRange().getValues();
  var target = normCode_(code);
  for (var i = 1; i < values.length; i++) {
    if (normCode_(values[i][0]) === target) {
      return { sheet: sheet, row: i + 1, values: values[i] };
    }
  }
  return null;
}

function actionFind_(payload) {
  var part = findPartRow_(SpreadsheetApp.getActiveSpreadsheet(), payload.code);
  if (!part) return { ok: false, error: 'BRAK_CZESCI', code: payload.code };
  return { ok: true, row: part.row, values: part.values };
}

function actionNextDoc_(payload) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var prefix = String(payload.prefix || 'WYD');
    var maxN = 0;
    if (payload.sheet) {
      var sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(payload.sheet);
      if (sh) {
        var values = sh.getDataRange().getValues();
        for (var i = 1; i < values.length; i++) {
          var id = String(values[i][0] || '');
          if (id.indexOf(prefix + '-') === 0) {
            var n = parseInt(id.substring(prefix.length + 1), 10);
            if (!isNaN(n) && n > maxN) maxN = n;
          }
        }
      }
    }
    var key = 'DOC_COUNTER_' + prefix;
    var stored = parseInt(props_().getProperty(key) || '0', 10) || 0;
    var next = Math.max(maxN, stored) + 1;
    props_().setProperty(key, String(next));
    return { ok: true, next: next, id: prefix + '-' + next };
  } finally {
    lock.releaseLock();
  }
}

function findOpRow_(ss, opId) {
  var sheet = opLogSheet_(ss);
  var values = sheet.getDataRange().getValues();
  var key = 'OP_ID_' + opId;
  for (var i = 1; i < values.length; i++) {
    if (String(values[i][0] || '') === key) {
      return { sheet: sheet, row: i + 1, values: values[i] };
    }
  }
  return null;
}

function createOpRow_(ss, opId, record) {
  var sheet = opLogSheet_(ss);
  sheet.appendRow(['OP_ID_' + opId, 'IN_PROGRESS', JSON.stringify(record)]);
  return { sheet: sheet, row: sheet.getLastRow(), values: ['OP_ID_' + opId, 'IN_PROGRESS', JSON.stringify(record)] };
}

function saveOpRow_(opRow, status, record) {
  opRow.sheet.getRange(opRow.row, 2, 1, 2).setValues([[status, JSON.stringify(record)]]);
}

function rowKey_(row) {
  var values = [];
  for (var i = 0; i < row.length; i++) {
    values.push(String(row[i] === null || row[i] === undefined ? '' : row[i]));
  }
  while (values.length && values[values.length - 1] === '') values.pop();
  return values.join('\u001f');
}

function findExactRow_(sheet, wanted) {
  if (!sheet || !wanted) return false;
  var values = sheet.getDataRange().getValues();
  var key = rowKey_(wanted);
  for (var i = 1; i < values.length; i++) {
    if (rowKey_(values[i]) === key) return true;
  }
  return false;
}

function appendRowOnce_(sheet, row) {
  if (!findExactRow_(sheet, row)) sheet.appendRow(row);
}

function numberValue_(value) {
  if (value === null || value === undefined || value === '') return 0;
  var n = Number(value);
  return isFinite(n) ? n : 0;
}

function sameNumber_(a, b) {
  return Math.abs(numberValue_(a) - numberValue_(b)) < 0.000001;
}

function statesBefore_(part) {
  var states = {};
  for (var col = 3; col <= 6; col++) {
    states[col] = numberValue_(part.values[col - 1]);
  }
  return states;
}

function actionApply_(payload) {
  var opId = String(payload.op_id || '');
  if (!opId) return { ok: false, error: 'OP_ID_WYMAGANY' };

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var opRow = findOpRow_(ss, opId);
    if (opRow && opRow.values[1] === 'DONE') {
      return { ok: true, already: true, op_id: opId };
    }

    var record = null;
    if (opRow) {
      try {
        record = JSON.parse(opRow.values[2] || 'null');
      } catch (err) {
        record = null;
      }
    }
    if (record && record.payload) payload = record.payload;

    var unwritten = payload.niewpisane === true;
    var part = null;
    if (!unwritten) {
      part = findPartRow_(ss, payload.code);
      if (!part) return { ok: false, error: 'BRAK_CZESCI', code: payload.code };
    }

    var before = {};
    var after = {};
    if (unwritten) {
      before = {};
      after = {};
    } else if (record && record.before && record.after) {
      before = record.before;
      after = record.after;
    } else {
      var deltas = {};
      var changes = payload.changes || [];
      for (var i = 0; i < changes.length; i++) {
        var col = parseInt(changes[i].col, 10);
        var delta = Number(changes[i].delta);
        if (!col || col < 1 || col > part.values.length || !isFinite(delta)) {
          return { ok: false, error: 'BADNA_KOLUMNA', col: changes[i].col };
        }
        deltas[col] = (deltas[col] || 0) + delta;
      }
      for (var colKey in deltas) {
        var column = parseInt(colKey, 10);
        var current = numberValue_(part.values[column - 1]);
        var next = current + deltas[colKey];
        if (next < 0) {
          return {
            ok: false,
            error: 'ZA_MALY_STAN',
            col: column,
            current: current,
            delta: deltas[colKey],
            states: statesBefore_(part)
          };
        }
        before[column] = current;
        after[column] = next;
      }
    }

    var docSheet = null;
    if (payload.doc_sheet) {
      docSheet = ss.getSheetByName(payload.doc_sheet);
      if (!docSheet) return { ok: false, error: 'BRAK_ARKUSZA_DOKUMENTU: ' + payload.doc_sheet };
    }
    var histSheet = historySheet_(ss);
    var historyCol = payload.history_col ? parseInt(payload.history_col, 10) : 0;
    if (unwritten) historyCol = 0;
    if (!unwritten && payload.history_col && (!historyCol || historyCol < 1)) {
      return { ok: false, error: 'BADNA_KOLUMNA', col: payload.history_col };
    }
    if (payload.history_row && (!Array.isArray(payload.history_row) || payload.history_row.length !== 9)) {
      return { ok: false, error: 'BADNA_HISTORIA' };
    }
    var stockWriteNeeded = false;
    for (var afterKey in after) {
      var afterCol = parseInt(afterKey, 10);
      var currentAfter = numberValue_(part.values[afterCol - 1]);
      if (sameNumber_(currentAfter, after[afterKey])) continue;
      if (!sameNumber_(currentAfter, before[afterKey])) {
        return { ok: false, error: 'STAN_ZMIENIONY', col: afterCol, current: currentAfter };
      }
      stockWriteNeeded = true;
    }

    if (!opRow) {
      record = { payload: payload, before: before, after: after };
      opRow = createOpRow_(ss, opId, record);
    } else if (!record) {
      record = { payload: payload, before: before, after: after };
      saveOpRow_(opRow, 'IN_PROGRESS', record);
    }

    if (stockWriteNeeded) {
      var updatedRow = part.values.slice();
      for (var writeKey in after) {
        updatedRow[parseInt(writeKey, 10) - 1] = after[writeKey];
      }
      part.sheet.getRange(part.row, 1, 1, updatedRow.length).setValues([updatedRow]);
      saveOpRow_(opRow, 'STOCK_DONE', record);
    }

    if (payload.doc_row && docSheet) {
      appendRowOnce_(docSheet, payload.doc_row);
    }
    if (payload.history_row) {
      var historyRow = payload.history_row.slice();
      if (historyCol && after[historyCol] !== undefined) {
        historyRow[7] = String(after[historyCol]);
      }
      appendRowOnce_(histSheet, historyRow);
    }

    saveOpRow_(opRow, 'DONE', record);
    return { ok: true, op_id: opId, new_values: after };
  } finally {
    lock.releaseLock();
  }
}
