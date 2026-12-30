/**
 * MAGAZYN — JEDNOLITY PUNKT ZAPISU (Google Apps Script + LockService)
 * ETAP 2 synchronizacji.
 *
 * Wszystkie zmiany stanów i dokumentów przechodzą przez doPost:
 * - wysyłana jest DELTA (np. część X, kolumna STOK, -1), nie gotowy wynik,
 * - zapis jest atomowy pod LockService.getScriptLock(),
 * - op_id chroni przed podwójnym zapisem przy ponowieniu (idempotencja),
 * - odrzucenie tylko gdy towaru naprawdę brakuje (BRAK_CZESCI) albo stan
 *   po zmianie byłby ujemny (ZA_MALY_STAN),
 * - numeracja dokumentów (nextDoc) i tajny klucz dostępu (SECRET_KEY).
 *
 * Instrukcja wdrożenia: plik WDROZENIE.md obok tego skryptu.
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

function normCode_(x) {
  return String(x === null || x === undefined ? '' : x).trim().replace(/ /g, '').toUpperCase();
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function checkKey_(payload) {
  var expected = secretKey_();
  if (!expected) throw new Error('SECRET_KEY_NIEUSTAWIONY');
  if (payload.key !== expected) throw new Error('NIEPRAWIDLOWY_KLUCZ');
}

function processedIds_() {
  try {
    return JSON.parse(props_().getProperty('PROCESSED_OP_IDS') || '[]');
  } catch (e) {
    return [];
  }
}

function isProcessed_(opId) {
  return !!opId && processedIds_().indexOf(opId) !== -1;
}

function markProcessed_(opId) {
  if (!opId) return;
  var ids = processedIds_();
  if (ids.indexOf(opId) === -1) {
    ids.push(opId);
    if (ids.length > 5000) ids = ids.slice(ids.length - 5000);
    props_().setProperty('PROCESSED_OP_IDS', JSON.stringify(ids));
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

function doPost(e) {
  try {
    var payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    checkKey_(payload);
    var action = payload.action;
    if (action === 'find') return json_(actionFind_(payload));
    if (action === 'nextDoc') return json_(actionNextDoc_(payload));
    if (action === 'apply') return json_(actionApply_(payload));
    return json_({ ok: false, error: 'NEZNANA_AKCJA' });
  } catch (err) {
    return json_({ ok: false, error: String((err && err.message) || err) });
  }
}

/** Szukanie części po kodzie (z normalizacją jak w aplikacji). */
function actionFind_(payload) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var part = findPartRow_(ss, payload.code);
  if (!part) return { ok: false, error: 'BRAK_CZESCI', code: payload.code };
  return { ok: true, row: part.row, values: part.values };
}

/** Numeracja dokumentów: max istniejący numer + 1, pod LockService. */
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

/**
 * Główny zapis: delta stanów + opcjonalny dokument, atomowo pod LockService.
 * payload:
 *   op_id      — unikalny numer operacji (idempotencja),
 *   code       — kod części (normalizowany),
 *   changes    — [{col: numer kolumny w Arkusz1, delta: liczba}, ...],
 *   doc_sheet  — arkusz dokumentu (opcjonalnie),
 *   doc_row    — wiersz dokumentu (opcjonalnie).
 */
function actionApply_(payload) {
  var opId = String(payload.op_id || '');
  if (isProcessed_(opId)) return { ok: true, already: true };

  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // Ponowne sprawdzenie wewnątrz locku — ochrona przed podwójnym zapisem
    // przy równoległych żądaniach z dwóch stanowisk.
    if (isProcessed_(opId)) return { ok: true, already: true };

    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var part = findPartRow_(ss, payload.code);
    if (!part) return { ok: false, error: 'BRAK_CZESCI', code: payload.code };

    var changes = payload.changes || [];
    var newValues = {};
    for (var i = 0; i < changes.length; i++) {
      var col = parseInt(changes[i].col, 10);
      var delta = parseFloat(changes[i].delta) || 0;
      if (!col || col < 1) return { ok: false, error: 'BADNA_KOLUMNA' };
      var current = parseFloat(part.values[col - 1]) || 0;
      var next = current + delta;
      if (next < 0) {
        return { ok: false, error: 'ZA_MALY_STAN', col: col, current: current, delta: delta };
      }
      newValues[col] = next;
    }

    for (var colKey in newValues) {
      part.sheet.getRange(part.row, parseInt(colKey, 10)).setValue(newValues[colKey]);
    }

    if (payload.doc_sheet && payload.doc_row) {
      var docSheet = ss.getSheetByName(payload.doc_sheet);
      if (!docSheet) throw new Error('BRAK_ARKUSZA_DOKUMENTU: ' + payload.doc_sheet);
      docSheet.appendRow(payload.doc_row);
    }

    markProcessed_(opId);
    return { ok: true, new_values: newValues, op_id: opId };
  } finally {
    lock.releaseLock();
  }
}
