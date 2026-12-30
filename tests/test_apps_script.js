const fs = require('fs');
const vm = require('vm');
const path = require('path');

class Sheet {
  constructor(name, rows) { this.name = name; this.rows = rows || []; this.failNextAppend = false; }
  getDataRange() { return { getValues: () => this.rows.map(r => r.slice()) }; }
  getRange(row, col, numRows, numCols) {
    return { setValues: (values) => {
      for (let i = 0; i < numRows; i++) {
        for (let j = 0; j < numCols; j++) {
          while (this.rows[row - 1 + i].length < col + j) this.rows[row - 1 + i].push('');
          this.rows[row - 1 + i][col + j - 1] = values[i][j];
        }
      }
    }};
  }
  appendRow(row) {
    if (this.failNextAppend) { this.failNextAppend = false; throw new Error('symulowana awaria dokumentu'); }
    this.rows.push(row.slice());
  }
  getLastRow() { return this.rows.length; }
}
class SS {
  constructor(sheets) { this.sheets = sheets; }
  getSheetByName(name) { return this.sheets.find(s => s.name === name) || null; }
  insertSheet(name) { const s = new Sheet(name, []); this.sheets.push(s); return s; }
}
const sheets = [
  new Sheet('Arkusz1', [['KOD','NAZWA','STOK','MAG'], ['X','Część',5,0]]),
  new Sheet('WYDANIA', [['ID','DATA','KOD']]),
  new Sheet('HISTORIA_OPERACJI', [['DATA','TYP','ID','KOD','NAZWA','MAG','ILOSC','STAN','PRACOWNIK']]),
  new Sheet('USTAWIENIA', [['KLUCZ','WARTOŚĆ','OPIS']]),
];
const ss = new SS(sheets);
const properties = { SECRET_KEY: 'SEKRET' };
const context = {
  console,
  PropertiesService: { getScriptProperties: () => ({
    getProperty: k => properties[k] || null,
    setProperty: (k,v) => { properties[k] = v; },
  })},
  LockService: { getScriptLock: () => ({ waitLock: () => {}, releaseLock: () => {} }) },
  SpreadsheetApp: { getActiveSpreadsheet: () => ss },
  ContentService: { createTextOutput: text => ({ text, setMimeType: function() { return this; } }), MimeType: { JSON: 'json' } },
};
vm.createContext(context);
vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'apps_script', 'Code.gs'), 'utf8'), context);
function post(payload) {
  const out = context.doPost({ postData: { contents: JSON.stringify(payload) } });
  return JSON.parse(out.text);
}
function assert(cond, msg) { if (!cond) throw new Error(msg); }
const base = { key: 'SEKRET', action: 'apply', code: 'X' };
let op = {...base, op_id: 'OP-1', type: 'WYDANIE', changes: [{col:3,delta:-2}],
  doc_sheet: 'WYDANIA', doc_row: ['DOC-1','date','X'], history_row: ['date','WYDANIE','DOC-1','X','Część','STOK','-2','-','test'], history_col: 3};
let result = post(op);
assert(result.ok, JSON.stringify(result));
assert(sheets[0].rows[1][2] === 3, 'stan po wydaniu');
assert(sheets[2].rows.length === 2 && sheets[3].rows.length === 2, 'dokument/historia/op_id');
assert(sheets[2].rows[1][7] === '3', 'history_col nie zapisał stanu po operacji');
result = post(op);
assert(result.already === true, 'powtórzenie op_id');
assert(sheets[0].rows[1][2] === 3 && sheets[2].rows.length === 2, 'podwójny zapis');
result = post({...base, op_id: 'OP-2', changes: [{col:3,delta:-99}]});
assert(result.error === 'ZA_MALY_STAN', 'za mały stan');
assert(sheets[0].rows[1][2] === 3, 'zapis po odrzuceniu');
result = post({...base, key: 'BŁĄD', op_id: 'OP-3', changes: []});
assert(result.error === 'NIEPRAWIDLOWY_KLUCZ', 'błędny klucz');
result = post({...base, op_id: 'OP-BAD-HISTORY', changes: [], history_row: ['za krótki']});
assert(result.error === 'BADNA_HISTORIA', 'nieprawidłowy history_row');
assert(sheets[0].rows[1][2] === 3, 'walidacja historii przed zapisem stanu');
let partial = {...base, op_id: 'OP-4', changes: [{col:3,delta:-1}], doc_sheet: 'WYDANIA', doc_row: ['DOC-4','date','X'], history_row: ['date','WYDANIE','DOC-4','X','Część','STOK','-1','-','test'], history_col: 3};
sheets[2].failNextAppend = true;
result = post(partial);
assert(!result.ok, 'awaria dokumentu powinna zostać zgłoszona');
assert(sheets[0].rows[1][2] === 2, 'stan po częściowej próbie');
result = post(partial);
assert(result.ok, JSON.stringify(result));
assert(sheets[0].rows[1][2] === 2, 'podwójne odjęcie po retry');
assert(sheets[2].rows.filter(r => r[2] === 'DOC-4').length === 1, 'dokument po retry');
result = post({...base, op_id: 'OP-NIEWPISANE', code: 'UNKNOWN', niewpisane: true,
  changes: [{col:3,delta:-99}], doc_sheet: 'WYDANIA', doc_row: ['DOC-NIEW','date','UNKNOWN'],
  history_row: ['date','WYDANIE','DOC-NIEW','UNKNOWN','Poza bazą','niewpisana','-1','-','test'], history_col: null});
assert(result.ok, JSON.stringify(result));
assert(sheets[0].rows[1][2] === 2, 'NIEWPISANE nie może zmienić stanu');
assert(sheets[2].rows.filter(r => r[2] === 'DOC-NIEW').length === 1, 'NIEWPISANE musi utworzyć dokument');
result = post({...base, op_id: 'OP-NIEWPISANE', code: 'UNKNOWN', niewpisane: true, changes: []});
assert(result.already === true, 'powtórzenie NIEWPISANE op_id');
assert(sheets[2].rows.filter(r => r[2] === 'DOC-NIEW').length === 1, 'powtórzenie NIEWPISANE nie duplikuje dokumentu');
console.log('APPS SCRIPT FAKE SHEET TESTS OK');
