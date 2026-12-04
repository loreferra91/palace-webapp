'use strict';
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

const sourceDir = path.resolve(__dirname, '../Novità');
const files = fs.readdirSync(sourceDir).filter((name) => name.endsWith('.gs')).sort();
const source = files.map((name) => fs.readFileSync(path.join(sourceDir, name), 'utf8')).join('\n');
const sheetNames = ['UTENTI', 'VLT', 'REFILL', 'REFILL_RICEVUTI', 'ESATTORE', 'BAR_POS',
  'DISTRIBUTORE_SIGA', 'SPORT_VR_IPPICA', 'FASTBET', 'GRATTA_VINCI', 'SPESE', 'FICHES', 'CONTA_CASSA'];
const dateSheets = new Set(sheetNames.filter((name) => !['UTENTI', 'FICHES'].includes(name)));
const datePattern = /^\d{4}-\d{2}-\d{2}T/;
const toDate = (value) => value instanceof Date ? value : new Date(value);
const revive = (sheet, col, value) => dateSheets.has(sheet) && col === 0 && typeof value === 'string' && datePattern.test(value)
  ? new Date(value) : value;
const parseA1 = (a1) => {
  const match = /^([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$/.exec(a1);
  if (!match) throw new Error(`Intervallo non supportato: ${a1}`);
  const column = (letters) => [...letters].reduce((number, letter) => number * 26 + letter.charCodeAt(0) - 64, 0);
  const row = Number(match[2]); const col = column(match[1]);
  return [row, col, match[4] ? Number(match[4]) - row + 1 : 1, match[3] ? column(match[3]) - col + 1 : 1];
};

function run(request) {
  const state = request.state && typeof request.state === 'object' ? request.state : {};
  for (const name of sheetNames) if (!Array.isArray(state[name])) state[name] = [[]];
  const user = request.user || {};
  state.UTENTI = [['EMAIL', 'NOME', 'RUOLO', 'ATTIVO'], [user.email || '', user.name || '',
    user.role === 'admin' ? 'amministratore' : 'inserimento dati', 'SI']];
  const tz = 'Europe/Rome';
  const today = new Date();
  const formatDate = (date, format) => {
    const value = toDate(date);
    if (format === 'H') return new Intl.DateTimeFormat('en-GB', { timeZone: tz, hour: 'numeric', hourCycle: 'h23' }).format(value);
    const parts = new Intl.DateTimeFormat('en-CA', { timeZone: tz, year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(value);
    const byType = Object.fromEntries(parts.map((part) => [part.type, part.value]));
    return `${byType.year}-${byType.month}-${byType.day}`;
  };
  const range = (name, row, col, count = 1, width = 1) => {
    if (typeof row === 'string') [row, col, count, width] = parseA1(row);
    const rows = state[name];
    return {
      getValues: () => Array.from({ length: count }, (_, i) => Array.from({ length: width }, (_, j) => {
        const absoluteRow = row + i - 1; const absoluteCol = col + j - 1;
        if (name === 'VLT' && absoluteCol >= 31 && absoluteCol <= 38 && absoluteRow > 0) {
          const current = rows[absoluteRow] || [];
          if (!current[0]) return '';
          const value = (record, operator, field) => {
            const raw = record?.[1 + operator * 6 + field];
            return typeof raw === 'number' ? raw : 0;
          };
          const total = (record, field) => Array.from({ length: 5 }, (_, operator) => value(record, operator, field))
            .reduce((sum, item) => sum + item, 0);
          const bill = total(current, 0); const payout = total(current, 1);
          const afterBill = total(current, 3); const afterPayout = total(current, 4);
          const previous = rows[absoluteRow - 1];
          const bet = Array.from({ length: 5 }, (_, operator) => operator === 1
            ? value(current, operator, 0) * 2.3 : value(current, operator, 2)).reduce((sum, item) => sum + item, 0);
          return [bill, payout, bet, afterBill, afterPayout, total(current, 5), bill - payout,
            (bill - (previous?.[0] ? total(previous, 3) : 0))
              - (payout - (previous?.[0] ? total(previous, 4) : 0)) + afterBill - afterPayout][absoluteCol - 31];
        }
        return revive(name, absoluteCol, rows[absoluteRow]?.[absoluteCol] ?? '');
      })),
      getValue() { return this.getValues()[0][0]; },
      setValues(values) {
        if (values.length !== count || values.some((item) => item.length !== width)) throw new Error('Dimensione intervallo errata');
        for (let i = 0; i < count; i++) {
          while (rows.length < row + i) rows.push([]);
          for (let j = 0; j < width; j++) rows[row + i - 1][col + j - 1] = values[i][j];
        }
        return this;
      },
      setValue(value) { return this.setValues([[value]]); },
      clearContent() {
        for (let i = 0; i < count; i++) for (let j = 0; j < width; j++) {
          if (rows[row + i - 1]) rows[row + i - 1][col + j - 1] = '';
        }
        return this;
      },
      setNumberFormat() { return this; },
      setFontWeight() { return this; },
      setBackground() { return this; },
      setFontColor() { return this; },
      setWrap() { return this; },
      setVerticalAlignment() { return this; },
      setDataValidation() { return this; },
    };
  };
  const spreadsheet = {
    getSpreadsheetTimeZone: () => tz,
    getSheetByName: (name) => state[name] ? {
      getLastRow: () => Math.max(1, state[name].reduce((last, row, index) =>
        row.some((value) => value !== '' && value !== null && value !== undefined) ? index + 1 : last, 1)),
      getRange: (...args) => range(name, ...args),
      getDataRange: () => range(name, 1, 1, state[name].length, Math.max(1, ...state[name].map((row) => row.length))),
      getParent: () => spreadsheet,
      deleteRow: (row) => { state[name].splice(row - 1, 1); },
    } : null,
  };
  const context = vm.createContext({
    Date, JSON, Math, String, Number, Object, Array, RegExp, Error,
    SpreadsheetApp: { getActiveSpreadsheet: () => spreadsheet, flush: () => {} },
    Utilities: { formatDate: (date, _zone, format) => formatDate(date, format),
      parseDate: (day) => new Date(`${day}T12:00:00Z`), sleep: () => {} },
    Session: { getActiveUser: () => ({ getEmail: () => user.email }) },
    ScriptApp: { getService: () => ({ getUrl: () => 'http://127.0.0.1:5173/tbops.html' }) },
    LockService: { getScriptLock: () => ({ waitLock: () => {}, releaseLock: () => {} }) },
  });
  vm.runInContext(source, context, { timeout: 5000 });
  context.navModuli_ = () => '';
  context.navHtml_ = () => '';
  let result;
  if (request.action === 'page') {
    const module = vm.runInContext('moduliApp_()', context).find((item) => item.id === request.module);
    if (!module) throw new Error('Modulo non trovato');
    result = module.pagina({ name: user.name, nome: user.name, ruolo: user.role, email: user.email });
  } else if (request.action === 'call') {
    const allowed = new Set([
      'leggiVlt', 'salvaVlt', 'riepilogoVlt', 'leggiRefill', 'salvaRefill', 'riepilogoRefill',
      'leggiEsattore', 'salvaEsattore', 'riepilogoEsattore', 'leggiBarPos', 'salvaBarPos', 'riepilogoBarPos',
      'leggiDistr', 'salvaDistr', 'riepilogoDistr', 'leggiSport', 'salvaSportFase', 'riepilogoSport',
      'leggiFastbet', 'salvaFastbet', 'riepilogoFastbet', 'leggiGv', 'salvaGv', 'riepilogoGv',
      'leggiSpese', 'salvaSpese', 'riepilogoSpese', 'leggiCassa', 'salvaCassa', 'calcolaCassa', 'reportApp',
    ]);
    if (!allowed.has(request.method)) throw new Error('Operazione non consentita');
    const fn = vm.runInContext(request.method, context);
    result = fn(...(request.args || []));
  } else if (request.action === 'cash_sources') {
    const has = (name) => state[name].slice(1).some((row) => row.some((value) => value !== '' && value !== null && value !== undefined));
    const cash = vm.runInContext('totaliCassa_()', context);
    result = {
      cash,
      cells: {
        M13: cash.t.vlt, M14: cash.t.sig, M15: cash.t.bar, M16: cash.t.fast,
        M17: cash.t.sport, M21: cash.t.fiches, M22: cash.t.spese,
        M23: cash.t.refill, AJ12: cash.t.dopoVlt,
      },
      available: {
        M13: has('VLT') && has('BAR_POS') && has('ESATTORE'),
        M14: has('BAR_POS') && has('DISTRIBUTORE_SIGA'),
        M15: has('BAR_POS'), M16: has('FASTBET'),
        M17: has('SPORT_VR_IPPICA') && has('ESATTORE'),
        M21: has('FICHES'), M22: has('SPESE'),
        M23: has('REFILL'), AJ12: has('VLT'),
      },
    };
  } else if (request.action === 'import') {
    const imported = vm.runInContext('datiTuttiImp_()', context);
    const targets = ['VLT', 'BAR_POS', 'SPORT_VR_IPPICA', 'FASTBET', 'DISTRIBUTORE_SIGA',
      'GRATTA_VINCI', 'ESATTORE', 'SPESE', 'FICHES', 'REFILL', 'REFILL_RICEVUTI'];
    const occupied = targets.filter((name) => spreadsheet.getSheetByName(name).getLastRow() > 1);
    if (occupied.length) throw new Error(`Importazione bloccata: schede già popolate (${occupied.join(', ')})`);
    const date = (day) => new Date(`${day}T12:00:00Z`);
    const daily = (rows) => rows.map((row) => [date(row[0]), ...row.slice(1)]);
    state.VLT = [[]].concat(imported.vlt.map((row) => {
      let index = 1; const values = [];
      for (let operator = 0; operator < 5; operator++) for (let field = 0; field < 6; field++)
        values.push(operator === 1 && (field === 2 || field === 5) ? '' : row[index++]);
      return [date(row[0]), ...values];
    }));
    for (const [name, key] of [['BAR_POS', 'bar'], ['SPORT_VR_IPPICA', 'sport'], ['FASTBET', 'fast'],
      ['DISTRIBUTORE_SIGA', 'distr'], ['GRATTA_VINCI', 'gv'], ['ESATTORE', 'es']]) state[name] = [[]].concat(daily(imported[key]));
    state.SPESE = [[]].concat(imported.spese.map((row) => [date(row[0]), row[1] === 'E' ? 'ENTRATA' : 'USCITA', row[2], row[3], 'import storico', today]));
    state.FICHES = [[], [...vm.runInContext('IMP_FICHES', context), 'import storico', today]];
    state.REFILL = [[]].concat(imported.refill.map((row) => [date(row[0]), row[1], row[2], row[3], 'import storico', today]));
    state.REFILL_RICEVUTI = [[]].concat(daily(imported.ric));
    result = { imported: Object.fromEntries(targets.map((name) => [name, state[name].length - 1])),
      cash: vm.runInContext('totaliCassa_()', context) };
  } else throw new Error('Azione non valida');
  return { result, state };
}

let input = '';
process.stdin.setEncoding('utf8');
process.stdin.on('data', (chunk) => { input += chunk; });
process.stdin.on('end', () => {
  try { process.stdout.write(JSON.stringify(run(JSON.parse(input)))); }
  catch (error) { process.stdout.write(JSON.stringify({ error: error.message, stack: error.stack })); process.exitCode = 1; }
});
