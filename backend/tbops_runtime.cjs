'use strict';
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');

// Match the NFC spelling stored by Git; decomposed spelling only worked on macOS.
const sourceDir = path.resolve(__dirname, '../Novità');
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
    if (request.module === 'cassa') throw new Error('Usa la Conta Cassa principale');
    const module = vm.runInContext('moduliApp_()', context).find((item) => item.id === request.module);
    if (!module) throw new Error('Modulo non trovato');
    result = module.pagina({ name: user.name, nome: user.name, ruolo: user.role, email: user.email });
  } else if (request.action === 'call') {
    const allowed = new Set([
      'leggiVlt', 'salvaVlt', 'riepilogoVlt', 'leggiRefill', 'salvaRefill', 'riepilogoRefill',
      'leggiEsattore', 'salvaEsattore', 'riepilogoEsattore', 'leggiBarPos', 'salvaBarPos', 'riepilogoBarPos',
      'leggiDistr', 'salvaDistr', 'riepilogoDistr', 'leggiSport', 'salvaSportFase', 'riepilogoSport',
      'leggiFastbet', 'salvaFastbet', 'riepilogoFastbet', 'leggiGv', 'salvaGv', 'riepilogoGv',
      'leggiSpese', 'salvaSpese', 'riepilogoSpese', 'reportApp',
    ]);
    if (!allowed.has(request.method)) throw new Error('Operazione non consentita');
    const fn = vm.runInContext(request.method, context);
    result = fn(...(request.args || []));
    // Keep proof that an all-zero row was explicitly entered. Older rows without
    // this marker are considered complete only when they contain source values.
    if (request.method.startsWith('salva')) {
      const savedDay = request.args?.[0];
      const supplied = request.method === 'salvaSportFase' ? request.args.slice(2) : request.args.slice(1);
      const hasInput = (value) => value !== null && value !== undefined && value !== '' &&
        (typeof value !== 'object' || Object.values(value).some(hasInput));
      const ownedSheets = {
        salvaVlt: ['VLT'], salvaRefill: ['REFILL', 'REFILL_RICEVUTI'],
        salvaEsattore: ['ESATTORE'], salvaBarPos: ['BAR_POS'],
        salvaDistr: ['DISTRIBUTORE_SIGA'], salvaSportFase: ['SPORT_VR_IPPICA'],
        salvaFastbet: ['FASTBET'], salvaSpese: ['SPESE', 'FICHES'],
      }[request.method] || [];
      if (/^\d{4}-\d{2}-\d{2}$/.test(savedDay)) {
        state.__cash_input_days ??= {};
        for (const name of ownedSheets) {
          state.__cash_input_days[name] ??= {};
          state.__cash_input_days[name][savedDay] = supplied.some(hasInput);
        }
      }
    }
  } else if (request.action === 'cash_sources') {
    const day = request.day || formatDate(today);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(day) || !Number.isFinite(Date.parse(day)))
      throw new Error('Data delle sorgenti Conta Cassa non valida');
    const inputDays = state.__cash_input_days || {};
    const amounts = {
      VLT: [1, 30], BAR_POS: [1, 10], DISTRIBUTORE_SIGA: [1, 4],
      SPORT_VR_IPPICA: [1, 8], FASTBET: [1, 4], ESATTORE: [1, 11],
      REFILL: [3, 3], REFILL_RICEVUTI: [1, 1], SPESE: [3, 3],
    };
    for (const name of dateSheets) {
      const rows = state[name].slice(1).filter((row) => {
        if (!Array.isArray(row) || !row[0]) return false;
        const rowDay = formatDate(row[0]);
        return rowDay <= day;
      });
      rows.sort((a, b) => formatDate(a[0]).localeCompare(formatDate(b[0])));
      state[name] = [state[name][0] || [], ...rows];
    }
    // FICHES is a single mutable balance. Its last update timestamp is the
    // earliest day on which that balance can be used without future leakage.
    const fiches = state.FICHES[1];
    const fichesDay = fiches?.[3] ? formatDate(fiches[3]) : null;
    if (!fichesDay || fichesDay > day) state.FICHES = [state.FICHES[0] || []];
    const has = (name) => {
      const rows = state[name].slice(1);
      if (!rows.length) return false;
      if (name === 'FICHES') return rows[0].slice(0, 2).every((value) =>
        typeof value === 'number' && Number.isFinite(value));
      const latest = rows[rows.length - 1];
      const [first, last] = amounts[name];
      const sourceValues = latest.slice(first, last + 1);
      const explicit = inputDays[name]?.[formatDate(latest[0])] === true;
      return explicit || sourceValues.some((value) => typeof value === 'number' && Number.isFinite(value) && value !== 0);
    };
    const cash = vm.runInContext('totaliCassa_()', context);
    const warnings = cash.avvisi || [];
    const warningFor = (...names) => warnings.find((warning) =>
      names.some((name) => warning.startsWith(`${name}:`) || warning.includes(`Scheda ${name} `)));
    const available = {
      M13: has('VLT') && has('BAR_POS') && has('ESATTORE') && !warningFor('ESATTORE'),
      M14: has('BAR_POS') && has('DISTRIBUTORE_SIGA') && !warningFor('BAR_POS', 'DISTRIBUTORE_SIGA'),
      M15: has('BAR_POS') && !warningFor('BAR_POS'), M16: has('FASTBET') && !warningFor('FASTBET'),
      M17: has('SPORT_VR_IPPICA') && has('ESATTORE') && !warningFor('ESATTORE'),
      M21: has('FICHES') && !warningFor('SPESE'), M22: has('SPESE') && !warningFor('SPESE'),
      M23: (has('REFILL') || has('REFILL_RICEVUTI')) && !warningFor('REFILL'),
      AJ12: has('VLT') && !warningFor('VLT'),
    };
    const missing_reasons = {};
    const warningSources = {
      M13: ['ESATTORE'], M14: ['BAR_POS', 'DISTRIBUTORE_SIGA'],
      M15: ['BAR_POS'], M16: ['FASTBET'], M17: ['ESATTORE'],
      M21: ['SPESE'], M22: ['SPESE'], M23: ['REFILL'], AJ12: ['VLT'],
    };
    for (const [coordinate, ready] of Object.entries(available)) {
      if (!ready) {
        const warning = warningFor(...warningSources[coordinate]);
        missing_reasons[coordinate] = coordinate === 'M21' && fichesDay && fichesDay > day
          ? `saldo FICHES aggiornato il ${fichesDay}, successivo alla giornata ${day}; saldo storico non ricostruibile`
          : warning || `sorgente mancante o incompleta alla giornata ${day}`;
      }
    }
    result = {
      day,
      cash,
      cells: {
        M13: cash.t.vlt, M14: cash.t.sig, M15: cash.t.bar, M16: cash.t.fast,
        M17: cash.t.sport, M21: cash.t.fiches, M22: cash.t.spese,
        M23: cash.t.refill, AJ12: cash.t.dopoVlt,
      },
      available,
      missing_reasons,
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
