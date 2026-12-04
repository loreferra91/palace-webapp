const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const sourceDir = path.resolve(__dirname, '../Novità');
const files = fs.readdirSync(sourceDir).filter((name) => name.endsWith('.gs')).sort();
const source = files.map((name) => fs.readFileSync(path.join(sourceDir, name), 'utf8')).join('\n');
const context = vm.createContext({
  ScriptApp: { getService: () => ({ getUrl: () => 'https://example.test/exec' }) },
  SpreadsheetApp: { getActiveSpreadsheet: () => ({ getSpreadsheetTimeZone: () => 'Europe/Rome' }) },
  Utilities: { formatDate: (date, _timeZone, format) => format === 'H' ? '10' : date.toISOString().slice(0, 10) },
});
vm.runInContext(source, context);
const evaluate = (expression) => vm.runInContext(expression, context);

test('all Apps Script modules parse and appear in navigation', () => {
  for (const name of files) {
    assert.doesNotThrow(() => new vm.Script(fs.readFileSync(path.join(sourceDir, name), 'utf8'), { filename: name }));
  }
  assert.deepEqual(
    Array.from(evaluate('moduliApp_().map((module) => module.id)')),
    ['vlt', 'refill', 'esattore', 'bar', 'siga', 'sport', 'fastbet', 'gv', 'spese', 'cassa', 'report'],
  );
  assert.match(evaluate("navModuli_('refill')"), /\?m=refill/);
  assert.match(evaluate("navModuli_('sport')"), /\?m=sport/);
  assert.equal(evaluate('VERSIONE_APP'), 'v0.22');
});

test('all eleven pages render with their shared navigation', () => {
  const pages = evaluate("moduliApp_().map((module) => ({ id: module.id, html: module.pagina({ nome: 'Test', ruolo: 'admin', email: 'test@example.com' }) }))");
  assert.equal(pages.length, 11);
  for (const page of pages) {
    assert.match(page.html, /<html>/);
    assert.match(page.html, /\?m=refill/);
    assert.match(page.html, /\?m=report/);
    assert.match(page.html, /v0\.22/);
  }
});

test('VLT keeps each provider before and after 02:00 in the same card', () => {
  const html = evaluate('campiVltHtml_()');
  const cards = html.match(/<details class="gest"[\s\S]*?<\/details>/g) || [];
  assert.equal(cards.length, 5);
  assert.equal(cards.filter((card) => card.startsWith('<details class="gest" open>')).length, 5);
  for (const [provider, card] of ['NOVOMATIC', 'SPIELO', 'INSPIRED', 'WMG', 'ARES'].map((name, index) => [index, cards[index]])) {
    assert.match(card, /PRIMA DELLE 02:00/);
    assert.match(card, /DOPO LE 02:00/);
    assert.ok(card.indexOf('PRIMA DELLE 02:00') < card.indexOf('DOPO LE 02:00'));
    const ids = [...card.matchAll(/id="(g\d+_\d+)"/g)].map((match) => match[1]);
    assert.deepEqual(ids, Array.from({ length: 6 }, (_, field) => `g${provider}_${field}`));
    const sections = card.match(/<div class="fascia-vlt">[\s\S]*?<\/div><\/div>/g) || [];
    assert.equal(sections.length, 2);
    const labels = (section) => [...section.matchAll(/<label>([^<]+)<input/g)].map((match) => match[1]);
    assert.deepEqual(labels(sections[0]), labels(sections[1]));
  }
  assert.match(cards[1], /id="g1_2" disabled placeholder="calcolata"/);
  assert.match(cards[1], /id="g1_5" disabled placeholder="calcolata"/);
});

test('historic import is complete and cross module totals reconcile', () => {
  const result = evaluate(`(() => {
    const data = datiTuttiImp_();
    const sport = {};
    for (const row of data.sport) {
      sport[row[0]] = { haPrec: row[1] !== '', gPrec: Number(row[1]) || 0, gCorso: Number(row[2]) || 0 };
    }
    let checked = 0;
    let difference = 0;
    const esattore = {};
    for (const row of data.es) {
      const day = row[0];
      const current = sport[day];
      if (current && current.haPrec) {
        checked++;
        difference += Math.abs(bilSport_(sport, day) - (Number(row[5]) || 0));
      }
      esattore[day] = {
        gSport: Number(row[5]) || 0,
        varie: Number(row[7]) || 0,
        bonSport: Number(row[9]) || 0,
        versatoSport: Number(row[11]) || 0,
      };
    }
    const refill = arrotonda_(data.refill.reduce((sum, row) => sum + Number(row[3]), 0)
      - data.ric.reduce((sum, row) => sum + Number(row[1]), 0));
    return {
      vltDays: data.vlt.length,
      refillRows: data.refill.length,
      checked,
      difference: arrotonda_(difference),
      sportToCollect: totSportEs_(esattore),
      expectedSport: CTRL_IMP.esSport,
      refill,
      expectedRefill: CTRL_IMP.refill,
    };
  })()`);
  assert.equal(result.vltDays, 341);
  assert.equal(result.refillRows, 173);
  assert.ok(result.checked > 250);
  assert.equal(result.difference, 0);
  assert.equal(result.sportToCollect, result.expectedSport);
  assert.equal(result.refill, result.expectedRefill);
});

test('Conta Cassa receives historic balances from every operating module', () => {
  const sheets = {};
  const sheet = (rows) => ({
    getLastRow: () => rows.length + 1,
    getRange: (row, column, count, width) => ({
      getValues: () => Array.from({ length: count }, (_, i) =>
        Array.from({ length: width }, (_, j) => rows[row - 2 + i]?.[column - 1 + j] ?? '')),
    }),
  });
  const workbook = vm.createContext({
    Date,
    SpreadsheetApp: {
      getActiveSpreadsheet: () => ({
        getSheetByName: (name) => sheets[name] ?? null,
        getSpreadsheetTimeZone: () => 'Europe/Rome',
      }),
    },
    Utilities: { formatDate: (date) => date.toISOString().slice(0, 10) },
  });
  vm.runInContext(source, workbook);
  const data = vm.runInContext('datiTuttiImp_()', workbook);
  const date = (day) => new Date(`${day}T12:00:00Z`);
  const daily = (row) => [date(row[0]), ...row.slice(1).map((value) => value === '' ? '' : Number(value))];
  for (const [name, key] of [
    ['BAR_POS', 'bar'], ['SPORT_VR_IPPICA', 'sport'], ['FASTBET', 'fast'],
    ['DISTRIBUTORE_SIGA', 'distr'], ['GRATTA_VINCI', 'gv'], ['ESATTORE', 'es'],
  ]) {
    sheets[name] = sheet(data[key].map(daily));
  }
  sheets.VLT = sheet(data.vlt.map((row) => {
    let index = 1;
    const values = [];
    for (let operator = 0; operator < 5; operator++) {
      for (let field = 0; field < 6; field++) {
        values.push(operator === 1 && (field === 2 || field === 5) ? '' : row[index++]);
      }
    }
    return [date(row[0]), ...values];
  }));
  sheets.SPESE = sheet(data.spese.map((row) => [date(row[0]), row[1] === 'E' ? 'ENTRATA' : 'USCITA', row[2], row[3], 'import', 'now']));
  sheets.FICHES = sheet([[...vm.runInContext('IMP_FICHES', workbook), 'import', 'now']]);
  sheets.REFILL = sheet(data.refill.map((row) => [date(row[0]), row[1], row[2], row[3], 'import', 'now']));
  sheets.REFILL_RICEVUTI = sheet(data.ric.map((row) => [date(row[0]), row[1]]));

  const result = vm.runInContext('totaliCassa_()', workbook);
  assert.deepEqual({ ...result.t }, {
    vlt: -442.95, sport: 17522.84, bar: 1981.71, sig: 4019.05,
    fast: 511.14, gv: -23, fiches: 120, spese: 0, refill: 400, dopoVlt: 0,
  });
  assert.deepEqual(Array.from(result.avvisi), []);
});
