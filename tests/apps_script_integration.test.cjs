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
