// Runs the pure parts of Code.gs in Node (no Google services needed): `node --test`
const test = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const root = path.join(__dirname, '..');
const read = name => fs.readFileSync(path.join(root, name), 'utf8');

/** Loads Config.example.gs + Code.gs into a fresh context, as Apps Script would. */
function load() {
  const ctx = vm.createContext({ console });
  vm.runInContext(
    read('Config.example.gs') + '\n' + read('Code.gs') +
    '\nglobalThis.api = { CONFIG, ECF, toNumber_, toDateSerial_, parseClaim_, setCell_, fillEcfXml_ };',
    ctx, { filename: 'Code.gs' });
  return ctx.api;
}

/** A stand-in for the ECF sheet: empty styled cells A1:O45, with the template's formulas. */
function fakeTemplate() {
  let rows = '';
  for (let r = 1; r <= 45; r++) {
    rows += `<row r="${r}">`;
    for (const c of 'ABCDEFGHIJKLMNO') {
      const ref = c + r;
      if (c === 'G' && r >= 14 && r <= 28) rows += `<c r="${ref}" s="65"><f>E${r}*F${r}</f><v>0</v></c>`;
      else if (ref === 'E29') rows += `<c r="${ref}" s="32"><f>SUM(G14:G28)</f><v>0</v></c>`;
      else rows += `<c r="${ref}" s="65"/>`;
    }
    rows += '</row>';
  }
  return {
    'xl/worksheets/sheet1.xml': `<worksheet><sheetViews><sheetView topLeftCell="A30"/></sheetViews><sheetData>${rows}</sheetData></worksheet>`,
    'xl/workbook.xml': '<workbook><calcPr calcId="191028"/></workbook>',
  };
}

function claim(count) {
  return {
    name: 'Sample Claimant', email: 'sample@example.com', studentNumber: '12345678', ecfDate: '2026-11-28', errors: [],
    purchases: Array.from({ length: count }, (_, i) => ({
      category: 'Prototype Project', event: 'Event', vendor: 'Vendor ' + (i + 1), description: 'Part',
      missingReceipt: false, amount: 10.5, rate: 2, dateSerial: 46000 + i,
    })),
  };
}

const cell = (xml, ref) => (xml.match(new RegExp(`<c r="${ref}"[^>]*?(?:/>|>[\\s\\S]*?</c>)`)) || [''])[0];

test('toNumber_ pulls exactly one number out of text', () => {
  const { toNumber_ } = load();
  assert.strictEqual(toNumber_('100 CAD'), 100);
  assert.strictEqual(toNumber_('$1,234.50'), 1234.5);
  assert.strictEqual(toNumber_(12.5), 12.5);
  assert.strictEqual(toNumber_('1 USD = 1.38 CAD'), null);
  assert.strictEqual(toNumber_(''), null);
});

test('toDateSerial_ converts m/d/yyyy text to an Excel serial', () => {
  const { toDateSerial_ } = load();
  assert.strictEqual(toDateSerial_('1/1/2000', 'UTC'), 36526);
  assert.strictEqual(toDateSerial_('not a date', 'UTC'), null);
});

test('parseClaim_ reads purchases and flags bad values', () => {
  const { parseClaim_ } = load();
  const col = { name: 0, email: 1, studentNumber: 2, firstCategory: 3 };
  const block = (amount, more) => ['Prototyping Project', 'Event', '1/1/2000', 'Vendor', amount, 1, 'No', 'Part', '', '', '', '', more];
  const good = parseClaim_(['A Name', 'a@b.c', 12345678, ...block('100 CAD', 'Yes'), ...block(5, 'No')], col, 'UTC');
  assert.deepStrictEqual([...good.errors], []);
  assert.strictEqual(good.purchases.length, 2);
  assert.strictEqual(good.purchases[0].category, 'Prototype Project');   // alias applied

  const bad = parseClaim_(['A Name', 'a@b.c', 12345678, ...block('free', 'No')], col, 'UTC');
  assert.strictEqual(bad.errors.length, 1);
  assert.match(bad.errors[0], /Receipt Amount/);
});

test('fillEcfXml_ fills header, purchase rows and totals', () => {
  const { fillEcfXml_ } = load();
  const out = fillEcfXml_(fakeTemplate(), claim(2));
  const sheet = out['xl/worksheets/sheet1.xml'];
  assert.match(cell(sheet, 'E4'), /Sample Claimant/);
  assert.match(cell(sheet, 'D15'), /Vendor 2/);
  assert.match(cell(sheet, 'G14'), /<v>21<\/v>/);
  assert.match(cell(sheet, 'E29'), /<v>42<\/v>/);
  assert.match(cell(sheet, 'E14'), /s="65"/);                             // style kept
  assert.match(sheet, /topLeftCell="A1"/);
  assert.match(out['xl/workbook.xml'], /fullCalcOnLoad="1"/);
});

test('fillEcfXml_ writes PROJECT_ID on every filled purchase row only', () => {
  const { fillEcfXml_, CONFIG } = load();
  assert.ok(CONFIG.PROJECT_ID, 'Config.example.gs should set a PROJECT_ID');
  const sheet = fillEcfXml_(fakeTemplate(), claim(3))['xl/worksheets/sheet1.xml'];
  for (const r of [14, 15, 16]) assert.ok(cell(sheet, 'H' + r).includes(`<t xml:space="preserve">${CONFIG.PROJECT_ID}</t>`));
  assert.strictEqual(cell(sheet, 'H17'), '<c r="H17" s="65"/>');
});

test('PROJECT_ID is written as text, and left blank when empty', () => {
  const { fillEcfXml_, CONFIG } = load();
  CONFIG.PROJECT_ID = 242559;
  let sheet = fillEcfXml_(fakeTemplate(), claim(1))['xl/worksheets/sheet1.xml'];
  assert.match(cell(sheet, 'H14'), /t="inlineStr".*>242559</);

  CONFIG.PROJECT_ID = '';
  sheet = fillEcfXml_(fakeTemplate(), claim(1))['xl/worksheets/sheet1.xml'];
  assert.strictEqual(cell(sheet, 'H14'), '<c r="H14" s="65"/>');
});
