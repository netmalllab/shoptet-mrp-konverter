// Testy prevodu: všetky tri exporty zo Shoptetu musia dať rovnaké XML pre MRP.
const test = require('node:test');
const assert = require('node:assert');
const fs = require('fs');
const path = require('path');
const { DOMParser } = require('@xmldom/xmldom');
const XLSX = require('xlsx');
const C = require('../src/core.js');

const F = (n) => path.join(__dirname, 'fixtures', n);
const opt = Object.assign({}, C.DEFAULTS);

function fromCsv() { return C.fromShoptetRows(C.parseCSV(fs.readFileSync(F('shoptet_invoices.csv'), 'utf8')), opt); }
function fromXlsx() {
  const wb = XLSX.readFile(F('shoptet_invoices.xlsx'));
  return C.fromShoptetRows(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { raw: false, defval: '' }), opt);
}
function fromPohoda() {
  return C.fromPohoda(new DOMParser().parseFromString(fs.readFileSync(F('shoptet_pohoda.xml'), 'utf8'), 'text/xml'), opt);
}

test('CSV: sumy a sadzby DPH sedia so Shoptetom', () => {
  const p = C.build(fromCsv(), opt).prepared[0];
  assert.strictEqual(p.items.length, 40);
  assert.strictEqual(p.total, 201.03);
  assert.strictEqual(p.rounding, 0.02);
  assert.strictEqual(p.rounded, 201.05);
  assert.deepStrictEqual(p.rates.map((r) => [r.rate, r.base, r.vat]), [[23, 28.69, 6.64], [19, 123.85, 23.54], [5, 17.44, 0.87]]);
  assert.deepStrictEqual(p.warnings, []);
});

test('CSV výstup zodpovedá schválenému vzoru', () => {
  assert.strictEqual(C.build(fromCsv(), opt).xml, fs.readFileSync(F('expected_mrp.xml'), 'utf8'));
});

test('XLSX dáva rovnaké XML ako CSV', () => {
  assert.strictEqual(C.build(fromXlsx(), opt).xml, C.build(fromCsv(), opt).xml);
});

test('Pohoda XML: rovnaké sumy, zaokrúhlenie zo Shoptetu, bez upozornení', () => {
  const p = C.build(fromPohoda(), opt).prepared[0];
  assert.strictEqual(p.rounded, 201.05);
  assert.deepStrictEqual(p.rates.map((r) => [r.rate, r.base, r.vat]), [[23, 28.69, 6.64], [19, 123.85, 23.54], [5, 17.44, 0.87]]);
  assert.deepStrictEqual(p.warnings, []);
});

test('SK verzia MRP: kód typu DPH 10 v hlavičke aj položkách', () => {
  const xml = C.build(fromCsv(), opt).xml;
  assert.ok(!/<TaxCode>41</.test(xml));
  assert.strictEqual((xml.match(/<TaxCode>10<\/TaxCode>/g) || []).length, 1 + 40 + 3);
  assert.match(xml, /<MRPKSData version="2.0" countryCode="SK" currencyCode="EUR">/);
});
