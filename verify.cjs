const fs = require('node:fs');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const source = fs.readFileSync(__dirname + '/app.js', 'utf8');
const values = {};
const output = {};
const elements = {};
const store = {};
let rows = [];
const jq = (id) => ({
  length: 1,
  val(v) { if (v !== undefined) values[id] = v; return values[id]; },
  text(v) { output[id] = v; },
  html(v) { output[id + ':html'] = v; return this; },
  append(v) { output[id + ':append'] = (output[id + ':append'] || '') + v; },
  show() {}, hide() {}, toggleClass() {}, toggle() {},
  prop() { return this; }, on() { return this; }, is() { return true; }
});
const context = vm.createContext({
  console, $, window: {},
  localStorage: { getItem(k) { return store[k] ?? null; }, setItem(k, v) { store[k] = String(v); } },
  document: {
    getElementById(id) { return elements[id] ||= {value: '', innerHTML: '', setCustomValidity(v) {this.error = v;}, reportValidity() {}}; },
    querySelectorAll() {return rows;},
    createElement() {return {dataset:{}, innerHTML: ''};}
  },
  Swal: {fire() {}}
});
function $(id) { return jq(id); }
vm.runInContext(source.slice(source.indexOf('// ===== Shared Utilities'), source.indexOf('// FILE IMPORT ENGINE')), context);
vm.runInContext(source.slice(source.indexOf('const FileImporter ='), source.indexOf('// IMPORT UI & PREVIEW')), context);
vm.runInContext(source.slice(source.indexOf('const COST ='), source.indexOf('let costHistory')), context);
vm.runInContext(source.slice(source.indexOf('function getCostCapacity'), source.indexOf('function createBookTable')), context);
vm.runInContext(source.slice(source.indexOf('function digitalPaperGroups'), source.indexOf('function buildDigitalPrintPreview')), context);
vm.runInContext(source.slice(source.indexOf('function calculateCostBooks'), source.indexOf('function saveCostHistory')), context);
vm.runInContext('let prodHolidays = [], prodHistory = [];', context);
vm.runInContext(source.slice(source.indexOf('function calcFinishDate'), source.indexOf('// Function to update speed badge')), context);
for (const [n, expected] of [[0,0],[0.01,0.5],[0.5,0.5],[1,1],[1.1,1.5],[1.23,1.5],[1.5,1.5],[2.1,2.5],[2.5,2.5]]) {
  assert.equal(vm.runInContext(`roundUpHalfDay(${n})`, context), expected);
}
Object.assign(values, {'#numBooks':1, '#costGroup1':'Faculty of IT', '#costTitle1':'Book', '#costPages1':22, '#costQty1':100, '#costMaterial1':'WF', '#costDailyCapacity':1000});
for (const size of ['A4','A3']) {
  values['#costPaper1'] = size;
  vm.runInContext('calculateCostBooks()', context);
  assert.equal(output['#costTotalDays'], 1.5, size + ' physical sheets');
  assert.equal(context.window._costData.books[0].group, 'Faculty of IT', 'digital preserves Faculty / Group');
}
const extra = elements.prodExtraDays = {value:'0.5', setCustomValidity(v) {this.error=v;}, reportValidity() {}};
elements.prodStartDate = {value:'2026-10-13'};
elements.prodFormsPerDay = {value:'10'};
elements.prodDetailTable = {innerHTML:'', appendChild() {}, querySelectorAll() {return [];}};
const makeRow = (group = 'Faculty of Law') => ({classList:{remove(){}, add(){}}, querySelector(s) {return {value: ({'.prod-group':group, '.prod-title':'Offset', '.prod-pages':'88', '.prod-qty':'100000', '.prod-material':'WF', '.prod-binding':'Perfect'})[s]};}});
rows = [makeRow()];
vm.runInContext('runProductionCalc()', context);
assert.equal(context.window._prodData.totalDaysAll, 2, '1.5 printing + 0.5 extra, independent of sheets');
rows = [makeRow('Faculty of Law'), makeRow('Faculty of IT')];
vm.runInContext('runProductionCalc()', context);
assert.equal(context.window._prodData.totalDaysAll, 3, 'round aggregate 22/10 to 2.5, then add 0.5');
for (const invalid of ['1.1','1.23','-0.5','Infinity']) {
  extra.value = invalid;
  vm.runInContext('runProductionCalc()', context);
  assert.ok(extra.error);
  assert.equal(context.window._prodData, null);
}
extra.value = '2.5';
vm.runInContext('runProductionCalc()', context);
assert.equal(extra.error, '');
assert.equal(context.window._prodData.totalDaysAll, 5);

// Verify import with Faculty / Group (header-mapped, positional 6th col, and legacy 5-col)
const prodHeaderImport = vm.runInContext(`FileImporter.validateProduction([
  ['Faculty', 'Title', 'Pages', 'Qty', 'Material', 'Binding'],
  ['Faculty of Engineering', 'Calculus I', '96', '500', 'WF', 'Perfect'],
  ['Faculty of Science', 'Calculus I', '80', '300', 'MT', 'Staple']
])`, context);
assert.equal(prodHeaderImport.errors.length, 0);
assert.equal(prodHeaderImport.valid.length, 2);
assert.equal(prodHeaderImport.valid[0].group, 'Faculty of Engineering');
assert.equal(prodHeaderImport.valid[1].group, 'Faculty of Science');

const costPositionalImport = vm.runInContext(`FileImporter.validateCost([
  ['English 101', '120', '200', 'A4', 'WF', 'Faculty of Arts'],
  ['Legacy Book', '80', '100', 'A3', 'MT']
])`, context);
assert.equal(costPositionalImport.errors.length, 0);
assert.equal(costPositionalImport.valid[0].group, 'Faculty of Arts');
assert.equal(costPositionalImport.valid[1].group, '');

// Verify Excel section-header row import (e.g. "1. Faculty of Business Administration" above its books)
const sectionHeaderImport = vm.runInContext(`FileImporter.validateProduction([
  ['Title', 'Pages', 'Qty', 'Material', 'Binding'],
  ['1. Faculty of Business Administration', '', '', '', ''],
  ['Business Start-Up', '120', '300', 'WF', 'Perfect'],
  ['Mathematics for Business', '96', '300', 'WF', 'Perfect'],
  ['2. Information Technology and Science', '', '', '', ''],
  ['Python Programming Textbook', '200', '435', 'WF', 'Perfect']
])`, context);
assert.equal(sectionHeaderImport.errors.length, 0);
assert.equal(sectionHeaderImport.valid.length, 3);
assert.equal(sectionHeaderImport.valid[0].group, '1. Faculty of Business Administration');
assert.equal(sectionHeaderImport.valid[1].group, '1. Faculty of Business Administration');
assert.equal(sectionHeaderImport.valid[2].group, '2. Information Technology and Science');

// Verify groupBooksByFaculty preserves numbering without double-prefixing
const sections = vm.runInContext(`groupBooksByFaculty([
  { group: '1. Faculty of Business Administration', title: 'Business Start-Up' },
  { group: 'Information Technology and Science', title: 'Python' },
  { group: '1. Faculty of Business Administration', title: 'Accounting' }
])`, context);
assert.equal(sections.length, 2);
assert.equal(sections[0].label, '1. Faculty of Business Administration');
assert.equal(sections[0].books.length, 2);
assert.equal(sections[1].label, '2. Information Technology and Science');
assert.equal(sections[1].books.length, 1);

// Verify Mixed import: auto-assign by Qty threshold + explicit Machine override + Faculty section headers
const mixedImport = vm.runInContext(`FileImporter.validateMixed([
  ['Title', 'Pages', 'Qty', 'Material', 'Binding', 'Paper', 'Machine'],
  ['1. Faculty of Business Administration', '', '', '', '', '', ''],
  ['Business Start-Up', '120', '350', 'WF', 'Perfect', 'A4', ''],
  ['Small Seminar Handbook', '80', '60', 'WF', 'Staple', 'A4', ''],
  ['Special Short Run', '96', '50', 'MT', 'Perfect', 'A4', 'Offset']
], 200)`, context);
assert.equal(mixedImport.errors.length, 0);
assert.equal(mixedImport.valid.length, 3);
assert.equal(mixedImport.valid[0].machine, 'Offset', 'Qty 350 >= 200 -> Offset');
assert.equal(mixedImport.valid[1].machine, 'Digital', 'Qty 60 < 200 -> Digital');
assert.equal(mixedImport.valid[2].machine, 'Offset', 'explicit Machine overrides threshold');
assert.equal(mixedImport.valid[0].group, '1. Faculty of Business Administration');
assert.equal(mixedImport.valid[0].material, 'WF 80g', 'WF defaults to WF 80g');

// Verify GSM material normalization & base pack mapping
assert.equal(vm.runInContext(`normalizeMaterial('WF')`, context), 'WF 80g');
assert.equal(vm.runInContext(`normalizeMaterial('100g')`, context), 'WF 100g');
assert.equal(vm.runInContext(`normalizeMaterial('wf 120g')`, context), 'WF 120g');
assert.equal(vm.runInContext(`normalizeMaterial('MT 150g')`, context), 'MT 150g');
assert.equal(vm.runInContext(`getBaseMaterial('WF 100g')`, context), 'WF');
assert.equal(vm.runInContext(`getBaseMaterial('MT 120g')`, context), 'MT');
assert.equal(vm.runInContext(`getBaseMaterial('GL 150g')`, context), 'GL');

// Verify Sunday OT toggle (2026-12-26 is Saturday; +1 work day -> Monday 2026-12-28 if Sunday off, Sunday 2026-12-27 if Sunday OT)
assert.equal(vm.runInContext(`calcFinishDate(1, '2026-12-26', [], false).finishDate`, context), '2026-12-28');
assert.equal(vm.runInContext(`calcFinishDate(1, '2026-12-26', [], true).finishDate`, context), '2026-12-27');

console.log('PASS: half-day rounding, A4/A3 physical sheets, offset child capacity, aggregate totals, extra-day validation, Faculty section headers, GSM materials, Sunday OT, and Mixed (Digital + Offset) import.');
