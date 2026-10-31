'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const XLSX = require('../frontend/xlsx.full.min.js');
const inputs = { 'inv-base-date': { value: '2026-03-31' } };
const ctx = vm.createContext({ XLSX, document: { getElementById: id => inputs[id], querySelectorAll: () => [] }, console, Map, Set, Date });
vm.runInContext(fs.readFileSync(path.join(__dirname, '../frontend/invoice.js'), 'utf8'), ctx);
const h = ['科目编码', '客商编码', '客商名称', '凭证号', '发票号', '凭证录账日期', '人民币期末余额'];
function prepare(headers, rows) {
  const sheet = XLSX.utils.aoa_to_sheet([headers, ...rows]);
  ctx.invoiceState.file = { headers, rows: rows.map((cells, i) => ({ cells, sourceRow: i + 2 })), sheet, mapping: ctx.invoiceDetect(headers), date1904: false };
}
function calc() { return ctx.invoiceValidateAndCalculate(); }
prepare(h, [
  ['2201','C1','甲公司','V1','','2026-03-31',100],
  ['2201','C1','甲公司','V2','','2025-03-31',200],
  ['2202','C1','甲公司','V3','','2024-03-31',300],
  ['2202','C1','甲公司','V4','','2023-03-31',-50]
]);
let r = calc(); assert.deepEqual(Array.from(r.records, x => x.bucket), [0,1,2,3]); assert.equal(r.groups.length, 2); assert.equal(r.total, 550);
ctx.invoiceState.method = 'day'; ctx.invoiceState.limits = [30,90];
prepare(h, [['2201','C1','甲','V1','','2026-03-01',10],['2201','C1','甲','V2','','2026-02-28',20],['2201','C1','甲','V3','','2025-12-31',30],['2201','C1','甲','V4','','2025-12-30',40]]);
r = calc(); assert.deepEqual(Array.from(r.records, x => x.days), [30,31,90,91]); assert.deepEqual(Array.from(r.records, x => x.bucket), [0,1,1,2]);
ctx.invoiceState.method = 'year'; inputs['inv-base-date'].value = '2024-02-29';
prepare(h, [['2201','C1','甲','V1','','2023-02-28',1],['2201','C1','甲','V2','','2023-03-01',1]]); assert.deepEqual(Array.from(calc().records, x => x.bucket), [1,0]);
inputs['inv-base-date'].value = '2026-03-31'; prepare(h, [['2201','C1','甲','V1','','2026-04-01',1]]); assert.throws(calc, /晚于基准日/);
prepare(h, [['','C1','甲','','','2026-01-01','']]); assert.throws(calc, /科目编码为空/);
prepare(['客商名称','凭证号','凭证录账日期','本位币余额'], [['甲','V1','2026-01-01',10],['甲','V2','2026-01-01',15]]); assert.equal(calc().groups.length, 1); assert.equal(calc().total,25);
console.log('发票追溯回归检查通过');
