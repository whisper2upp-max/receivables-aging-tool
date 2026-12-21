'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const vm = require('node:vm');
const XLSX = require('../frontend/xlsx.full.min.js');
const html = fs.readFileSync(path.join(__dirname, '../frontend/index.html'), 'utf8');
const script = [...html.matchAll(/<script>([\s\S]*?)<\/script>/g)].find(m => m[1].includes('function calculateAging('))[1];
const elements = {};
const ctx = vm.createContext({XLSX, document:{
  addEventListener() {}, querySelectorAll:() => [],
  getElementById:id => elements[id] ||= {}
}});
vm.runInContext(script, ctx);
const state = vm.runInContext('state', ctx);
const {s2} = ctx;
let sheet;
ctx.saveWorkbook = wb => { sheet = wb.Sheets['账龄推算表']; };
state.baseDate = s2.baseDate = '2026-12-31';
function checkExport(kind, customer, expected) {
  const model = kind === 'first' ? state : s2;
  model.rawCustomers = [customer];
  ctx.exportSingleSheet(kind);
  const end = XLSX.utils.decode_range(sheet['!ref']).e.c;
  const cell = c => sheet[XLSX.utils.encode_cell({r:2,c})];
  assert.equal(cell(end).v, 0);
  assert.equal(cell(end-1).v, expected.reduce((a,b) => a+b,0));
  expected.forEach((value,i) => {
    const col = end-1-expected.length+i;
    assert.equal(cell(col).v, value);
    assert.ok(cell(col).f && cell(col).f.length < 8192 && !/undefined|#REF!/.test(cell(col).f));
  });
  assert.ok(cell(end-1).f.startsWith('SUM('));
  assert.equal(sheet['!merges'].at(-1).e.c,end);
}
function prior(values, labels = ctx.yearNames(values.length-1)) {
  const headers = ['客商名称','期末余额',...labels];
  const rawData = [['甲公司',values.reduce((a,b) => a+b,0),...values]];
  s2.agingFile = {headers, rawData, yearLimit:ctx.priorLimit(headers), mapping:ctx.s2AutoDetectAging(headers)};
  ctx.s2ApplyAgingMapping();
  return s2.agingFile.mappedData[0];
}
const leap = ctx.computePeriods('2024-02-29',6);
assert.equal(leap.y0.start,'2023-03-01');
assert.equal(leap.y4.end,'2020-02-29');
assert.equal(ctx.computePeriods('2026-03-31',6).y5.start,'2020-04-01');
for (const n of [1,2,3,4,5,6,10,12,30]) {
  ctx.setYearLimit(state,n);
  ctx.setYearLimit(s2,n);
  state.pbcType = 'type1';
  assert.equal(ctx.getSlotList().length,n);
  state.pbcType = 'type2';
  assert.equal(ctx.getSlotList().length,2*n+1);
  assert.equal(ctx.balanceKeys()[0],'y'+n);
  const customer = {name:'甲公司'};
  const expected = Array(n).fill(50).concat(60);
  for (let i=0; i<n; i++) customer['y'+i] = {
    openingBalance:100+50*(n-i-1), debit:50, credit:i===0?40:0, closingBalance:100+50*(n-i)-(i===0?40:0)
  };
  assert.deepEqual([...ctx.calculateAging(customer).bucketValues],expected);
  checkExport('first',customer,expected);
  const aging = prior(Array(n-1).fill(50).concat(70,30));
  assert.equal(ctx.priorMappingIssue(),'');
  const rolling = {name:'甲公司',aging,current:customer.y0};
  assert.deepEqual([...ctx.s2CalculateAging(rolling).bucketValues],expected);
  checkExport('year',rolling,expected);
  const fresh = {current:{debit:10,credit:7,closingBalance:3}};
  checkExport('year',fresh,[3,...Array(n).fill(0)]);
  assert.equal(ctx.s2CalculateAging({aging}).matched,false);
}
ctx.setYearLimit(s2,6);
let aging = prior([50,40,30,20,10,100],['一年以内','1–2年','2年到3年','三至四年','4-5年','五年以上']);
assert.equal(ctx.priorMappingIssue(),'');
let customer = {aging,current:{openingBalance:250,debit:60,credit:115,closingBalance:195}};
checkExport('year',customer,[60,50,40,30,15,0,0]);
ctx.setYearLimit(s2,3);
checkExport('year',customer,[60,50,40,45]);
ctx.setYearLimit(s2,6);
prior([10,20,30,50]);
assert.match(ctx.priorMappingIssue(),/无法细分/);
prior([10,20,30,0]);
assert.equal(ctx.priorMappingIssue(),'');
s2.agingFile.mapping.bucket1 = 2;
assert.match(ctx.priorMappingIssue(),/重复/);
delete s2.agingFile.mapping.bucket1;
assert.match(ctx.priorMappingIssue(),/选择/);
assert.deepEqual([...ctx.applyFifo([10,20,30,40],200)],[0,0,0,0]);
s2.agingMethod = 'day';
s2.agingConfig.bucketNames = ctx.s2GetBucketNames();
const daily = {balance:{closingBalance:100},aging:{closingBalance:80,buckets:[80,0,0,0,0]},detail:{
  debit:30,credit:10,entries:[{debit:30,dateObj:new Date('2026-12-01')}]
}};
checkExport('day',daily,[30,0,0,0,70]);
console.log('FIFO 年度分档、跨期滚算、区间校验、按天和 Excel 公式回归通过');
