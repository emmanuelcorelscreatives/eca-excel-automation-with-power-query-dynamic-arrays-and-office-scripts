// Execute the actual TypeScript source after Node's syntax-only type erasure.
// This small in-memory fake is NOT an Excel API compatibility test.
const fs = require('node:fs');
const vm = require('node:vm');
const assert = require('node:assert/strict');
const {stripTypeScriptTypes} = require('node:module');
const path = require('node:path');
const source = fs.readFileSync(path.join(__dirname,'../office-scripts/PrepareMonthlyReport.ts'),'utf8');
const context = {ExcelScript:{ClearApplyTo:{all:'all'}},console:{log(){}}};
vm.createContext(context); vm.runInContext(stripTypeScriptTypes(source),context);
function fixture(rows = [['2026-01','Sales',1,100],['2026-01','Operations',1,25.5],['2026-03','Sales',1,75]]) {
  let writes=0; const sheets=new Map();
  const format={getFill:()=>({setColor(){}}),getFont:()=>({setColor(){},setBold(){}}),autofitColumns(){}};
  function sheet(name) {
    const cells=new Map(); let tables=[];
    function range(r,c) { return {getValue:()=>cells.get(`${r},${c}`)??'',setValue(v){writes++;cells.set(`${r},${c}`,v)},setValues(vs){writes++;vs.forEach((row,i)=>row.forEach((v,j)=>cells.set(`${r+i},${c+j}`,v)))},getFormat:()=>format,setNumberFormat(){},clear(){writes++;cells.clear()}} }
    return {cells,getName:()=>name,getTables:()=>tables,getRange(a){const m=/^([A-Z]+)(\d+)/.exec(a);return range(+m[2]-1,m[1].charCodeAt(0)-65)},getRangeByIndexes:range,getUsedRange:()=>cells.size?range(0,0):undefined,activate(){}};
  }
  const summary=sheet('Summary'); sheets.set('Summary',summary);
  const headers=['Period','Department','RecordCount','Amount'];
  let present=true;
  const table={getColumns:()=>headers.map(h=>({getName:()=>h})),getRowCount:()=>rows.length,getRangeBetweenHeaderAndTotal:()=>({getValues:()=>rows}),getWorksheet:()=>summary};
  const workbook={getTable:()=>present?table:undefined,getWorksheet:n=>sheets.get(n),addWorksheet(n){writes++;const s=sheet(n);sheets.set(n,s);return s}};
  return {workbook,sheets,rows,headers,missing(){present=false},writes:()=>writes};
}
let cases=0;
function fail(f,period='2026-01',name='Report_Jan') { const before=f.writes();assert.throws(()=>context.main(f.workbook,period,name));assert.equal(f.writes(),before,'validation must make zero writes');cases++; }
let f=fixture(); context.main(f.workbook,'2026-01','Report_Jan');
let report=f.sheets.get('Report_Jan');assert.equal(report.cells.get('4,2'),100);assert.equal(report.cells.get('5,2'),25.5);cases++;
let first=[...report.cells];context.main(f.workbook,'2026-01','Report_Jan');assert.deepEqual([...report.cells],first);assert.equal(f.sheets.size,2);cases++;
context.main(f.workbook,'2026-03','Report_Jan');assert.equal(report.cells.has('5,0'),false,'short rerun clears stale rows');assert.equal(report.cells.get('4,2'),75);cases++;
fail(f,'2026-13');fail(f,'2026-01','Summary');fail(f,'2027-01');
f=fixture();f.missing();fail(f);
f=fixture();f.headers.pop();fail(f);
fail(fixture([]));
for (const row of [ ['2026-01','=BAD',1,5], ['2026-01','Sales',1.5,5], ['2026-01','Sales',-1,5], ['2026-01','Sales',Infinity,5], ['2026-01','Sales',1,NaN], ['2026-01','Sales',1,'100'] ]) fail(fixture([row]));
fail(fixture([['2026-01','Sales',1,5],['2026-01',' sales ',1,6]]));
f=fixture();f.workbook.addWorksheet('Report_Jan').getRange('A1').setValue('Personal notes');fail(f);
console.log(`PASS ${cases} Office Script offline behavior cases; no tenant calls`);
