const test=require("node:test"),assert=require("node:assert/strict");
const {quarterEvidence}=require("../services/quarterEvidence");
const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
const compare=require("node:vm").runInNewContext(app.slice(app.indexOf("function quarterComparison("),app.indexOf("function showQuarterReview("))+";quarterComparison");
const text="As of the end of 4Q25, Fund III is 85% called with $3.1mm invested across 8 companies, with 5 currently active. The portfolio is held at $4.5mm, representing 1.5x MOIC and +15.3% IRR (gross, unaudited).";
const parse=t=>quarterEvidence({pages:[{pageNumber:3,text:t}]});
const a={digest:"a",quarter:parse(text)},b={digest:"b",quarter:parse(text.replace("4Q25","1Q26").replace("15.3","12.2"))};
test("consecutive quarters across years, file order independent and percentage-point deltas",()=>{
  assert.equal(a.quarter.page,3);
  assert.equal(compare([b,a]).length,6);
  assert.match(compare([b,a])[3],/−3.1 percentage points/);
});
test("exclude ambiguous, missing and inconsistent evidence",()=>{
  for(const t of [text+text,text.replace("gross","net"),text.replace("85%","111%"),text.replace("5 currently","9 currently"),text.replace("$4.5mm","€4.5mm")])assert.equal(parse(t),null);
  assert.equal(quarterEvidence({pages:[{pageNumber:1,text}],pageCount:2}),null);
});
test("do not compare different vehicles, gaps, same quarter or same PDF",()=>{
  for(const other of [{...b,digest:"a"},{digest:"z",quarter:a.quarter},{digest:"x",quarter:null},...["fund","period"].map(k=>({...b,quarter:{...b.quarter,[k]:k==="fund"?"FUND III-A":a.quarter.period+2}}))])assert.equal(compare([a,other]).length,0);
});
