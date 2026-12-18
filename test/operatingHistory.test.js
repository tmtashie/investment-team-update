const test=require("node:test"),assert=require("node:assert/strict");
const {operatingHistory}=require("../services/operatingHistory");
const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
const pairs=require("node:vm").runInNewContext(app.slice(app.indexOf("function operatingPairs("),app.indexOf("function showOperatingReview("))+";operatingPairs");
const read=text=>operatingHistory({pages:[{pageNumber:5,text}]});
const a={digest:"1",operating:read("Q4 2025 revenue was $2.25 million. Q4 2025 EBITDA: USD -10,000.")};
const b={digest:"2",operating:read("1Q26 revenue totaled $2500k. Q1 2026 EBITDA: USD 0.")};
test("quarter rollover, millions, thousands and losses",()=>{
  assert.equal(a.operating[0].page,5);
  assert.equal(pairs([b,a]).length,2);
  assert.ok(pairs([a,b])[0].endsWith("$250,000.00"));
  assert.ok(pairs([a,b])[1].endsWith("$10,000.00"));
});
test("hold conflicts, forecasts, unclear units and missing quarters",()=>{
  for(const s of ["Q1 2026 revenue: $3. Q1 2026 revenue: $4.","Forecast: Q1 2026 revenue: $33.","Q1 2026 revenue: 10.","Q1 2026 revenue: $20 billion.","Q1 2026 revenue: $2. In millions."])assert.equal(read(s).length,0);
  for(const s of ["Q2 2026 revenue: $4.","Q1 2026 net revenue: $4.","Q1 2026 adjusted EBITDA: USD 3."])assert.equal(pairs([a,{digest:"3",operating:read(s)}]).length,0);
  assert.equal(pairs([a,{...b,digest:a.digest}]).length,0);
});
