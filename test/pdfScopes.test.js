const test=require("node:test"),assert=require("node:assert/strict");
const {statementScope}=require("../services/statementReview");
const js=require("node:fs").readFileSync(require.resolve("../public/app.js"),"utf8");
const warnings=require("node:vm").runInNewContext(js.slice(js.indexOf("function pdfReviewWarnings"),js.indexOf("function portalEvidenceGuide"))+";pdfReviewWarnings");
const doc=text=>({scope:statementScope({pages:[{text,pageNumber:1}]})});
test("separate personal accounts from entity accounts and issuer totals",()=>{
  const a=doc("Capital Account Statement Investor: Lee A. Beaman");
  const b=doc("Capital Account Statement Limited Partner: Beaman Ventures");
  const c=doc("Quarterly Report");
  assert.ok(warnings([a,b]).some(x=>x.includes("Different owner")));
  assert.ok(warnings([a,c]).some(x=>x.includes("Different reporting")));
  assert.ok(warnings([a]).length);
  assert.equal(warnings([c,c]).length,0);
});
test("unlabeled names are not owner evidence and unknown scope blocks comparisons",()=>{
  const d=doc("Dear Lee Beaman, value $100");
  assert.equal(d.scope.owners.length,0);
  assert.ok(warnings([d]).length);
  assert.ok(!JSON.stringify(d).includes("$100"));
});
