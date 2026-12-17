const test=require("node:test"),assert=require("node:assert/strict");
test("issuer references require both name and ticker",()=>{
  const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
  const lookup=require("node:vm").runInNewContext(app.match(/function publicIssuerCik\(row\) \{[\s\S]*?\n\}/)[0]+";publicIssuerCik");
  assert.equal(lookup({company:"Apple Inc.",ticker:"AAPL"}),"320193");
  assert.equal(lookup({company:"Microsoft Corporation",ticker:"MSFT"}),"789019");
  for(const company of ["Apple Fund","Microsoft","",null]) assert.equal(lookup({company,ticker:"AAPL"}),null);
  assert.equal(lookup({company:"Apple",ticker:"AAPL.W"}),null);
});
