const test=require("node:test"),assert=require("node:assert/strict");
const {monitor,eligible}=require("../services/issuerMonitor");
const a={company:"Apple Inc.",ticker:"AAPL",exchange:"NASDAQ",assetType:"Public Stock",status:"Active",entity:"Beaman Ventures"};
test("include approved, exclude watchlist, ambiguous and mismatched positions; one check across owners",()=>{
  assert.deepEqual(eligible([{...a,status:"Approved"}]),["AAPL"]);
  for(const change of [{status:"Under Review"},{isWatchlistOnly:true},{company:"Apple Fund"},{ticker:"MSFT"},{exchange:"OTC"},{entity:"Other"}])
    assert.deepEqual(eligible([{...a,...change}]),[]);
  assert.deepEqual(eligible([a,{...a,assetType:"Private Stock"}]),[]);
  assert.deepEqual(eligible([a,{...a,entity:"Lee Beaman"}]),["AAPL"]);
});
test("SEC accession links and issuer checks cannot cross issuers",()=>{
  const {filings}=require("../services/psqFilings");
  const data={cik:320193,filings:{recent:{form:["10-Q"],filingDate:["2026-09-30"],accessionNumber:["0000320193-26-000001"]}}};
  assert.match(filings(data,"AAPL")[0].url,/data\/320193\//);
  assert.throws(()=>filings(data,"MSFT"));
  assert.throws(()=>filings(data));
});
test("failure isolated and removed holdings disappear",async()=>{
  let rows=[a,{...a,company:"Microsoft",ticker:"MSFT"}];
  const m=monitor({records:()=>rows,reader:({symbol})=>async()=>{
    if(symbol==="MSFT") throw new Error();
    return {checkedAt:"2026-12-17T13:00:00Z",rows:[{date:"2026-12-16",form:"10-Q",url:"test"}]};
  }});
  assert.deepEqual(await m.refresh(),{eligible:2,verified:1});
  assert.match(m.brief(Date.parse("2026-12-17T13:00:00Z")),/AAPL.*MSFT.*unavailable/s);
  rows=[];assert.equal(m.brief(Date.now()),"");
});
