const test = require("node:test");
const assert = require("node:assert/strict");
const {filings,createReader} = require("../services/psqFilings");
const id = "0001847064-26-000020";
const fixture = () => ({cik:1847064,filings:{recent:{
  form:["10-Q","4","10-Q","8-K/A"],filingDate:["2026-10-01","2026-10-02","2026-10-01","2026-11-11"],
  accessionNumber:[id,"ignored",id,"0001847064-26-000021"]
}}});
test("only relevant forms, latest first, one row per accession",()=>{
  const rows=filings(fixture());
  assert.deepEqual(rows.map(r=>r.form),["8-K/A","10-Q"]);
  assert.equal(rows[1].url,"https://www.sec.gov/Archives/edgar/data/1847064/000184706426000020/"+id+"-index.html");
});
test("reject wrong issuer, malformed dates, paths and mismatched columns",()=>{
  assert.throws(()=>filings({...fixture(),cik:1}));
  for(const [key,value] of [["filingDate","2026-02-30"],["accessionNumber","../"]]){
    const data=fixture(); data.filings.recent[key][0]=value; assert.throws(()=>filings(data));
  }
  const data=fixture(); data.filings.recent.form.pop(); assert.throws(()=>filings(data));
});
test("coalesce, cache and fail closed on upstream errors",async()=>{
  let calls=0, time=0;
  assert.throws(()=>createReader({}));
  const read=createReader({userAgent:"Test Org ops@example.org",now:()=>time,request:async(url,opts)=>{
    assert.equal(url,"https://data.sec.gov/submissions/CIK0001847064.json");
    assert.equal(opts.redirect,"error");
    return {ok:++calls===1,json:fixture};
  }});
  await Promise.all([read(),read()]); await read(); assert.equal(calls,1);
  time=900001; await assert.rejects(read()); await assert.rejects(read()); assert.equal(calls,2);
});
test("Chicago previous calendar day includes amendments and excludes stale results",()=>{
  const {filingBrief}=require("../services/psqFilings");
  const checkedAt="2026-11-12T13:00:00Z";
  const snapshot={checkedAt,rows:filings(fixture())};
  const report=filingBrief(snapshot,Date.parse(checkedAt));
  assert.match(report,/Current report amendment/);
  assert.doesNotMatch(report,/Quarterly/);
  assert.match(filingBrief(snapshot,Date.parse(checkedAt)+7200000),/stale/);
  assert.match(filingBrief(undefined),/unavailable/);
  const early="2026-11-12T04:00:00Z";
  assert.equal(filingBrief({...snapshot,checkedAt:early},Date.parse(early)),"");
});
test("8-K topics use aligned SEC codes only, never untrusted text or duplicate labels",()=>{
  const data=fixture();
  data.filings.recent.items=["2.02","","","2.02, 3.01,2.02,unknown"];
  const rows=filings(data);
  assert.equal(rows[0].topics," · Topics: financial results; exchange listing status");
  assert.equal(rows[1].topics,"");
  const checkedAt="2026-11-12T13:00:00Z";
  assert.match(require("../services/psqFilings").filingBrief({checkedAt,rows},Date.parse(checkedAt)),/Topics: financial results/);
  data.filings.recent.items.pop();
  assert.equal(filings(data)[0].topics,"");
});
