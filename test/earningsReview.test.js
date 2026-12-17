const test=require("node:test"),assert=require("node:assert/strict");
const {metric,enrich}=require("../services/earningsReview");
const row={form:"10-Q",date:"2026-11-13",id:"example",end:"2026-09-30"};
const data=()=>({cik:1847064,tag:"NetIncomeLoss",taxonomy:"us-gaap",units:{USD:[2025,2026].map(y=>({
  filed:row.date,form:row.form,accn:row.id,start:y+"-07-01",end:y+"-09-30",val:y===2025?-40:-10
}))}});
const read=d=>metric(d,"0001847064","NetIncomeLoss",row);
test("same accession and comparable duration only",()=>{
  assert.match(read(data()),/loss narrowed/);
  assert.equal(read({...data(),cik:1}),null);
  for(const change of [{start:"2025-01-01"},{val:null},{accn:"other"},{form:"10-K"}]){
    const d=data();Object.assign(d.units.USD[0],change);assert.equal(read(d),null);
  }
  const d=data();d.units.USD.push(d.units.USD[0]);assert.equal(read(d),null);
});
test("missing revenue does not erase valid income; no estimates on failure",async()=>{
  const r={...row};await enrich([r],"0001847064",async()=>data());assert.match(r.analysis,/loss narrowed/);
  const s={...row};await enrich([s],"0001847064",async()=>{throw Error()});assert.match(s.analysis,/No verified/);
});
