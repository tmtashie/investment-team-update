const test=require("node:test");
const assert=require("node:assert/strict");
const {recoveryPlan}=require("../public/aiUpdateSafety");
const bv={company:"Example",entity:"Beaman Ventures",coverage:"missing",date:""};
const lee={...bv,entity:"Lee Beaman",coverage:"older",date:"2025-11-01"};
const coverage={rows:[lee,bv]};
const source=(period,position=bv,hold="")=>({...position,period,hold});
test("separate related holdings; report only internal quarter gaps across years",()=>{
  const result=recoveryPlan([source("Q2 2026"),source("Q4 2025"),source("Q1 2026",lee)],coverage);
  assert.deepEqual(result.reviewed.map(g=>g.entity),[bv.entity,lee.entity]);
  assert.deepEqual(result.reviewed[0].periods,["Q4 2025","Q2 2026"]);
  assert.deepEqual(result.reviewed[0].gaps,["Q1 2026"]);
  assert.deepEqual(result.reviewed[1].gaps,[]);
  assert.equal(result.outstanding.length,0);
  assert.equal(bv.date,"");
});
test("competing, held and invalid reports never resolve outstanding review",()=>{
  const result=recoveryPlan([source("Q1 2026"),source("Q1 2026"),source("Q2 2026",lee,"Verify"),source("Q5 2026")],coverage);
  assert.deepEqual(result.reviewed.map(g=>g.held),[3,1]);
  assert.deepEqual(result.outstanding,[lee,bv]);
});
test("unknown and nonunique positions remain unmatched; unavailable coverage not zero",()=>{
  assert.equal(recoveryPlan([],null),null);
  const result=recoveryPlan([source("Q1 2026"),source("Q2 2026",lee)],{rows:[bv,bv]});
  assert.equal(result.unmatched,2);
  assert.deepEqual(result.reviewed,[]);
});
