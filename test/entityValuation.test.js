const test=require("node:test"), assert=require("node:assert/strict");
const {valuation}=require("../services/entityValuation");
const date="2026-12-16";
const bindings=["A","B"].map(accountId=>({accountId,entityId:"owner"+accountId}));
const a={accountId:"A",quantity:1,securityId:"X",currency:"USD",asOf:date,marketValueCents:101};
const b={...a,accountId:"B",marketValueCents:202};
const run=rows=>valuation(rows,bindings,date);
test("same security across owners",()=>{
  assert.deepEqual(run([a,b]).verifiedSubtotalsCents,{ownerA:101,ownerB:202});
  assert.equal(run([a,b]).snapshotTotalCents,303);
});
test("incomplete snapshots have no total",()=>{
  for(const rows of [[],[a,a,b],...[{currency:"EUR"},{marketValueCents:null},{asOf:"2026-12-15"},{accountId:"C"}].map(change=>[a,{...b,...change}])])
    assert.equal(run(rows).snapshotTotalCents,null);
});
test("distinguish zero from missing; reject overflow",()=>{
  assert.equal(run([{...a,marketValueCents:0}]).snapshotTotalCents,0);
  assert.throws(()=>run([a,{...b,marketValueCents:Number.MAX_SAFE_INTEGER}]));
});
