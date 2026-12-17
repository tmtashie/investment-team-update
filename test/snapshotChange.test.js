const test=require("node:test"), assert=require("node:assert/strict");
const {snapshotChange}=require("../services/snapshotChange");
const bindings=["A","B"].map(accountId=>({accountId,entityId:"owner"+accountId}));
function snap(asOf,values){
  return {asOf,rows:values.map((marketValueCents,i)=>({accountId:bindings[i].accountId,securityId:"X",quantity:1,currency:"USD",marketValueCents,asOf}))};
}
const a=snap("2026-12-15",[100,200]), b=snap("2026-12-16",[90,230]);
test("market value changes stay separate across owners",()=>{
  const diff=snapshotChange(a,b,bindings);
  assert.equal(diff.marketValueChangeCents,20);
  assert.deepEqual(diff.byOwnerCents,{ownerA:-10,ownerB:30});
});
test("withhold changes for missing accounts, prices or reversed periods",()=>{
  for(const end of [a,snap(b.asOf,[90]),snap(b.asOf,[90,null]),snap("2026-12-01",[1,2])])
    assert.deepEqual(snapshotChange(a,end,bindings),{held:true});
});
