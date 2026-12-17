"use strict";
const {valuation}=require("./entityValuation");
// Market value moves include cash flows. Do not label them investment returns.
function snapshotChange(before,after,bindings) {
  const a=valuation(before.rows,bindings,before.asOf);
  const b=valuation(after.rows,bindings,after.asOf);
  if(a.asOf>=b.asOf || a.snapshotTotalCents===null || b.snapshotTotalCents===null)
    return {held:true};
  for(const snapshot of [before,after]) {
    const accounts=new Set(snapshot.rows.map(row=>row.accountId));
    if(bindings.some(binding=>!accounts.has(binding.accountId))) return {held:true};
  }
  const delta=b.snapshotTotalCents-a.snapshotTotalCents;
  const entries=Object.entries(b.verifiedSubtotalsCents).map(([id,value])=>[id,value-a.verifiedSubtotalsCents[id]]);
  if(!Number.isSafeInteger(delta)||entries.some(([,v])=>!Number.isSafeInteger(v))) return {held:true};
  return {held:false,from:a.asOf,to:b.asOf,marketValueChangeCents:delta,byOwnerCents:Object.fromEntries(entries)};
}
module.exports={snapshotChange};
