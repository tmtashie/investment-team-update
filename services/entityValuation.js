"use strict";
const {previewPositions}=require("./wealthPositionPreview");
// One normalized snapshot; never present partial subtotals as portfolio value.
function valuation(rows,bindings,asOf) {
  if(typeof asOf!=="string" || !/^\d{4}-\d{2}-\d{2}$/.test(asOf) ||
     !Number.isFinite(Date.parse(asOf)) || new Date(asOf).toISOString().slice(0,10)!==asOf)
    throw new Error("Invalid valuation date");
  const {preview,held}=previewPositions(rows,bindings);
  const totals=new Map();
  let sum=0;
  for(const {index,entityId} of preview){
    const row=rows[index], value=row.marketValueCents;
    if(row.asOf!==asOf || row.currency!=="USD" || !Number.isSafeInteger(value)){
      held.push({index,reason:"missing or incompatible valuation"});
      continue;
    }
    const next=(totals.get(entityId)??0)+value;
    sum+=value;
    if(!Number.isSafeInteger(sum)||!Number.isSafeInteger(next)) throw new Error("Unsafe valuation");
    totals.set(entityId,next);
  }
  return {asOf,held,verifiedSubtotalsCents:Object.fromEntries(totals),
    snapshotTotalCents:held.length || !rows.length ? null : sum};
}
module.exports={valuation};
