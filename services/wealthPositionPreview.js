"use strict";

// Internal normalized snapshot contract, not a vendor API schema.
// Approved bindings must be supplied independently of incoming holdings.
function previewPositions(rows, bindings) {
  const owners = new Map(), counts = new Map();
  const valid = s => typeof s === "string" && s.length > 0 && s === s.trim();
  const key = r => JSON.stringify([r.accountId,r.securityId]);
  for (const {accountId,entityId} of bindings) {
    if (!valid(accountId) || !valid(entityId) || owners.has(accountId))
      throw new Error("Invalid or repeated account binding");
    owners.set(accountId,entityId);
  }
  for (const row of rows) {
    const k = key(row);
    counts.set(k,(counts.get(k) || 0)+1);
  }
  const preview = [], held = [];
  rows.forEach((row,index)=>{
    const {accountId,securityId,quantity} = row;
    const entityId = owners.get(accountId);
    let reason;
    if (!entityId) reason = "unmapped account";
    else if (row.entityId !== undefined && row.entityId !== entityId) reason = "ownership conflict";
    else if (!valid(securityId) || !Number.isFinite(quantity)) reason = "invalid position";
    else if (counts.get(key(row)) > 1) reason = "repeated position";
    if (reason) held.push({index,reason});
    else preview.push({index,entityId,securityId,quantity});
  });
  return {preview,held};
}
module.exports = {previewPositions};
