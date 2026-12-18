const test=require("node:test");
const assert=require("node:assert/strict");
const {historicalReviewGuide:guide,inspectedReport,recoveryPlan}=require("../public/aiUpdateSafety");
const source={attention:{kind:"portfolio-report"},subject:"Fwd: North Coast Club Investor Update",
  investmentIdentity:{status:"unresolved",reason:"No unique title match."}};
const coverage={rows:[{company:"NCC Holdings LLC",entity:"A",coverage:"missing"},
  {company:"Example Maritime",entity:"A",coverage:"missing"},{company:"Example Maritime",entity:"B",coverage:"older"}]};
test("initials suggest a legal name but never create a holding match",()=>{
  const g=guide(source,coverage);
  assert.match(g.clues[0],/initials only/);
  const row=inspectedReport(source);
  assert.equal(row.company,"");
  assert.equal(row.hold,source.investmentIdentity.reason);
  assert.equal(recoveryPlan([{...row,guide:g}],coverage).outstanding.length,3);
});
test("PDF corroboration retains multiple owners, not quoted messages or source text",()=>{
  const input={...source,subject:"Fwd: Vessel Investor Letter",body:{text:"NCC Holdings LLC"},
    attachments:[{name:"Letter.pdf",status:"Extracted",text:"Example Maritime LLC. Private material."}]};
  const g=guide(input,coverage);
  assert.equal(g.clues.length,2);
  assert.match(g.guidance,/Multiple/);
  assert.doesNotMatch(JSON.stringify(g),/Private material|NCC/);
  assert.equal(guide(input,null).clues.length,0);
  assert.ok(inspectedReport(input).hold);
});
test("portal notice flags underlying documents, not balances or a matched position",()=>{
  const input={attention:{kind:"inspection-hold"},subject:"Example Maritime Fund V Quarterly Report",
    originalBody:{text:"Report loaded to the portal. Intralinks. Confidential."}};
  const g=guide(input,coverage);
  assert.equal(g.portal,true);
  assert.equal(inspectedReport(input),null);
  assert.doesNotMatch(JSON.stringify(g),/Confidential/);
  assert.equal(guide({...input,attention:{kind:"funding-action"}},coverage),null);
  assert.equal(guide({...input,originalBody:null},coverage),null);
});
