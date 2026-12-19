const test=require("node:test"),assert=require("node:assert/strict");
const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
const {operatingComparisons:compare,recoveryLane:lane}=require("node:vm").runInNewContext(app.slice(app.indexOf("function operatingComparisons("),app.indexOf("function executiveReview("))+";({operatingComparisons,recoveryLane})",{getAiUpdateSafety:()=>require("../public/aiUpdateSafety")});
const m=(period,value,extra={})=>({period,value,role:"reported",sourceEvidence:"Reported EBITDA",field:"EBITDA",unit:"USD",...extra});
const a=m("Q3 2025","-100"),b=m("Q3 2026","$1,200"),c=m("Q2 2026","0");
const run=(...aiMetrics)=>compare([{reportUpdates:[{aiProposalId:"id",aiApprovedAt:"2026-11-15",aiMetrics}]}],"2026-12-17");
test("signed changes, no return claim, same quarter first",()=>{
  assert.match(run(a,b,c,b)[0],/Q3 2025.*change \$1,300.00/);
  assert.match(run(c,b)[0],/Q2 2026.*change \$1,200.00/);
});
test("hold ambiguous, future or mismatched measurements",()=>{
  for(const mod of [{role:"estimate"},{value:"1M"},{unit:"CAD"},{period:"Q4 2026"},{field:"adjusted EBITDA"},{sourceEvidence:"YTD"},{sourceEvidence:""}])
    assert.equal(run(a,{...b,...mod}).length,0);
  assert.equal(run(a,b,{...b,value:"1"}).length,0);
  assert.equal(compare([{reportUpdates:[{aiMetrics:[a,b]}]}],"2026-12-17").length,0);
});
test("recovery lanes are prompts, not mappings",()=>{
  for(const company of ["1500 Demonbreun","1500 Demonbruen parcel"])assert.match(lane({company}),/Separate/);
  assert.match(lane({company:"Public Square"}),/custodian/);
  assert.match(lane({company:"Gold"}),/custody/);
  assert.match(lane({company:"Tyne House Properties"}),/loan/);
  assert.match(lane({company:"Huseyin Ustunkaya"}),/loan/);
  assert.match(lane({routingStatus:"shared-advisor-only"}),/owner/);
});
