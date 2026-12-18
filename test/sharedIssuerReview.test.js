const test=require("node:test");
const assert=require("node:assert/strict");
const {historicalReportIdentity}=require("../services/aiEmailIntakeService");
const {recoveryPlan}=require("../public/aiUpdateSafety");
const investments=["Beaman Ventures","Lee Beaman"].map((entity,i)=>({id:String(i),company:"Federated Maritime",entity,status:"Approved",coverage:"missing"}));
function resolve(extra={}){
  return historicalReportIdentity({message:{subject:"Fwd: GW US MARITIME FUND LP - Q2 2026 Investor Letter"},
    prepared:{source:{attachments:[{name:"Jun 2026 Investor Letter FE.pdf",text:"Federated Maritime, LLC"}]}},
    visibleIds:new Set(["0","1"]),allowsOwner:()=>true,investments,onMatch:()=>assert.fail("no single-owner staging"),...extra});
}
test("one issuer report appears for both owners without clearing their gaps",()=>{
  const r=resolve();
  assert.equal(r.status,"shared-report");
  assert.equal(r.positions.length,2);
  const plan=recoveryPlan([{shared:r.positions,hold:r.reason}],{rows:investments});
  assert.equal(plan.reviewed.length,2);
  assert.equal(plan.outstanding.length,2);
});
test("respect visibility, sender restrictions and active ownership",()=>{
  assert.deepEqual(resolve({visibleIds:new Set(["0"])}).positions.map(p=>p.entity),["Beaman Ventures"]);
  assert.deepEqual(resolve({allowsOwner:id=>id==="1"}).positions.map(p=>p.entity),["Lee Beaman"]);
  assert.equal(resolve({allowsOwner:()=>false}).status,"unresolved");
  assert.equal(resolve({investments:investments.map(p=>({...p,status:"Exited"}))}).status,"unresolved");
  assert.equal(resolve({prepared:{}}).status,"unresolved");
});
