const test=require("node:test");
const assert=require("node:assert/strict");
const fs=require("node:fs");
const path=require("node:path");
const {createAiEmailIntakeService}=require("../services/aiEmailIntakeService");
const {applyApprovedAiUpdateProposalToInvestment}=require("../services/aiUpdateProposalApplyService");
const user={role:"master-editor",email:"master@example.test"};
const now=new Date("2026-12-16T06:00:00Z");
const candidate={graphMessageId:"g1",internetMessageId:"<g1@example.test>",sender:"approved@example.test",receivedDateTime:"2026-12-02T12:00:00Z",eligibilityStatus:"not-yet-ingested"};
function setup({stateFailure=false,subject="Fwd: Example Theory 3Q26 Investor Letter",holdingChanges={}, factory=createAiEmailIntakeService,senderInvestmentScopes=""}={}){
  const row={id:"investment-1",company:"Example Theory",entity:"Lee Beaman",reportUpdates:[],...holdingChanges};
  const pdf={id:"p1",name:"3Q26 Investor Letter - Example Theory.pdf",isPdf:true,contentBytes:"YQ=="};
  const msg={...candidate,id:candidate.graphMessageId,subject,body:"Forwarded report for review.",bodyContentType:"text",attachments:[pdf],pdfAttachments:[pdf],hasAttachments:true};
  let extractedText="Page 1:\nExample Theory Q3 2026 Investor Letter\nRevenue was $42 million. Customer count was 43. This is an example quarterly report.\nPage 2:\nCash burn was $100 per month. Liquidity approximately $2000.";
  let rows=[row],proposals=[],state=null,writes=0,upserts=0;
  const forbidden=()=>{throw Error("Unexpected AI, upload, direct save, task or financial action");};
  const service=factory({
    graphMailService:{isConfigured:()=>true,fetchIntakeMessageById:async(id,{selectMessage})=>{
      assert.equal(id,candidate.graphMessageId);if(!selectMessage(msg))throw Object.assign(Error("Source mismatch"),{statusCode:403});return msg;
    }},
    stateService:{findByMessage:()=>state,messageDedupeKey:m=>m.internetMessageId,upsertEntry:entry=>{upserts++;if(stateFailure)throw Error("checkpoint unavailable");state=entry;}},
    allowedSenders:candidate.sender,allowedDomains:"example.test",senderInvestmentScopes,
    hasAnySourceProposal:()=>proposals.some(p=>p.sourceMessageKey===candidate.internetMessageId),
    sourceProposalSnapshot:()=>proposals.filter(p=>p.sourceMessageKey===candidate.internetMessageId),
    readInvestments:()=>rows,readReportProposals:()=>proposals,filterInvestmentsForUser:items=>items.filter(item=>!item.hidden),
    analyzePotentialNewDeals:forbidden,analyzeInvestmentUpdate:forbidden,saveAiUpdateProposal:forbidden,saveUpload:forbidden,
    extractPdfTextFromUpload:async()=>({combinedText:extractedText}),
    reconcilePendingSourceOpportunities:({sourceMessageKey,canonicalEntries,expectedSnapshot})=>{
      assert.equal(sourceMessageKey,candidate.internetMessageId);assert.deepEqual(expectedSnapshot,[]);
      assert.equal(canonicalEntries.length,1);const p={...canonicalEntries[0],id:"pending-1"};writes++;proposals.push(p);return {proposals:[p],supersededProposals:[]};
    }
  });
  return {service,row,msg,pdf,proposals,counts:()=>({writes,upserts}),setRows:v=>{rows=v;},changeText:()=>{extractedText+=" different extracted evidence";},
    inspect:()=>service.inspectHistoricalSource({user,candidate,now}),stage:(previewFingerprint,extra={})=>service.stageHistoricalReportPreview({user,candidate,now,previewFingerprint,confirm:true,...extra})};
}
test("exact inspected PDF yields one explicit pending report, never interpreted facts or portfolio changes",async()=>{
  const s=setup();const result=await s.inspect();assert.equal(result.recoveryPreview.status,"preview-only");
  assert.match(result.recoveryPreview.previewFingerprint,/^[a-f0-9]{64}$/);
  assert.deepEqual(s.counts(),{writes:0,upserts:0});
  const staged=await s.stage(result.recoveryPreview.previewFingerprint);
  assert.deepEqual(staged,{status:"pending",proposalsCreated:1,proposalId:"pending-1",company:s.row.company,entity:s.row.entity,period:"Q3 2026",stateRecorded:true});
  const p=s.proposals[0];assert.equal(p.investmentId,s.row.id);assert.equal(p.status,"pending");assert.equal(p.proposalType,"investment-update");
  assert.deepEqual(p.proposedChanges,[]);assert.deepEqual(p.extractedData.facts,[]);assert.deepEqual(p.extractedData.materialDevelopments,[]);assert.deepEqual(p.documents,[]);
  assert.deepEqual(p.extractedData.historicalReport.passages,result.recoveryPreview.passages);
  assert.deepEqual(s.row.reportUpdates,[]);assert.deepEqual(s.counts(),{writes:1,upserts:1});
  await assert.rejects(s.stage(result.recoveryPreview.previewFingerprint),{statusCode:409});assert.equal(s.proposals.length,1);
});
test("confirmation, role, source bytes, extraction, holding, history and prior proposal changes fail closed",async()=>{
  for(const mutate of [
    s=>({confirm:false}),s=>({user:{...user,role:"editor"}}),s=>({previewFingerprint:"f".repeat(64)}),
    s=>{s.pdf.contentBytes="Yg==";},s=>s.changeText(),s=>{s.row.company="Other Theory";},
    s=>{s.row.entity="Beaman Ventures";},s=>{s.row.hidden=true;},
    s=>{s.row.reportUpdates.push({title:"Q2 2026 investor letter"});},
    s=>{s.proposals.push({investmentId:s.row.id,subject:"Q3 2026 investor letter",status:"rejected"});},
    s=>{s.msg.sender="unapproved@example.test";},
    s=>s.setRows([s.row,{...s.row,id:"different"}])
  ]){
    const s=setup();const preview=(await s.inspect()).recoveryPreview;const options=mutate(s)||{};
    await assert.rejects(s.stage(preview.previewFingerprint,options));assert.deepEqual(s.counts(),{writes:0,upserts:0});
  }
});
test("no controlled fingerprint for funding, no PDF or a duplicate report; generic historical report analysis blocked",async()=>{
  for(const s of [setup({subject:"Capital call Q3 2026"}),setup({holdingChanges:{reportUpdates:[{title:"Q3 2026"}]}})]){
    assert.equal((await s.inspect()).recoveryPreview?.previewFingerprint,undefined);
    await assert.rejects(s.stage("a".repeat(64)));assert.equal(s.counts().writes,0);
  }
  const s=setup();await assert.rejects(s.service.recoverHistoricalSource({user,candidate,now}),/controlled source preview/);assert.equal(s.counts().writes,0);
});
test("checkpoint failure leaves a single pending report and replay blocked",async()=>{
  const s=setup({stateFailure:true}),preview=(await s.inspect()).recoveryPreview;
  const staged=await s.stage(preview.previewFingerprint);assert.equal(staged.stateRecorded,false);
  await assert.rejects(s.stage(preview.previewFingerprint),{statusCode:409});assert.deepEqual(s.counts(),{writes:1,upserts:1});
});
test("separate approval archives only report evidence; no financial metrics or fields and repeat approval idempotent",async()=>{
  const s=setup(),preview=(await s.inspect()).recoveryPreview;await s.stage(preview.previewFingerprint);
  const p={...s.proposals[0],status:"approved"};let writes=0;
  const args={proposal:p,investment:s.row,approver:user.email,approvedAt:now.toISOString(),updateInvestment:(id,patch)=>{
    writes++;assert.equal(id,s.row.id);assert.deepEqual(Object.keys(patch),["reportUpdates"]);s.row.reportUpdates=patch.reportUpdates;return s.row;
  }};
  const result=applyApprovedAiUpdateProposalToInvestment(args);
  assert.equal(result.applied,true);assert.deepEqual(result.appendedReportUpdate.aiMetrics,[]);assert.equal(result.appendedReportUpdate.expectedMoic,null);
  assert.match(result.appendedReportUpdate.originalNotes,/Unverified extracted source passages/);
  assert.match(result.appendedReportUpdate.originalNotes,/PDF page 1/);assert.equal(result.appendedReportUpdate.reportPeriod,"Q3 2026");
  assert.equal(applyApprovedAiUpdateProposalToInvestment(args).applied,true);assert.equal(writes,1);
});
test("approval blocks stale investor, duplicate quarter, tampered extracted passages and financial fields",async()=>{
  const s=setup(),preview=(await s.inspect()).recoveryPreview;await s.stage(preview.previewFingerprint);
  const original=s.proposals[0];
  for(const [proposal,investment] of [
    [original,{...s.row,entity:"Other"}],
    [original,{...s.row,reportUpdates:[{title:"Q3 2026 prior report"}]}],
    [{...original,proposedChanges:[{field:"valuation",value:4}]},s.row],
    [{...original,extractedData:{...original.extractedData,historicalReport:{...original.extractedData.historicalReport,passages:[]}}},s.row]
  ]){
    assert.throws(()=>applyApprovedAiUpdateProposalToInvestment({proposal,investment,updateInvestment:()=>assert.fail("Unexpected portfolio write")}));
  }
});
test("only dedicated confirmed route can stage; generic submission and reanalysis reject reserved historical marker",()=>{
  const server=fs.readFileSync(path.join(__dirname,"../server.js"),"utf8");
  const app=fs.readFileSync(path.join(__dirname,"../public/app.js"),"utf8");
  const route=server.slice(server.indexOf('url.pathname==="/api/bv-intelligence/historical-stage-report"'),server.indexOf('url.pathname==="/api/bv-intelligence/historical-inspect"'));
  assert.match(route,/payload.confirm!==true/);assert.match(route,/TEAM_USERS\[user.email\]\?\.role!=="master-editor"/);
  assert.match(route,/intakeCoordinator.run/);assert.match(route,/selection.resolve/);assert.match(route,/selection.consume/);
  assert.match(server,/Historical report proposals must originate from the controlled preview/);
  assert.match(server,/Controlled historical reports cannot be reanalyzed/);
  assert.match(app,/window.confirm\("Stage exactly /);assert.match(app,/previewFingerprint:preview.previewFingerprint,confirm:true/);
  assert.match(app,/window.confirm\("Archive only these unverified historical report passages/);
});

test("controlled historical PDF recovery cannot stage outside the exact sender scope", async () => {
  const original = setup();
  const reviewed = await original.inspect();
  const restricted = setup({senderInvestmentScopes:JSON.stringify({[candidate.sender]:["different-id"]})});
  const result = await restricted.inspect();
  assert.equal(result.investmentIdentity.status,"unresolved");
  assert.equal(result.recoveryPreview?.previewFingerprint,undefined);
  await assert.rejects(restricted.stage(reviewed.recoveryPreview.previewFingerprint),{statusCode:409});
  assert.deepEqual(restricted.counts(),{writes:0,upserts:0});
});

// Inject synthetic message fingerprints in an isolated module, never through
// application settings, request parameters or a production test switch.
function reviewedFixture(period="Q2 2026"){
  const subject="Healing Innovations | "+period+" Update";
  const key=require("node:crypto").createHash("sha256").update(JSON.stringify([
    candidate.internetMessageId,candidate.sender,new Date(candidate.receivedDateTime).toISOString(),subject
  ])).digest("hex");
  const filename=require.resolve("../services/aiEmailIntakeService");
  const code=fs.readFileSync(filename,"utf8");
  const isolated={exports:{}};
  require("node:vm").runInThisContext("(function(module,require){"+code+
    "\nreviewedSources.set("+JSON.stringify(key)+","+JSON.stringify(period)+");})")
    (isolated,require("node:module").createRequire(filename));
  const f=setup({subject,factory:isolated.exports.createAiEmailIntakeService,
    holdingChanges:{company:"Healing Innovations",entity:"Beaman Ventures"}});
  Object.assign(f.msg,{hasAttachments:false,attachments:[],pdfAttachments:[],
    body:"Healing Innovations "+period+" operating update. Our units deployed and patients treated increased this quarter. See the cumulative patient comparison."});
  return f;
}
test("each reviewed email requires explicit confirmation and stages once, never as PDF or financial data",async()=>{
 for(const period of ["Q1 2026","Q2 2026"]){
   const f=reviewedFixture(period),p=(await f.inspect()).recoveryPreview;
   assert.equal(p.period,period);
   await assert.rejects(f.stage(p.previewFingerprint,{confirm:false}));
   assert.equal((await f.stage(p.previewFingerprint)).status,"pending");
   assert.deepEqual(f.proposals[0].proposedChanges,[]);
   assert.equal(f.proposals[0].sourceType,"Historical quarterly email");
   await assert.rejects(f.stage(p.previewFingerprint));
   assert.equal(f.counts().writes,1);
 }
});
test("modified body, ambiguous investor, new attachments and prior quarter evidence prevent writes",async()=>{
 for(const change of [f=>f.msg.body+=" revised",f=>f.setRows([f.row,{...f.row,id:"other"}]),
   f=>f.msg.hasAttachments=true,f=>f.row.reportUpdates.push({title:"2Q26 update"}),
   f=>f.proposals.push({investmentId:f.row.id,extractedData:{historicalReport:{period:"Q2 2026"}}}),
   f=>f.row.entity="Other investor",f=>f.msg.body+=" wire instructions"]){
   const f=reviewedFixture(),p=(await f.inspect()).recoveryPreview;
   change(f);await assert.rejects(f.stage(p.previewFingerprint));assert.equal(f.counts().writes,0);
 }
});
test("parallel vehicle correspondence and unlisted lookalike subjects cannot stage",async()=>{
 const family=reviewedFixture("family");
 assert.match((await family.inspect()).investmentIdentity.reason,/family commentary/);
 for(const f of [family,setup({subject:"Healing Innovations | Q2 2026 Update"})]){
   assert.ok(!(await f.inspect()).recoveryPreview?.previewFingerprint);
   await assert.rejects(f.stage("a".repeat(64)));assert.equal(f.counts().writes,0);
 }
});

test("historical mail with explicit sender-identity warnings is read-only even when pinned",async()=>{
  for(const warning of [
    "Potential Impersonation. The sender's identity could not be verified.",
    "The sender’s identity could not be verified.",
    "Someone may be impersonating the sender.",
    "<div>Potential <strong>Impersonation</strong></div>",
    "\n-----Original Message-----\nPotential Impersonation"
  ]){
    const f=reviewedFixture();
    f.msg.body+=warning;
    if(warning.startsWith("<div>"))f.msg.bodyContentType="html";
    const r=await f.inspect();
    assert.equal(r.recoveryPreview.status,"blocked");
    assert.match(r.recoveryPreview.reason,/impersonation warning/);
    assert.equal(r.recoveryPreview.previewFingerprint,undefined);
    await assert.rejects(f.stage("a".repeat(64)));
    assert.deepEqual(f.counts(),{writes:0,upserts:0});
  }
});
test("sender warning added after a preview blocks stale staging and PDF recovery",async()=>{
  for(const f of [reviewedFixture(),setup()]){
    const p=(await f.inspect()).recoveryPreview;
    assert.equal(p.status,"preview-only");
    f.msg.body+="\nPotential Impersonation";
    await assert.rejects(f.stage(p.previewFingerprint));
    assert.deepEqual(f.counts(),{writes:0,upserts:0});
    assert.equal((await f.inspect()).recoveryPreview.status,"blocked");
  }
});
test("ordinary external-email caution without identity warning is not an impersonation hold",async()=>{
  const f=reviewedFixture();
  f.msg.body+="\nExternal email: Be careful with attachments or links.";
  assert.equal((await f.inspect()).recoveryPreview.status,"preview-only");
  assert.deepEqual(f.counts(),{writes:0,upserts:0});
});
