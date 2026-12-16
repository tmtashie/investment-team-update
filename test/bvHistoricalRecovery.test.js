const test=require("node:test");
const assert=require("node:assert/strict");
const {createAiEmailIntakeService}=require("../services/aiEmailIntakeService");
const {createHistoricalSelectionStore}=require("../services/historicalSelectionStore");
const master={email:"master@example.test",role:"master-editor"};
const other={email:"other@example.test",role:"master-editor"};
const viewer={...master,role:"viewer"};
const sender="approved@example.test";
const now=new Date("2026-12-16T05:00:00Z");
const selected={graphMessageId:"source1",internetMessageId:"<source1@example.test>",sender,receivedDateTime:"2026-12-02T12:00:00Z",eligibilityStatus:"not-yet-ingested",subject:"Quarterly update"};
test("Preview tokens are owner-bound, expiring and single-use; no raw source IDs are returned",()=>{
  let time=1000,count=0;
  const selection=createHistoricalSelectionStore({now:()=>time,makeToken:()=>String(++count).padStart(64,"0"),ttlMs:100});
  const [row,sibling]=selection.issue(master,[selected,{...selected,graphMessageId:"other-source",internetMessageId:"<other-source@example.test>"}]);
  assert.equal(row.graphMessageId,undefined);assert.equal(row.internetMessageId,undefined);
  assert.throws(()=>selection.resolve(other,row.recoveryToken),{statusCode:409});
  assert.throws(()=>selection.resolve(viewer,row.recoveryToken),{statusCode:409});
  assert.deepEqual(selection.resolve(master,row.recoveryToken),Object.fromEntries(["graphMessageId","internetMessageId","sender","receivedDateTime","eligibilityStatus"].map(k=>[k,selected[k]])));
  selection.consume(master,row.recoveryToken);
  assert.throws(()=>selection.resolve(master,row.recoveryToken),{statusCode:409});
  assert.throws(()=>selection.resolve(master,sibling.recoveryToken),{statusCode:409});
  const [second]=selection.issue(master,[selected]);const [third]=selection.issue(master,[selected]);
  assert.throws(()=>selection.resolve(master,second.recoveryToken),{statusCode:409});
  time+=101;assert.throws(()=>selection.resolve(master,third.recoveryToken),{statusCode:409});
});
function setup({prior=null,existing=false,changedSender=false,changeDuringAnalysis=false,skip=false,failedAnalysis=false,selectionStatus="not-yet-ingested"}={}) {
  let state=prior,hasProposal=existing,read=0,analyzed=0,staged=0,upserted=0;
  const source={...selected,id:selected.graphMessageId,body:"The company secured a new commercial contract and is raising $1 million in capital.",hasAttachments:false,attachments:[],pdfAttachments:[],skippedAttachments:[],bodyContentType:"text"};
  const graphMailService={isConfigured:()=>true,fetchIntakeMessageById:async(id,{expectedInternetMessageId,selectMessage})=>{
    read++;assert.equal(id,source.id);assert.equal(expectedInternetMessageId,source.internetMessageId);
    const msg={...source,...(changedSender?{sender:"other@example.test"}:{})};
    if(!selectMessage(msg))throw Object.assign(Error("Not eligible"),{statusCode:403});
    return msg;
  }};
  const service=createAiEmailIntakeService({
    graphMailService,allowedSenders:sender,allowedDomains:"example.test",
    stateService:{findByMessage:()=>state,messageDedupeKey:m=>m.internetMessageId,upsertEntry:entry=>{upserted++;state=entry;}},
    hasAnySourceProposal:()=>hasProposal,sourceProposalSnapshot:()=>hasProposal?[{id:"already"}]:[],
    readInvestments:()=>[],filterInvestmentsForUser:x=>x,
    saveAiUpdateProposal:()=>{throw Error("Non-atomic direct proposal write");},
    saveUpload:()=>{throw Error("No attachment expected");},
    analyzePotentialNewDeals:async({source})=>{
      analyzed++;
      if(failedAnalysis)throw Error("AI failed");
      if(changeDuringAnalysis)hasProposal=true;
      return [{source,opportunity:{name:"Example investment",opportunityId:"deal1"},result:skip?{route:"not-a-deal"}:{route:"new-deal",analysis:{matchResult:{confidence:.9,reason:"test",status:"no-match"},dealData:{dealSummary:{value:"Investment"}}}}}];
    },
    reconcilePendingSourceOpportunities:({canonicalEntries,expectedSnapshot})=>{
      assert.deepEqual(expectedSnapshot,[]);assert.ok(canonicalEntries.every(p=>p.status==="pending"));staged+=canonicalEntries.length;hasProposal=true;return {proposals:canonicalEntries.map(p=>({...p,id:"pending-1"})),supersededProposals:[]};
    }
  });
  return {service,run:(user=master,candidate={...selected,eligibilityStatus:selectionStatus})=>service.recoverHistoricalSource({user,candidate,now}),counts:()=>({read,analyzed,staged,upserted})};
}
test("Selected new source creates only pending proposals and cannot be staged twice",async()=>{
  const s=setup();const result=await s.run();
  assert.equal(result.status,"processed");assert.deepEqual(result.proposalIds,["pending-1"]);
  assert.deepEqual(s.counts(),{read:1,analyzed:1,staged:1,upserted:1});
  await assert.rejects(s.run(),{statusCode:409});
  assert.equal(s.counts().read,1);
});
test("A previous proposal, wrong role, changed state, unapproved sender or altered identity blocks staging",async()=>{
  for(const [opts,user,candidate,code] of [
    [{existing:true},master,selected,409],
    [{},viewer,selected,403],
    [{prior:{...selected,status:"processed",proposalIds:[]}},master,selected,409],
    [{changedSender:true},master,selected,403],
    [{},master,{...selected,sender:"else@example.test"},409],
    [{},master,{...selected,receivedDateTime:"2026-12-03T12:00:00Z"},403],
    [{},master,{...selected,internetMessageId:"<other@sample.test>"},undefined],
    [{changeDuringAnalysis:true},master,selected,409]
  ]){
    const s=setup(opts);
    await assert.rejects(s.run(user,candidate),code?{statusCode:code}:undefined);
    assert.equal(s.counts().staged,0);assert.equal(s.counts().upserted,0);
  }
});
test("Recovery does not create speculative proposals when classification skips; errors leave intake state unchanged",async()=>{
  const prior={...selected,status:"skipped",proposalIds:[]};
  const s=setup({prior,skip:true,selectionStatus:"previously-skipped"});
  const result=await s.run();assert.equal(result.status,"skipped");assert.equal(s.counts().staged,0);assert.equal(s.counts().upserted,1);
  const failure=setup({failedAnalysis:true});await assert.rejects(failure.run(),/AI failed/);assert.equal(failure.counts().upserted,0);assert.equal(failure.counts().staged,0);
});
