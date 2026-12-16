const test=require("node:test");
const assert=require("node:assert/strict");
const {createAiEmailIntakeService}=require("../services/aiEmailIntakeService");
const master={email:"master@example.test",role:"master-editor"};
const now=new Date("2026-12-16T06:00:00Z");
const sender="approved@example.test";
const candidate={graphMessageId:"source",internetMessageId:"<source@example.test>",sender,
  receivedDateTime:"2026-12-02T12:00:00Z",eligibilityStatus:"not-yet-ingested"};
function setup({state=null,existing=false,changed={},race="",allowedSenders=sender,withPdfs=false,subject="Quarterly investor report"}={}){
  let prior=state,hasProposal=existing,metadataReads=0,bodyReads=0,pdfReads=0,writeCalls=0;
  const forbidden=()=>{writeCalls++;throw Error("Unexpected analysis, communication or persistence");};
  const msg={...candidate,id:candidate.graphMessageId,subject,body:"Current report.\nBegin forwarded message:\nOriginal shareholder letter.\n"+"x".repeat(14000),bodyContentType:"text",
    attachments:[],pdfAttachments:[],unresolvedAttachments:[],hasAttachments:withPdfs};
  if(withPdfs){
    const pdfs=[{id:"p1",name:"first.pdf",isPdf:true,contentBytes:"YQ=="},{id:"p2",name:"second.pdf",isPdf:true,contentBytes:"Yg=="}];
    msg.attachments=[...pdfs,{id:"doc",name:"statement.docx",isPdf:false}];msg.pdfAttachments=pdfs;
    msg.unresolvedAttachments=[{name:"locked.pdf"}];
  }
  const change=()=>{hasProposal=true;};
  const graphMailService={isConfigured:()=>true,fetchIntakeMessageById:async(id,{expectedInternetMessageId,selectMessage})=>{
    metadataReads++;assert.equal(id,candidate.graphMessageId);
    if(expectedInternetMessageId!==msg.internetMessageId)throw Object.assign(Error("Identity mismatch"),{statusCode:403});
    const actual={...msg,...changed};
    if(race==="before-body")change();
    if(!selectMessage(actual))throw Object.assign(Error("Outside scope"),{statusCode:403});
    bodyReads++;
    if(race==="after-body")change();
    return actual;
  }};
  const service=createAiEmailIntakeService({graphMailService,allowedSenders,allowedDomains:"example.test",
    stateService:{findByMessage:()=>prior,upsertEntry:forbidden,messageDedupeKey:forbidden},
    hasAnySourceProposal:()=>hasProposal,sourceProposalSnapshot:forbidden,
    saveAiUpdateProposal:forbidden,saveUpload:forbidden,reconcilePendingSourceOpportunities:forbidden,
    analyzeAiUpdate:forbidden,analyzePotentialNewDeals:forbidden,
    readInvestments:forbidden,
    extractPdfTextFromUpload:async()=>{pdfReads++;if(race==="during-pdf")change();return {combinedText:"PDF evidence "+ "z".repeat(15000)};}
  });
  return {service,run:(selected=candidate,user=master,attachmentSelection=null)=>service.inspectHistoricalSource({user,candidate:selected,now,attachmentSelection}),
    counts:()=>({metadataReads,bodyReads,pdfReads,writeCalls})};
}
test("new selected source returns bounded body and parsed PDF excerpts without AI or state writes",async()=>{
  const s=setup({withPdfs:true});
  const result=await s.run();
  assert.equal(result.eligibilityStatus,"not-yet-ingested");
  assert.match(result.body.text,/Current report/);
  assert.match(result.originalBody.text,/Original shareholder letter/);
  assert.equal(result.originalBody.text.length,12000);
  assert.equal(result.originalBody.truncated,true);
  assert.equal(result.attachments[0].text.length,12000);
  assert.equal(result.attachments[1].text.length,12000);
  assert.equal(result.attachments[0].status,"Extracted");
  assert.equal(result.attachments[2].status,"Not parsed");
  assert.equal(result.attachments[3].status,"Not parsed");
  assert.deepEqual(result.audits,[]);
  assert.deepEqual(s.counts(),{metadataReads:1,bodyReads:1,pdfReads:2,writeCalls:0});
});
test("funding source is inspect-only even when no prior intake record exists",async()=>{
  const s=setup({subject:"Fwd: Capital call due Friday"});
  const result=await s.run();
  assert.equal(result.attention.kind,"funding-action");
  assert.equal(result.eligibilityStatus,"not-yet-ingested");
  assert.equal(result.proposalIds,undefined);
  assert.equal(s.counts().writeCalls,0);
});
test("skipped and retry eligible selections return saved diagnostics but never reprocess",async()=>{
  for(const [status,eligibilityStatus] of [["skipped","previously-skipped"],["failed","retry-eligible"]]){
    const prior={...candidate,status,proposalIds:[],processedAt:"2026-12-10T12:00:00Z",analysisAudits:[{skipReason:"Earlier disposition",warnings:["Review"]}]};
    const s=setup({state:prior});
    const result=await s.run({...candidate,eligibilityStatus});
    assert.equal(result.eligibilityStatus,eligibilityStatus);
    assert.equal(result.audits[0].skipReason,"Earlier disposition");
    assert.equal(s.counts().writeCalls,0);
  }
});
test("role, exact sender, prior proposal, mismatched status, and changed identity fail closed",async()=>{
  for(const [opts,selected,user,code] of [
    [{},candidate,{...master,role:"viewer"},403],
    [{allowedSenders:""},candidate,master,403],
    [{existing:true},candidate,master,409],
    [{state:{...candidate,status:"skipped",proposalIds:[]}},candidate,master,409],
    [{}, {...candidate,sender:"other@example.test"},master,409],
    [{changed:{sender:"other@example.test"}},candidate,master,403],
    [{changed:{receivedDateTime:"2026-12-03T12:00:00Z"}},candidate,master,403],
    [{changed:{id:"different"}},candidate,master,403],
    [{changed:{internetMessageId:"<different@example.test>"}},candidate,master,403]
  ]){
    const s=setup(opts);await assert.rejects(s.run(selected,user),{statusCode:code});
    assert.equal(s.counts().bodyReads,0);assert.equal(s.counts().writeCalls,0);
  }
});
test("source state changes before body or while reading or extracting prevent disclosure",async()=>{
  for(const race of ["before-body","after-body","during-pdf"]){
    const s=setup({race,withPdfs:race==="during-pdf"});
    await assert.rejects(s.run(),{statusCode:race==="before-body"?403:409});
    assert.equal(s.counts().writeCalls,0);
  }
});


test("PDF continuation retrieves only the selected extraction using the same exact source, with no writes",async()=>{
  const s=setup({withPdfs:true});
  const initial=await s.run();
  const selected=initial.attachments[0].continuation;
  assert.equal(selected.index,0);assert.equal(selected.offset,12000);
  assert.match(selected.fingerprint,/^[a-f0-9]{64}$/);
  const part=(await s.run(candidate,master,selected)).attachmentExcerpt;
  assert.equal(part.name,"first.pdf");
  assert.equal(part.offset,12000);
  assert.equal(part.nextOffset,null);
  assert.equal(initial.attachments[0].text+part.text,"PDF evidence "+"z".repeat(15000));
  assert.equal(part.characters,15013);
  assert.notEqual(selected.fingerprint,initial.attachments[1].continuation.fingerprint);
  assert.deepEqual(s.counts(),{metadataReads:2,bodyReads:2,pdfReads:3,writeCalls:0});
});
test("tampered fingerprint, wrong attachment, invalid offset, ineligible source and state race fail closed",async()=>{
  const first=await setup({withPdfs:true}).run();
  const selected=first.attachments[0].continuation;
  for(const [opts,selection,code] of [
    [{},{...selected,fingerprint:"a".repeat(64)},409],
    [{},{...selected,index:1},409],
    [{},{...selected,index:99},409],
    [{},{...selected,offset:Infinity},400],
    [{},{...selected,offset:-1},400],
    [{},{...selected,offset:99999},409],
    [{},{...selected,extra:true},400],
    [{existing:true},selected,409],
    [{race:"during-pdf"},selected,409]
  ]){
    const s=setup({withPdfs:true,...opts});
    await assert.rejects(s.run(candidate,master,selection),{statusCode:code});
    assert.equal(s.counts().writeCalls,0);
  }
});
