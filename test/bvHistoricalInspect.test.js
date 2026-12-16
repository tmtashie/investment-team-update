const test=require("node:test");
const assert=require("node:assert/strict");
const {createAiEmailIntakeService,historicalReportIdentity}=require("../services/aiEmailIntakeService");
const master={email:"master@example.test",role:"master-editor"};
const now=new Date("2026-12-16T06:00:00Z");
const sender="approved@example.test";
const candidate={graphMessageId:"source",internetMessageId:"<source@example.test>",sender,
  receivedDateTime:"2026-12-02T12:00:00Z",eligibilityStatus:"not-yet-ingested"};
function setup({state=null,existing=false,changed={},race="",allowedSenders=sender,withPdfs=false,subject="Quarterly investor report",investments=[],visible=investments,extractedText="PDF evidence "+"z".repeat(15000)}={}){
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
    readInvestments:()=>investments,filterInvestmentsForUser:()=>visible,
    extractPdfTextFromUpload:async()=>{pdfReads++;if(race==="during-pdf")change();return {combinedText:extractedText};}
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

const holding={id:"one",company:"Example Theory",entity:"Investor A",investmentAliases:[]};
const reportSubject="Fwd: Example Theory 3Q26 Investor Letter";
const reportName="3Q26 Investor Letter - Example Theory.pdf";
const reportText="Page 1: Example Theory HoldCo Investor Letter 3Q26. Report content.";
const reportIdentity=({subject=reportSubject,bodyText="",message={},docs=[{name:reportName,text:reportText}],rows=[holding],visible=rows}={})=>
  historicalReportIdentity({message:{subject,hasAttachments:docs.length>0,...message},bodyText,prepared:{source:{attachments:docs}},
    investments:rows,visibleIds:new Set(visible.map(row=>row.id))});

test("read-only candidate requires the same exact saved identity in subject, report filename and text",()=>{
  const matched=reportIdentity();
  assert.equal(matched.status,"candidate");
  assert.equal(matched.company,holding.company);assert.equal(matched.entity,holding.entity);
  assert.match(matched.evidence,/subject, PDF filename and opening extracted text/);
  assert.match(matched.reason,/Identity candidate only/);
  assert.equal(matched.id,undefined);
  for(const docs of [
    [{name:reportName,text:"Page 1: Other company"}],
    [{name:"Different investor letter.pdf",text:reportText}],
    [{name:"Example Theory White Paper.pdf",text:reportText}],
    [{name:reportName,text:""}],
    [{name:reportName,text:reportText},{name:reportName,text:reportText}]
  ])assert.equal(reportIdentity({docs}).status,"unresolved");
  assert.equal(reportIdentity({subject:"Fwd: Example Theorylabs investor letter"}).status,"unresolved");
});

test("ambiguous, restricted, conflicting fund series and incomplete matches reveal no saved holding",()=>{
  for(const opts of [
    {rows:[holding,{...holding,id:"two",entity:"Investor B"}],visible:[holding]},
    {rows:[holding],visible:[]},
    {rows:[{...holding,entity:""}]},
    {subject:"Fwd: Example Theory Fund II quarterly report"},
    {docs:[{name:reportName,text:reportText+" Fund III performance"}]},
    {docs:[{name:"Example Theory Fund III investor letter.pdf",text:reportText}]}
  ]){
    const result=reportIdentity(opts);assert.equal(result.status,"unresolved");assert.equal(result.company,undefined);assert.equal(result.entity,undefined);
  }
  const exactFund={...holding,company:"Example Theory Fund II"};
  const result=reportIdentity({subject:"Fwd: Example Theory Fund 2 quarterly report",
    docs:[{name:"Example Theory Fund 2 quarterly report.pdf",text:"Example Theory Fund 2 quarterly report"}],
    rows:[{...exactFund,investmentAliases:["Example Theory Fund 2"]}]});
  assert.equal(result.status,"candidate");
});

test("current direct text can corroborate the report, but a reply, bare title or funding/portal notice cannot",()=>{
  const direct={subject:"Example Theory investor update",docs:[],bodyText:"Example Theory reports quarterly progress."};
  assert.equal(reportIdentity(direct).status,"candidate");
  assert.equal(reportIdentity({...direct,bodyText:"See attached"}).status,"unresolved");
  assert.equal(reportIdentity({...direct,subject:"Re: Example Theory investor update"}).status,"unresolved");
  for(const subject of ["Example Theory capital call","Updated Documents Available: Example Theory"]){
    assert.equal(reportIdentity({subject}).status,"not-applicable");
  }
});

test("historical inspection exposes a candidate without AI, persistence, or portfolio mutation; continuation remains separate",async()=>{
  const pdf={id:"letter",name:reportName,isPdf:true,contentBytes:"YQ=="};
  const s=setup({subject:reportSubject,changed:{hasAttachments:true,attachments:[pdf],pdfAttachments:[pdf]},
    investments:[holding],extractedText:reportText+"z".repeat(15000)});
  const initial=await s.run();
  assert.equal(initial.investmentIdentity.status,"candidate");
  assert.equal(initial.investmentIdentity.entity,holding.entity);
  assert.equal((await s.run(candidate,master,initial.attachments[0].continuation)).investmentIdentity,undefined);
  assert.equal(s.counts().writeCalls,0);
});
