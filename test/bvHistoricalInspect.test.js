const test=require("node:test");
const assert=require("node:assert/strict");
const {createAiEmailIntakeService,historicalReportIdentity,historicalQuarterLabels,historicalRecoveryPreview,historicalReportPassages}=require("../services/aiEmailIntakeService");
const master={email:"master@example.test",role:"master-editor"};
const now=new Date("2026-12-16T06:00:00Z");
const sender="approved@example.test";
const candidate={graphMessageId:"source",internetMessageId:"<source@example.test>",sender,
  receivedDateTime:"2026-12-02T12:00:00Z",eligibilityStatus:"not-yet-ingested"};
function setup({state=null,existing=false,changed={},race="",allowedSenders=sender,withPdfs=false,subject="Quarterly investor report",investments=[],visible=investments,reportProposals=[],extractedText="PDF evidence "+"z".repeat(15000)}={}){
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
    readInvestments:()=>investments,readReportProposals:()=>reportProposals,filterInvestmentsForUser:()=>visible,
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

const quarterlyText=[
  "Page 1:\nExample Theory investor letter 3Q26. Revenue and assets under management are discussed. Run rate revenue was reported as $1.4 million.",
  "Page 2:\nThe proposed bridge is not funded. See the liquidity section later. Customer count was 43 and new customers increased.",
  "Page 3:\nCash flow and liquidity. Recurring cash burn rate was reported at approximately $20K per month. Total liquidity was $521K as of quarter end. Customer churn increased."
].join("\n\n");
const quarterlyHolding={...holding,reportUpdates:[]};
const quarterlyDocument={name:reportName,text:quarterlyText};
const recovery=({row=quarterlyHolding,document=quarterlyDocument,subject=reportSubject,date="2026-12-02T12:00:00Z",proposals=[]}={})=>
  historicalRecoveryPreview({message:{subject,receivedDateTime:date},match:{row,document},readReportProposals:()=>proposals});

test("quarterly labels are explicit, consistent and recognize reversed and abbreviated years",()=>{
  for(const label of ["3Q26 Investor Letter","2026 Q3 quarterly report","Q3 2026","Q3-26","Q3'26","Q32026"]){
    assert.deepEqual(historicalQuarterLabels(label),["Q3 2026"]);
  }
  assert.deepEqual(historicalQuarterLabels("as of 9/30/2026"),[]);
  assert.deepEqual(historicalQuarterLabels("Q3 2026 and Q4 2026"),["Q3 2026","Q4 2026"]);
  assert.deepEqual(historicalQuarterLabels("Q326v"),[]);
});
test("preview locates exact bounded passages and labels the reporting period without creating facts",()=>{
  const result=recovery();
  assert.equal(result.status,"preview-only");assert.equal(result.period,"Q3 2026");
  assert.equal(result.company,holding.company);assert.equal(result.entity,holding.entity);
  assert.match(result.reason,/not proof of no duplicate/);
  assert.equal(result.proposedChanges,undefined);assert.equal(result.proposalId,undefined);
  assert.ok(result.passages.length>=5);assert.ok(result.passages.length<=6);
  const cash=result.passages.find(item=>item.topic==="Cash burn");
  const liquid=result.passages.find(item=>item.topic==="Liquidity");
  assert.equal(cash.page,3);assert.equal(liquid.page,3);assert.match(liquid.text,/Total liquidity was/);
  for(const item of result.passages){
    assert.equal(item.text,quarterlyText.slice(item.start,item.end));assert.ok(item.text.length<=370);
  }
  assert.deepEqual(historicalReportPassages("Page 2:\nRevenue reported"),[]);
});
test("duplicate screening includes alternate-source saved reports and all proposal states",()=>{
  for(const options of [
    {row:{...quarterlyHolding,reportUpdates:[{title:"Previous Q3 2026 report"}]}},
    {row:{...quarterlyHolding,reportUpdates:[{aiSourceFilename:reportName.toUpperCase()}]}},
    {proposals:[{investmentId:holding.id,status:"rejected",subject:"Fwd: Example Theory Q3 2026 update"}]},
    {proposals:[{investmentId:holding.id,status:"pending",extractedData:{source:{filename:reportName}}}]},
    {proposals:[{investmentId:holding.id,status:"approved",subject:"Earlier 3Q26 report"}]}
  ])assert.equal(recovery(options).status,"blocked");
  assert.equal(recovery({proposals:[{investmentId:"another",subject:"Q3 2026 quarterly report"}]}).status,"preview-only");
  assert.equal(recovery({row:{...quarterlyHolding,reportUpdates:[{title:"Q2 2026 report"}]}}).status,"preview-only");
});
test("recovery preview refuses missing history, mismatched/future periods, unsupported or truncated documents",()=>{
  for(const options of [
    {row:holding},{proposals:null},{document:null},
    {document:{...quarterlyDocument,name:"Q4 2026 report.pdf"}},
    {subject:"Example Theory quarterly report"},
    {date:"2026-08-01T00:00:00Z"},
    {document:{...quarterlyDocument,text:"x".repeat(60000)}},
    {document:{...quarterlyDocument,text:"unlabeled revenue ".repeat(100)}}
  ])assert.equal(recovery(options).status,"blocked");
  assert.equal(historicalRecoveryPreview({message:{subject:reportSubject,receivedDateTime:"2026-12-02"},match:{row:quarterlyHolding,document:quarterlyDocument},readReportProposals:()=>{throw Error("unavailable")}}).status,"blocked");
});
test("production inspection exposes only a non-persisting matched PDF recovery preview and checks prior proposals",async()=>{
  const pdf={id:"quarterly",name:reportName,isPdf:true,contentBytes:"YQ=="};
  const parameters={subject:reportSubject,changed:{hasAttachments:true,attachments:[pdf],pdfAttachments:[pdf]},
    investments:[quarterlyHolding],extractedText:quarterlyText};
  const s=setup(parameters);const result=await s.run();
  assert.equal(result.recoveryPreview.status,"preview-only");
  assert.equal(result.recoveryPreview.entity,holding.entity);
  assert.equal(s.counts().writeCalls,0);
  const duplicated=setup({...parameters,reportProposals:[{investmentId:holding.id,subject:"Q3 2026 prior report"}]});
  assert.equal((await duplicated.run()).recoveryPreview.status,"blocked");
  assert.equal(duplicated.counts().writeCalls,0);
  const hidden=setup({...parameters,visible:[]});
  assert.equal((await hidden.run()).recoveryPreview,undefined);
  assert.equal(hidden.counts().writeCalls,0);
});
