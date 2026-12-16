const test=require("node:test");
const assert=require("node:assert/strict");
const {createAiEmailIntakeService,historicalAttentionForSubject,forwardedReviewPolicy,resolveForwardedPortfolioMatch}=require("../services/aiEmailIntakeService");
const {createHistoricalSelectionStore}=require("../services/historicalSelectionStore");
const now=new Date("2026-12-16T06:00:00Z");
const master={email:"master@example.test",role:"master-editor"};
const sender="approved@example.test";
const entry=(id,subject,extra={})=>({graphMessageId:id,internetMessageId:"<"+id+"@example.test>",sender,subject,status:"skipped",proposalIds:[],receivedDateTime:"2026-12-12T12:00:00Z",processedAt:"2026-12-15T12:00:00Z",...extra});
test("Subject-only attention is conservative and does not infer amounts or obligations",()=>{
  assert.equal(historicalAttentionForSubject("Fwd: ACTION REQUIRED: Capital Call Due on 18-Dec-2026").kind,"funding-action");
  assert.equal(historicalAttentionForSubject("Distribution notice").kind,"fund-notice");
  assert.equal(historicalAttentionForSubject("Company December newsletter").kind,"portfolio-report");
  for(const subject of ["Fwd: 3Q26 Investor Letter", "Quarterly reports", "Annual updates", "Shareholder letter"]){
    assert.equal(historicalAttentionForSubject(subject).kind,"portfolio-report");
  }
  for(const subject of ["Fwd: Updated Documents Available — Example fund","Financial statements are available"]){
    assert.equal(historicalAttentionForSubject(subject).kind,"portal-notice");
    assert.equal(forwardedReviewPolicy({subject}).mode,"review");
    assert.equal(forwardedReviewPolicy({subject},{historical:true}).mode,"review");
  }
  assert.equal(historicalAttentionForSubject("Re: Accountant"),null);
  assert.equal(historicalAttentionForSubject("Action required: password reset"),null);
  assert.ok(!Object.hasOwn(historicalAttentionForSubject("Capital call due Friday"),"dueDate"));
});
test("Saved review list is scoped, read-only, excludes prior proposals and sorts funding actions first",()=>{
  const entries=[entry("newsletter","December newsletter"),entry("capital","Capital call notice"),
    entry("declined","Capital call",{proposalIds:["rejected"]}),entry("existing","Capital call"),
    entry("outside","Capital call",{sender:"other@example.test"}),entry("old","Quarterly report",{receivedDateTime:"2026-10-01T12:00:00Z"}),
    entry("routine","Scheduling a meeting"),entry("processed","Capital call",{status:"processed"})];
  const forbidden=()=>{throw Error("Unexpected mutation or provider access");};
  const stateService={readState:()=>entries,findByMessage:({id})=>entries.find(x=>x.graphMessageId===id),upsertEntry:forbidden};
  const service=createAiEmailIntakeService({stateService,allowedSenders:sender,allowedDomains:"example.test",hasAnySourceProposal:x=>x.graphMessageId==="existing",graphMailService:{isConfigured:forbidden},saveAiUpdateProposal:forbidden});
  assert.throws(()=>service.listHistoricalAttention({user:{role:"viewer"},now}),{statusCode:403});
  const result=service.listHistoricalAttention({user:master,now});
  assert.equal(result.source,"preserved-skipped-metadata");
  assert.deepEqual(result.messages.map(x=>x.graphMessageId),["capital","newsletter"]);
  assert.equal(result.partial,false);
  const visible=createHistoricalSelectionStore().issue(master,result.messages);
  assert.ok(visible.every(x=>!x.graphMessageId&&!x.internetMessageId&&x.attention?.label));
});
test("Review queue explicitly reports a bounded result rather than completeness",()=>{
  const entries=Array.from({length:21},(_,i)=>entry("source"+i,"Quarterly report"));
  const service=createAiEmailIntakeService({stateService:{readState:()=>entries,findByMessage:({id})=>entries.find(x=>x.graphMessageId===id)},allowedSenders:sender,hasAnySourceProposal:()=>false});
  const result=service.listHistoricalAttention({user:master,now});
  assert.equal(result.messages.length,20);assert.equal(result.partial,true);
});
test("Historical inspection revalidates exact saved selection and reads only the selected source",async()=>{
  const preserved=entry("capital","Capital call notice");
  let graphReads=0;
  const forbidden=()=>{throw Error("Unexpected write");};
  const message={...preserved,id:preserved.graphMessageId,body:"Please review this capital call notice.\nFrom: Original sender\nForwarded source content.",bodyContentType:"text",hasAttachments:false,attachments:[],pdfAttachments:[]};
  const graphMailService={isConfigured:()=>true,fetchIntakeMessageById:async(id,{expectedInternetMessageId,selectMessage})=>{
    graphReads++;assert.equal(id,preserved.graphMessageId);assert.equal(expectedInternetMessageId,preserved.internetMessageId);
    assert.equal(selectMessage({...message,sender:"other@example.test"}),false);
    assert.equal(selectMessage({...message,receivedDateTime:"2026-12-13T12:00:00Z"}),false);
    assert.equal(selectMessage(message),true);return message;
  }};
  const service=createAiEmailIntakeService({graphMailService,stateService:{findByMessage:()=>preserved,upsertEntry:forbidden},allowedSenders:sender,hasAnySourceProposal:()=>false,saveUpload:forbidden,saveAiUpdateProposal:forbidden});
  const candidate={...preserved,eligibilityStatus:"previously-skipped"};
  await assert.rejects(service.inspectSkippedSource({user:master,graphMessageId:"capital",expectedCandidate:{...candidate,internetMessageId:"different"}}),{statusCode:409});
  await assert.rejects(service.inspectSkippedSource({user:master,graphMessageId:"capital",expectedCandidate:{...candidate,receivedDateTime:"2026-12-13T12:00:00Z"}}),{statusCode:409});
  assert.equal(graphReads,0);
  const result=await service.inspectSkippedSource({user:master,graphMessageId:"capital",expectedCandidate:candidate});
  assert.equal(graphReads,1);assert.match(result.body.text,/review this capital call/i);
  assert.doesNotMatch(result.body.text,/Forwarded source content/);
  assert.match(result.originalBody.text,/Forwarded source content/);
});

const forwarded = {subject:"Fwd: Example Holdings December newsletter",bodyContentType:"text",body:[
  "Please review.","Begin forwarded message:","From: Reporter <reporter@example.test>","Date: Dec 10, 2026","To: Owner <owner@example.test>","Subject: Example Holdings December newsletter",
  "The company reports an important research milestone and new validation study plans, subject to approval and additional results.",
  "From: Older message","Old unrelated capital request."
].join("\n")};
test("Explicit forward policy retains funding notices as review only and bounds report evidence",()=>{
  const funding={...forwarded,subject:"Fwd: Capital call due 18-Dec-2026"};
  for(const historical of [true,false]) assert.equal(forwardedReviewPolicy(funding,{historical}).mode,"review");
  assert.equal(forwardedReviewPolicy(forwarded).mode,"review");
  const result=forwardedReviewPolicy(forwarded,{historical:true});
  assert.equal(result.mode,"existing-only");
  assert.match(result.evidence,/UNVERIFIED FORWARDED REPORT/);
  assert.match(result.evidence,/validation study plans/);
  assert.doesNotMatch(result.evidence,/Old unrelated|Please review/);
  for(const body of [forwarded.body.replace("Begin forwarded message:","On Monday wrote:"),forwarded.body.replace("Subject: Example Holdings","Subject: Another Holdings"),forwarded.body.replace("Date: Dec 10, 2026","Unknown date")]) {
    assert.equal(forwardedReviewPolicy({...forwarded,body},{historical:true}).mode,"review");
  }
  assert.equal(forwardedReviewPolicy({...forwarded,body:forwarded.body.split("\nFrom: Older message")[0]+"x".repeat(17000)},{historical:true}).mode,"review");
  assert.equal(forwardedReviewPolicy({...forwarded,subject:"Re: Example Holdings December newsletter"},{historical:true}).mode,"normal");
  const html={...forwarded,bodyContentType:"html",body:forwarded.body.split("\n").map(line=>"<p>"+line.replace(/</g,"&lt;").replace(/>/g,"&gt;")+"</p>").join("")};
  assert.equal(forwardedReviewPolicy(html,{historical:true}).mode,"existing-only");
});
test("Selected historical forward cannot create a new-deal proposal; funding never reaches analysis",async()=>{
  for(const [messageSubject,expectedAnalyses] of [[forwarded.subject,0],["Fwd: Capital call due 18-Dec-2026",0]]) {
    const preserved=entry("source",messageSubject);
    const source={...preserved,...forwarded,subject:messageSubject,id:"source",attachments:[],pdfAttachments:[]};
    const forbidden=()=>{throw Error("Unexpected proposal or attachment write");};
    let analyzed=0,upserted=0;
    const service=createAiEmailIntakeService({
      graphMailService:{isConfigured:()=>true,fetchIntakeMessageById:async(id,{selectMessage})=>{assert.equal(selectMessage(source),true);return source;}},
      stateService:{findByMessage:()=>preserved,messageDedupeKey:m=>m.internetMessageId,upsertEntry:record=>{upserted++;assert.equal(record.status,"skipped");assert.deepEqual(record.proposalIds,[]);}},
      allowedSenders:sender,allowedDomains:"example.test",hasAnySourceProposal:()=>false,sourceProposalSnapshot:()=>[],
      readInvestments:()=>[],filterInvestmentsForUser:x=>x,
      saveUpload:forbidden,saveAiUpdateProposal:forbidden,reconcilePendingSourceOpportunities:forbidden,
      analyzePotentialNewDeals:async({source})=>{
        analyzed++;assert.match(source.emailBodyText,/validation study plans/);assert.doesNotMatch(source.emailBodyText,/Old unrelated/);
        return [{source,opportunity:{name:"Example",opportunityId:"example"},result:{route:"new-deal",analysis:{}}}];
      }
    });
    const result=await service.recoverHistoricalSource({user:master,candidate:{...preserved,eligibilityStatus:"previously-skipped"},now});
    assert.equal(result.status,"skipped");assert.equal(result.proposalsCreated,0);assert.equal(analyzed,expectedAnalyses);assert.equal(upserted,1);
  }
});

const issuerReport={...forwarded,body:forwarded.body.replace("The company reports","To the Shareholders of Example Holdings, Inc.:\nThe company reports")};
const company={id:"holding",company:"Legacy Science (formerly Old Corporation)",entity:"Owner",contactEmail:"ceo@example.test",investmentAliases:[],
  reportUpdates:[{date:"2026-05-01",originalNotes:"To Shareholders of Example Holdings, Inc.:\nEarlier original report."}]};
const reportPolicy=forwardedReviewPolicy(issuerReport,{historical:true});
const matchSource={sourceText:reportPolicy.evidence,subject:issuerReport.subject,sender,sourceDate:"2026-12-12T12:00:00Z"};
test("Unique prior source issuer plus exact contact domain is a transient alias, not a saved identity change",()=>{
  assert.equal(reportPolicy.quotedDomain,"example.test");
  assert.equal(reportPolicy.issuer,"Example Holdings, Inc.");
  const original=JSON.stringify(company);
  const matched=resolveForwardedPortfolioMatch({forward:reportPolicy,source:matchSource,investments:[company]});
  assert.equal(matched.investmentId,company.id);assert.equal(matched.corroborated,true);
  assert.deepEqual(matched.investments[0].investmentAliases,["Example Holdings, Inc."]);
  assert.match(matched.reason,/Quoted sender and report claims remain unverified/);
  assert.equal(JSON.stringify(company),original);
  const html={...issuerReport,bodyContentType:"html",body:issuerReport.body.split("\n").map(line=>"<p>"+line.replace(/</g,"&lt;").replace(/>/g,"&gt;")+"</p>").join("")};
  assert.equal(forwardedReviewPolicy(html,{historical:true}).quotedDomain,"example.test");
  for(const options of [
    {investments:[{...company,contactEmail:"ceo@sub.example.test"}]},
    {investments:[{...company,reportUpdates:[{date:"2026-05-01",aiSummary:company.reportUpdates[0].originalNotes}]}]},
    {investments:[{...company,reportUpdates:[{date:"2027-01-01",originalNotes:company.reportUpdates[0].originalNotes}]}]},
    {investments:[company],houseDomains:["example.test"]},
    {investments:[company],restrictedInvestments:[{...company,id:"hidden"}]},
    {investments:[company,{id:"competitor",company:"Example Holdings, Inc."}]},
    {investments:[],restrictedInvestments:[company]},
    {investments:[company],forward:{...reportPolicy,quotedDomain:"other.test"}},
    {investments:[company],forward:{...reportPolicy,issuer:"Another Holdings, Inc."}},
  ]) assert.equal(resolveForwardedPortfolioMatch({forward:reportPolicy,source:matchSource,...options}),null);
});
test("Historical issuer recovery stages only a unique pending existing update; conflicts fail closed",async()=>{
  for(const mode of ["match","wrong-id","stale","not-visible","unapproved"]) {
    let rows=[structuredClone(company)], reads=0, analyzed=0, staged=0, stateWrites=0;
    const preserved=entry("selected",issuerReport.subject);
    const message={...preserved,...issuerReport,subject:issuerReport.subject,id:"selected",attachments:[],pdfAttachments:[]};
    const forbidden=()=>{throw Error("Unexpected new deal, direct proposal or attachment write");};
    const service=createAiEmailIntakeService({
      graphMailService:{isConfigured:()=>true,fetchIntakeMessageById:async(id,{selectMessage})=>{
        reads++;const actual=mode==="unapproved"?{...message,sender:"unapproved@example.test"}:message;
        if(!selectMessage(actual))throw Object.assign(Error("Not eligible"),{statusCode:403});return actual;
      }},
      stateService:{findByMessage:()=>preserved,messageDedupeKey:m=>m.internetMessageId,upsertEntry:()=>{stateWrites++;}},
      allowedSenders:sender,allowedDomains:"example.test",hasAnySourceProposal:()=>false,sourceProposalSnapshot:()=>[],
      readInvestments:()=>rows,filterInvestmentsForUser:x=>mode==="not-visible"?[]:x,
      saveUpload:forbidden,saveAiUpdateProposal:forbidden,analyzePotentialNewDeals:forbidden,
      finalizeAnalysisForResponse:x=>x,enforceProposalSafetyInvariant:(p,investment)=>{assert.equal(investment.id,company.id);return p;},
      analyzeInvestmentUpdate:async({source,investments})=>{
        analyzed++;assert.equal(source.sender,sender);assert.equal(investments[0].investmentAliases[0],"Example Holdings, Inc.");assert.equal(source.originalTextIsExcerpt,true);
        assert.doesNotMatch(source.sourceText,/Old unrelated|Please review/);
        if(mode==="stale")rows=[{...company,contactEmail:"changed@other.test"}];
        const id=mode==="wrong-id"?"wrong":company.id;
        return {source,analysis:{investmentMatch:{investmentId:id,confidence:96,reason:"Exact alias"},deterministicEvidence:{investmentId:id,types:["sourceBody"]},materialDevelopments:[{summary:"Research milestone"}],warnings:[],whatChanged:["Research milestone"]}};
      },
      reconcilePendingSourceOpportunities:({canonicalEntries,expectedSnapshot})=>{
        assert.deepEqual(expectedSnapshot,[]);assert.equal(canonicalEntries.length,1);
        const p=canonicalEntries[0];assert.equal(p.status,"pending");assert.equal(p.proposalType,"investment-update");assert.equal(p.investmentId,company.id);
        assert.match(p.matchReason,/prior original shareholder report/);assert.match(p.extractedData.warnings.join(" "),/require human verification/);
        staged++;return {proposals:[{...p,id:"pending"}],supersededProposals:[]};
      }
    });
    let run=()=>service.recoverHistoricalSource({user:master,candidate:{...preserved,eligibilityStatus:"previously-skipped"},now});
    if(mode==="stale"||mode==="unapproved") {
      await assert.rejects(run());assert.equal(stateWrites,0);
    } else {
      const actual=await run();assert.equal(actual.status,mode==="match"?"processed":"skipped");assert.equal(stateWrites,1);
    }
    assert.equal(reads,1);assert.equal(staged,mode==="match"?1:0);assert.equal(analyzed,["match","wrong-id","stale"].includes(mode)?1:0);
    assert.deepEqual(company.investmentAliases,[]);
  }
});

test("Forwarded pending refresh keeps the exact prior pending identity; funding, hidden conflicts or stale evidence cannot reconcile",async()=>{
  const crypto=require("node:crypto");
  const opportunityId="forwarded-report-"+crypto.createHash("sha256").update(company.id).digest("hex").slice(0,24);
  for(const mode of ["refresh","wrong-id","stale","reviewed","multiple","funding","legacy-skipped","not-visible","changed-snapshot","changed-source"]) {
    let rows=[structuredClone(company)], analyzed=0,staged=0,stateWrites=0;
    const preserved=entry("selected",issuerReport.subject);
    const message={...preserved,...issuerReport,subject:mode==="funding"?"Fwd: Capital call due 18-Dec-2026":issuerReport.subject,id:"selected",attachments:[],pdfAttachments:[]};
    const status=mode==="reviewed"?"approved":"pending";
    const prior={id:"pending-id",status,proposalType:"investment-update",investmentId:company.id,opportunityId,sender:message.sender,sourceDate:message.receivedDateTime,
      extractedData:{source:{graphMessageId:message.id,internetMessageId:mode==="changed-source"?"different":message.internetMessageId}}};
    let snapshot=[{id:prior.id,status,opportunityId,version:JSON.stringify(prior)}];
    if(mode==="multiple") snapshot.push({...snapshot[0],id:"another"});
    if(mode==="legacy-skipped") snapshot=[];
    const forbidden=()=>{throw Error("Unexpected new deal, direct proposal or attachment write");};
    const expected=JSON.stringify(snapshot);
    const service=createAiEmailIntakeService({
      graphMailService:{isConfigured:()=>true,fetchIntakeMessageById:async(id,{selectMessage})=>{assert.equal(selectMessage(message),true);return message;}},
      stateService:{findByMessage:()=>preserved,messageDedupeKey:m=>m.internetMessageId,upsertEntry:()=>{stateWrites++;}},
      allowedSenders:sender,allowedDomains:"example.test",hasAnySourceProposal:()=>false,sourceProposalSnapshot:()=>snapshot,
      readInvestments:()=>rows,filterInvestmentsForUser:x=>mode==="not-visible"?[]:x,
      saveUpload:forbidden,saveAiUpdateProposal:forbidden,analyzePotentialNewDeals:forbidden,
      finalizeAnalysisForResponse:x=>x,enforceProposalSafetyInvariant:(p,investment)=>{assert.equal(investment.id,company.id);return p;},
      analyzeInvestmentUpdate:async({source,investments})=>{
        analyzed++;assert.equal(source.sender,sender);assert.equal(investments[0].investmentAliases[0],"Example Holdings, Inc.");
        if(mode==="stale")rows=[{...company,contactEmail:"changed@other.test"}];
        if(mode==="changed-snapshot")snapshot=[{...snapshot[0],status:"approved"}];
        const id=mode==="wrong-id"?"wrong":company.id;
        return {source,analysis:{investmentMatch:{investmentId:id,confidence:96,reason:"Exact alias"},deterministicEvidence:{investmentId:id,types:["sourceBody"]},materialDevelopments:[{summary:"Research milestone"}],warnings:[],whatChanged:["Research milestone"]}};
      },
      reconcilePendingSourceOpportunities:({canonicalEntries,expectedSnapshot})=>{
        assert.equal(JSON.stringify(expectedSnapshot),expected);assert.equal(canonicalEntries.length,1);
        const p=canonicalEntries[0];assert.equal(p.status,"pending");assert.equal(p.proposalType,"investment-update");assert.equal(p.investmentId,company.id);assert.equal(p.opportunityId,opportunityId);
        staged++;return {proposals:[{...p,id:prior.id}],supersededProposals:[]};
      }
    });
    const run=()=>service.reanalyzeMessage({user:master,graphMessageId:message.id,expectedInternetMessageId:message.internetMessageId,recoverSkipped:mode==="legacy-skipped"});
    if(mode==="refresh") {
      const actual=await run();assert.equal(actual.status,"processed");assert.deepEqual(actual.proposalIds,[prior.id]);assert.equal(stateWrites,1);
    } else {
      await assert.rejects(run());assert.equal(stateWrites,0);
    }
    assert.equal(staged,mode==="refresh"?1:0);assert.equal(analyzed,["refresh","wrong-id","stale","changed-snapshot"].includes(mode)?1:0);
  }
});
