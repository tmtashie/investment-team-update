"use strict";
const test=require("node:test"),assert=require("node:assert/strict");
const {createAiEmailIntakeService}=require("../services/aiEmailIntakeService");
const {parseReportReviewSubjects,reportReviewSubjectAllowed}=require("../services/senderInvestmentScopeService");
const sender="report@example.test",subject="Example Company — Q3 2026 report",user={role:"master-editor",email:"editor@example.test"};
const now=new Date("2026-12-20T12:00:00Z");
const rule=JSON.stringify({[sender]:[subject]});
const scope={exactSenders:new Set([sender]),holdingScopes:new Map([[sender,new Set(["h1"])]]),sharedAdvisors:new Set()};
test("exact review-only subjects require an independently approved exact sender and one scoped holding",()=>{
  const r=parseReportReviewSubjects(rule,scope);
  assert.equal(reportReviewSubjectAllowed(r,sender,subject),true);
  for(const title of ["Re: "+subject,"Fwd: "+subject,subject+" marketing","Holiday newsletter",""])assert.equal(reportReviewSubjectAllowed(r,sender,title),false);
  assert.equal(reportReviewSubjectAllowed(r,"unrestricted@example.test","Anything"),true);
  for(const invalid of ["not-json","[]",JSON.stringify({[sender]:["Fwd: Report"]}),JSON.stringify({[sender]:[subject,subject.toUpperCase()]}),JSON.stringify({"other@example.test":[subject]})])
    assert.throws(()=>parseReportReviewSubjects(invalid,scope));
  for(const badScope of [{...scope,exactSenders:new Set()},{...scope,holdingScopes:new Map([[sender,new Set(["h1","h2"])]]),},{...scope,sharedAdvisors:new Set([sender])}])
    assert.throws(()=>parseReportReviewSubjects(rule,badScope));
});
function fixture({prior=null,maliciousGraph=false,changedSubject=false}={}){
  const message={id:"g1",graphMessageId:"g1",internetMessageId:"i1",sender,subject,receivedDateTime:"2026-12-19T12:00:00Z",body:"Example Company original quarterly update.",hasAttachments:true,
    pdfAttachments:[{id:"p",name:"Q3 report.pdf",contentBytes:"AA=="}],attachments:[{id:"p",name:"Q3 report.pdf",isPdf:true}]};
  const marketing={...message,id:"g2",graphMessageId:"g2",internetMessageId:"i2",subject:"Holiday offers"};
  let fetched=0,bodyFetches=0;
  const blocked=()=>assert.fail("No AI, extraction, reservation or write allowed");
  const service=createAiEmailIntakeService({
    allowedSenders:sender+",ordinary@example.test",senderInvestmentScopes:JSON.stringify({[sender]:["h1"]}),reportReviewSubjects:rule,
    readInvestments:()=>[],filterInvestmentsForUser:x=>x,readReportProposals:()=>[],hasAnySourceProposal:()=>false,sourceProposalSnapshot:()=>[],
    stateService:{findByMessage:()=>prior,readState:()=>prior?[prior]:[],claimMessage:blocked,upsertEntry:blocked},
    graphMailService:{isConfigured:()=>true,
      fetchIntakeMessages:async({selectMessage})=>({messages:maliciousGraph?[message,marketing]:[message,marketing].filter(selectMessage),folder:{displayName:"Inbox"},scannedMessages:2}),
      previewIntakeMessages:async({selectMessage})=>({messages:[message,marketing].filter(selectMessage),folder:{displayName:"Inbox"},scannedMessages:2}),
      previewHistoricalIntakeMessages:async({selectMessage})=>{
        // Production checks identity first on a normalized subjectless routing row, then on header details.
        for(const m of [message,marketing]){assert.equal(selectMessage({...m,subject:""}),true);assert.equal(selectMessage(m),true);}
        return {messages:[message,marketing],folderName:"Inbox",scannedMessages:2,pagesScanned:1,scanLimitReached:false};
      },
      fetchIntakeMessageById:async(_id,{selectMessage})=>{fetched++;if(!selectMessage({...message,subject:undefined})){
        // Real routing metadata does not carry a subject at all.
        const {subject:unused,...routing}=message;if(!selectMessage(routing))throw Object.assign(Error("Rejected source"),{statusCode:409});
      }bodyFetches++;return changedSubject?{...message,subject:marketing.subject}:{...message};}
    },
    analyzePotentialNewDeals:blocked,analyzeInvestmentUpdate:blocked,extractPdfTextFromUpload:blocked,saveUpload:blocked,saveAiUpdateProposal:blocked,reconcilePendingSourceOpportunities:blocked
  });
  const candidate={graphMessageId:message.id,internetMessageId:message.internetMessageId,sender,subject,receivedDateTime:message.receivedDateTime,eligibilityStatus:prior?"previously-skipped":"not-yet-ingested"};
  return {service,candidate,marketing,fetched:()=>fetched,bodyFetches:()=>bodyFetches};
}
test("manual and scheduled intake never fetch review-only messages or claim them, even with a misbehaving connector",async()=>{
  for(const maliciousGraph of [false,true]){
    const f=fixture({maliciousGraph});
    for(const since of ["","2026-12-19T00:00:00Z"]){
      assert.equal(f.service.automaticExactSenderCount(),1);
      const r=await f.service.checkForNewEmails({user,since});
      assert.equal(r.proposalsCreated,0);assert.equal(r.failed,0);
      assert.equal(r.skipped,maliciousGraph?2:0);
    }
  }
});
test("historical preview admits only literal report subjects, not marketing and not generic analysis",async()=>{
  const f=fixture(),r=await f.service.previewHistoricalEmails({user,fromDate:"2026-12-19",throughDate:"2026-12-19",now});
  assert.equal(r.messages.length,1);assert.equal(r.messages[0].subject,subject);assert.equal(r.messages[0].attention.kind,"inspection-hold");
  assert.equal(f.fetched(),0);
  await assert.rejects(f.service.recoverHistoricalSource({user,candidate:f.candidate,now}),/Report-review contact/);
  await assert.rejects(f.service.stageHistoricalReportPreview({user,candidate:f.candidate,previewFingerprint:"a".repeat(64),confirm:true,now}),/Report-review contact/);
  await assert.rejects(f.service.inspectHistoricalSource({user,candidate:{...f.candidate,subject:"Holiday offers"},now}),/Report-review contact/);
  assert.equal(f.fetched(),0);
  const result=await f.service.inspectHistoricalSource({user,candidate:f.candidate,now});
  assert.equal(result.recoveryPreview.status,"blocked");assert.equal(result.historicalAnalysisAllowed,false);
  assert.equal(result.attention.kind,"inspection-hold");assert.equal(result.investmentIdentity.status,"unresolved");
  assert.ok(result.sourceReviewKey);assert.equal(f.bodyFetches(),1);
});
test("fresh original mismatch and legacy inspection/reanalysis cannot bypass the review-only gate",async()=>{
  const f=fixture({changedSubject:true});
  await assert.rejects(f.service.inspectHistoricalSource({user,candidate:f.candidate,now}),/changed during inspection/);
  const prior={graphMessageId:"g1",internetMessageId:"i1",sender,subject,status:"skipped",proposalIds:[],receivedDateTime:"2026-12-19T12:00:00Z"};
  const g=fixture({prior});
  await assert.rejects(g.service.inspectSkippedSource({user,graphMessageId:"g1"}),/Report-review contact/);
  await assert.rejects(g.service.reanalyzeMessage({user,graphMessageId:"g1",recoverSkipped:true}),/Report-review contact/);
  assert.equal(g.fetched(),0);
  await assert.rejects(g.service.reanalyzeMessage({user,graphMessageId:"g1"}),/Rejected source/);
  assert.equal(g.service.automaticExactSenderCount(),1);
  assert.equal(g.bodyFetches(),0);
});
