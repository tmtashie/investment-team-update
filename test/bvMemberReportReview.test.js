"use strict";
const test=require("node:test"),assert=require("node:assert/strict");
const {memberReportIdentity,historicalAttentionForSubject,createAiEmailIntakeService}=require("../services/aiEmailIntakeService");
const safety=require("../public/aiUpdateSafety");
const sender="reports@example.test",subject="EST Q3 Member Update",now=new Date("2026-12-20T12:00:00Z"),user={email:"editor@example.test",role:"master-editor"};
const row={id:"h1",company:"Example Sound Technology",entity:"Lee Beaman",status:"Active",contactEmail:sender,reportUpdates:[]};
const pdf={id:"p1",name:"10.22.26 Q3 EST Member Update.pdf",isPdf:true,contentBytes:"YQ=="};
const msg={id:"g1",graphMessageId:"g1",internetMessageId:"i1",sender,subject,receivedDateTime:"2026-10-22T12:00:00Z",body:"Dear EST Members. Attached is a member update.",hasAttachments:true,pdfAttachments:[pdf],attachments:[pdf]};
const text="Page 1:\nEST member update\nExample Sound Technology has issued a quarterly member update for manual review. This is generic illustrative content.";
const doc={id:"p1",name:pdf.name,text},args={message:msg,prepared:{source:{attachments:[doc]}},investments:[row],visibleIds:new Set(["h1"]),allowsOwner:id=>id==="h1"};
test("only the exact abbreviated member report title has a new inspection-only cue",()=>{
 for(const title of [subject,"Fwd: "+subject,"Re: "+subject,"EST Q3 2026 Member Report"])assert.equal(historicalAttentionForSubject(title).kind,"inspection-hold");
 for(const title of ["EST Q3 Loan Opportunity","EST Member Update","EST Q3 Member Update solicitation","EST Q3 Member Updates"])assert.equal(historicalAttentionForSubject(title),null);
 assert.equal(historicalAttentionForSubject("EST Q3 Member Update Capital Call").kind,"funding-action");
});
test("only exact direct contact, unique holding and corroborating single original PDF produce an identity cue",()=>{
 const r=memberReportIdentity(args);assert.equal(r.status,"candidate");assert.equal(r.company,row.company);assert.equal(r.entity,"Lee Beaman");assert.equal(r.period,undefined);
 assert.doesNotMatch(JSON.stringify(r),/reports@example.test|"h1"|generic illustrative content/);
 for(const bad of [
  {message:{...msg,subject:"Fwd: "+subject}},{message:{...msg,sender:"other@example.test"}},
  {investments:[row,{...row,id:"h2",entity:"Beaman Ventures"}]},
  {investments:[{...row,contactEmail:"other@example.test"}]},
  {investments:[{...row,status:"Exited"}]},{investments:[{...row,isWatchlistOnly:true}]},
  {visibleIds:new Set()},{allowsOwner:()=>false},
  {prepared:{source:{attachments:[{...doc,name:"Q2 EST Member Update.pdf"}]}}},
  {prepared:{source:{attachments:[{...doc,text:"Unrelated text ".repeat(30)}]}}},
  {prepared:{source:{attachments:[doc,{...doc,id:"p2"}]}}},
  {message:{...msg,pdfAttachments:[pdf,{...pdf,id:"p2"}]}},
  {message:{...msg,unresolvedAttachments:[{name:"missing.docx"}]}}
 ])assert.equal(memberReportIdentity({...args,...bad}).status,"unresolved");
});
function fixture({prior=null,holding=row}={}){
 const forbidden=()=>assert.fail("No analysis, reconciliation, upload, state claim or write allowed");
 const service=createAiEmailIntakeService({
  allowedSenders:sender,allowedDomains:"example.test",readInvestments:()=>[holding],readReportProposals:()=>[],filterInvestmentsForUser:r=>r,
  hasAnySourceProposal:()=>false,sourceProposalSnapshot:()=>[],reconcilePendingSourceOpportunities:forbidden,
  stateService:{findByMessage:()=>prior,readState:()=>prior?[prior]:[],messageDedupeKey:m=>m.internetMessageId,claimMessage:forbidden,upsertEntry:forbidden},
  graphMailService:{isConfigured:()=>true,fetchIntakeMessageById:async(id,{selectMessage})=>{assert.equal(id,msg.id);assert.ok(selectMessage(msg));return msg;}},
  extractPdfTextFromUpload:async()=>({combinedText:text}),analyzePotentialNewDeals:forbidden,analyzeInvestmentUpdate:forbidden,saveAiUpdateProposal:forbidden,saveUpload:forbidden
 });
 return {service,candidate:{...msg,eligibilityStatus:prior?"previously-skipped":"not-yet-ingested"}};
}
test("historical inspection displays held candidate with no staging fingerprint; generic analysis and staging fail closed",async()=>{
 const f=fixture(),r=await f.service.inspectHistoricalSource({user,candidate:f.candidate,now});
 assert.equal(r.investmentIdentity.status,"candidate");assert.equal(r.recoveryPreview.status,"blocked");assert.equal(r.recoveryPreview.previewFingerprint,undefined);assert.equal(r.historicalAnalysisAllowed,false);
 const held=safety.inspectedReport(r);assert.equal(held.company,row.company);assert.equal(held.entity,row.entity);assert.equal(held.period,"");assert.ok(held.hold);
 await assert.rejects(f.service.recoverHistoricalSource({user,candidate:f.candidate,now}),{statusCode:409});
 await assert.rejects(f.service.stageHistoricalReportPreview({user,candidate:f.candidate,now,previewFingerprint:"a".repeat(64),confirm:true}),{statusCode:409});
});
test("preserved-source reanalysis cannot reconcile held member report",async()=>{
 const prior={graphMessageId:msg.id,internetMessageId:msg.internetMessageId,sender,subject,receivedDateTime:msg.receivedDateTime,status:"skipped",proposalIds:[],processedAt:"2026-10-23T00:00:00Z"};
 const f=fixture({prior});await assert.rejects(f.service.reanalyzeMessage({user,graphMessageId:msg.id,recoverSkipped:true}),/Abbreviated quarterly member report/);
});
test("manual and scheduled auto intake retain the original as skipped without calling AI or extracting the PDF",async()=>{
 for(const legacy of [true,false])for(const scheduled of [true,false]){
  let saved=null;
  const forbidden=()=>assert.fail("No AI, PDF extraction, upload or proposal action");
  const service=createAiEmailIntakeService({
   allowedSenders:sender,readInvestments:()=>[row],readReportProposals:()=>[],filterInvestmentsForUser:rows=>rows,hasAnySourceProposal:()=>false,sourceProposalSnapshot:()=>[],
   stateService:{findByMessage:()=>saved,messageDedupeKey:m=>m.internetMessageId,upsertEntry:e=>{saved=e;}},
   graphMailService:{isConfigured:()=>true,fetchIntakeMessages:async({selectMessage})=>({messages:selectMessage(msg)?[msg]:[],folder:{displayName:"Inbox"},scannedMessages:1})},
   ...(legacy?{}:{analyzePotentialNewDeals:forbidden}),analyzeInvestmentUpdate:forbidden,extractPdfTextFromUpload:forbidden,saveUpload:forbidden,saveAiUpdateProposal:forbidden,reconcilePendingSourceOpportunities:forbidden
  });
  const r=await service.checkForNewEmails({user,...(scheduled?{since:"2026-10-22T00:00:00Z"}:{})});
  assert.equal(r.skipped,1);assert.equal(r.proposalsCreated,0);assert.match(saved.dispositionReason,/Abbreviated quarterly member report/);
 }
});
