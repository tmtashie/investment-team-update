"use strict";
const test=require('node:test'),assert=require('node:assert/strict');
const safety=require('../public/aiUpdateSafety');
const {createAiEmailIntakeService,historicalAttentionForSubject}=require('../services/aiEmailIntakeService');
const {createNewDealAnalysisService}=require('../services/newDealAnalysisService');
const {createNewDealProposalApplyService}=require('../services/newDealProposalApplyService');
const {formatPreservedSourceBrief}=require('../services/bvBriefSnapshotService');
const user={role:'master-editor',email:'editor@example.test'};
const sender='investor@example.test',now=new Date('2026-12-22T17:00:00Z');
const body='Example Ridge Fund IV is offering a new investment opportunity to prospective limited partners. We invite you to review the offering and discuss a possible commitment.';
const msg={id:'g1',graphMessageId:'g1',internetMessageId:'i1',sender,subject:'Example Ridge Fund IV investment opportunity',receivedDateTime:'2026-12-22T12:00:00Z',body,bodyContentType:'text'};
const claim=(value,evidence=value)=>({value,sourceEvidence:evidence,sourceLocation:'Email body'});
const raw=(name,evidence)=>({isPotentialNewDeal:true,companyName:claim(name,evidence),dealSummary:claim('Potential new fund offering',evidence)});
const forbidden=()=>assert.fail('Unintended model, upload, investment or reconciliation action');
function fixture({message=msg,scope=false,legacy=false,prior=null,priorProposals=[],offer=true,allowedSender=sender}={}){
 let saved=prior;const proposals=priorProposals.slice(),investments=scope?[{id:'h1',company:'Example Ridge Fund III',entity:'Lee Beaman',status:'Active'}]:[];
 let modelCalls=0;
 const analysis=createNewDealAnalysisService({callModel:async prompt=>{
  modelCalls++;
  if(prompt.includes('You are partitioning'))return {opportunities:offer?[{name:'Example Ridge Fund IV',emailEvidence:[body],attachmentIds:[]}]:[]};
  return offer?raw('Example Ridge Fund IV',body):{isPotentialNewDeal:false};
 }});
 const service=createAiEmailIntakeService({
  graphMailService:{isConfigured:()=>true,fetchIntakeMessages:async({selectMessage})=>({messages:selectMessage(message)?[message]:[],scannedMessages:1,folder:{displayName:'Inbox'}}),fetchIntakeMessageById:async(id,{selectMessage})=>{assert.equal(id,message.id);assert.ok(selectMessage(message));return message;}},
  stateService:{findByMessage:()=>saved,readState:()=>saved?[saved]:[],upsertEntry:entry=>{saved=entry;},messageDedupeKey:m=>m.internetMessageId},
  allowedSenders:allowedSender,...(scope?{senderInvestmentScopes:JSON.stringify({[sender]:['h1']})}:{}),
  readInvestments:()=>investments,filterInvestmentsForUser:rows=>rows,readReportProposals:()=>proposals,hasAnySourceProposal:()=>proposals.length>0,sourceProposalSnapshot:()=>proposals,
  ...(legacy?{}:analysis),analyzeInvestmentUpdate:forbidden,extractPdfTextFromUpload:forbidden,saveUpload:forbidden,reconcilePendingSourceOpportunities:forbidden,
  saveAiUpdateProposal:p=>{const row={...p,id:'p'+(proposals.length+1),createdAt:'2026-12-22T12:30:00Z'};proposals.push(row);return row;}
 });
 return {service,proposals,investments,entry:()=>saved,modelCalls:()=>modelCalls,candidate:{...message,eligibilityStatus:prior?'previously-skipped':'not-yet-ingested'}};
}
test('real intake and real deal analyzer stage a genuine approved-sender opportunity once, without creating a pipeline investment',async()=>{
 const f=fixture(); const result=await f.service.checkForNewEmails({user,since:'2026-12-22T00:00:00Z'});
 assert.equal(result.proposalsCreated,1);assert.equal(f.proposals.length,1);assert.equal(f.investments.length,0);assert.equal(f.modelCalls(),2);
 const p=f.proposals[0];assert.equal(p.proposalType,'new-deal');assert.equal(p.status,'pending');assert.equal(p.entityConfirmed,false);assert.equal(p.amountConfirmed,false);assert.equal(p.matchResult.status,'no-match');assert.equal(p.dealData.companyName.value,'Example Ridge Fund IV');
 assert.equal(safety.buildBvPipelineReview(f.proposals,now).opportunities.count,1);
 await f.service.checkForNewEmails({user});assert.equal(f.proposals.length,1);assert.equal(f.modelCalls(),2);
});
test('unapproved senders and routine introductions never become candidates; holding-scoped solicitation is preserved without scope expansion',async()=>{
 const unapproved=fixture({allowedSender:'other@example.test'});await unapproved.service.checkForNewEmails({user});assert.equal(unapproved.modelCalls(),0);assert.equal(unapproved.proposals.length,0);
 const routine=fixture({message:{...msg,subject:'Re: Introduction',body:'Thanks for the introduction. Great to connect and find a time to meet.'},offer:false});await routine.service.checkForNewEmails({user});assert.equal(routine.modelCalls(),0);assert.equal(routine.proposals.length,0);
 const scoped=fixture({scope:true});const r=await scoped.service.checkForNewEmails({user});assert.equal(r.skipped,1);assert.equal(scoped.modelCalls(),0);assert.equal(scoped.proposals.length,0);assert.match(scoped.entry().dispositionReason,/holding-scoped sender/);
 const held=await scoped.service.inspectHistoricalSource({user,candidate:{...scoped.candidate,eligibilityStatus:'previously-skipped'},now});assert.equal(held.historicalAnalysisAllowed,false);assert.equal(held.recoveryPreview.status,'blocked');
});
test('an explicit distinct offering associated with an existing issuer stays ambiguous rather than silently routed into that existing holding',async()=>{
 const source={subject:'Example Ridge Fund III investment opportunity',sender,sourceText:'Example Ridge Fund III investors are invited to invest in Example Ridge Fund IV.',emailBodyText:'Example Ridge Fund III investors are invited to invest in Example Ridge Fund IV.'};
 const investments=[{id:'h1',company:'Example Ridge Fund III',entity:'Beaman Ventures'}];
 const model=createNewDealAnalysisService({callModel:async()=>raw('Example Ridge Fund IV',source.sourceText)});
 const r=await model.analyzePotentialNewDeal({source,investments});assert.equal(r.route,'ambiguous');assert.equal(r.analysis.matchResult.status,'ambiguous');assert.equal(r.analysis.dealData.companyName.value,'Example Ridge Fund IV');
 const same=createNewDealAnalysisService({callModel:async()=>raw('Example Ridge Fund III',source.sourceText)});
 assert.equal((await same.analyzePotentialNewDeal({source,investments})).route,'existing-investment');
 const invented=createNewDealAnalysisService({callModel:async()=>raw('Unmentioned New Fund',source.sourceText)});
 assert.equal((await invented.analyzePotentialNewDeal({source,investments})).route,'existing-investment');
});
test('decision cue precedence and attachment holds prevent all automatic, manual, legacy and scoped model/proposal activity',async()=>{
 for(const title of ['Example Class B Shareholder Consent - Important','Written Consent of Stockholders','Notice of Liquidation','Chapter 7 Liquidation','Member Written Consent.pdf','Proxy Voting Instructions'])assert.equal(historicalAttentionForSubject(title).kind,'inspection-hold');
 for(const title of ['Quarterly report: liquidation preference','New investment opportunity','Investor update: voting rights'])assert.equal(safety.bvDecisionDocumentTitle(title),false);
 assert.equal(historicalAttentionForSubject('Capital Call - Shareholder Consent').kind,'funding-action');
 assert.equal(historicalAttentionForSubject(msg.subject).kind,'potential-opportunity');
 for(const legacy of [true,false])for(const scope of [true,false])for(const attachment of [true,false]){
  const message=attachment?{...msg,hasAttachments:true,attachments:[{name:'Shareholder_Consent.pdf'}]}:{...msg,subject:'Example Class B Shareholder Consent - Important'};
  const f=fixture({message,scope,legacy});const result=await f.service.checkForNewEmails({user,since:'2026-12-22T00:00:00Z'});
  assert.equal(result.skipped,1);assert.equal(result.proposalsCreated,0);assert.equal(f.modelCalls(),0);assert.match(f.entry().dispositionReason,/decision document/);
  const candidate={...f.candidate,eligibilityStatus:'previously-skipped'};
  const held=await f.service.inspectHistoricalSource({user,candidate,now});assert.equal(held.historicalAnalysisAllowed,false);assert.equal(held.recoveryPreview.status,'blocked');
  await assert.rejects(f.service.recoverHistoricalSource({user,candidate,now}),{statusCode:409});
  await assert.rejects(f.service.reanalyzeMessage({user,graphMessageId:message.id,recoverSkipped:true}),{statusCode:409});
 }
});
test('opportunity view and brief distinguish new leads, uncertain owner/match and existing decision-document proposals without mutating records',()=>{
 const p={id:'p',status:'pending',proposalType:'new-deal',subject:msg.subject,dealData:{companyName:{value:'Example Ridge Fund IV',evidenceStatus:'verified',sourceEvidence:body}},proposedEntity:'Beaman Ventures',matchResult:{status:'no-match'},createdAt:'2026-12-22T12:00:00Z'};
 const rows=[p,{...p,id:'a',matchResult:{status:'ambiguous'}},{...p,id:'u',dealData:{companyName:{value:'Unconfirmed name',evidenceStatus:'probable'}}},{...p,id:'d',subject:'Shareholder Consent',proposalType:'investment-update',investment:{company:'Example Existing',entity:'Lee Beaman'}},{...p,id:'old',status:'approved'},{...p,id:'x',proposalType:'investment-update'}];
 const before=JSON.stringify(rows);const review=safety.buildBvPipelineReview(rows,now);
 assert.equal(review.opportunities.count,1);assert.equal(review.identityReview.count,2);assert.equal(review.decisionReview.count,1);assert.equal(review.opportunities.items[0].entity,'Entity unconfirmed');assert.equal(review.decisionReview.items[0].entity,'Lee Beaman');assert.equal(review.opportunities.newlyStaged,1);
 const brief=safety.buildBvConsolidatedBrief({proposals:rows},now),text=safety.formatBvConsolidatedBriefText(brief);assert.match(text,/NEW INVESTMENT OPPORTUNITIES/);assert.match(text,/Potential new opportunities: 1/);assert.match(text,/Separate decision-document review: 1/);assert.match(text,/not saved pipeline records/);assert.equal(JSON.stringify(rows),before);assert.equal(safety.buildBvPipelineReview(null,now),null);
 const preserved=formatPreservedSourceBrief({messages:[{subject:msg.subject,attention:historicalAttentionForSubject(msg.subject),receivedDateTime:msg.receivedDateTime},{subject:'Shareholder Consent',attention:historicalAttentionForSubject('Shareholder Consent'),receivedDateTime:msg.receivedDateTime}]});assert.match(preserved,/Possible investment opportunity/);assert.match(preserved,/Possible decision document/);
});
test('explicit approval is required before a New Lead is created; repeat approval is idempotent and a decision document cannot create any pipeline deal',async()=>{
 const f=fixture();await f.service.checkForNewEmails({user});const p=f.proposals[0];const rows=f.investments;
 const service=createNewDealProposalApplyService({readInvestments:()=>rows,saveInvestment:r=>{const saved={id:'h'+(rows.length+1),...r};rows.push(saved);return saved;},readAiUpdateProposals:()=>f.proposals,updateAiUpdateProposal:(id,patch)=>Object.assign(f.proposals.find(r=>r.id===id),patch),readCompanyDocuments:()=>[],saveCompanyDocument:forbidden,normalizeCompanyKey:s=>s.toLowerCase()});
 await assert.rejects(service.approveNewDealProposal(p.id,user.email),/Confirm an investment entity/);assert.equal(rows.length,0);
 p.entityConfirmed=true;const result=await service.approveNewDealProposal(p.id,user.email);assert.equal(result.investment.status,'New Lead');assert.equal(result.investment.amount,'');assert.equal(result.investment.entity,'Beaman Ventures');assert.deepEqual(result.investment.capitalActivity,[]);assert.equal(rows.length,1);
 assert.equal((await service.approveNewDealProposal(p.id,user.email)).idempotent,true);assert.equal(rows.length,1);
 f.proposals.push({...p,id:'decision',status:'pending',createdInvestmentId:'',subject:'Shareholder Consent'});await assert.rejects(service.approveNewDealProposal('decision',user.email),/Decision-document source/);assert.equal(rows.length,1);
});

test('legacy source-title cautions are separately reviewable, never dismissed or counted as fresh opportunity discoveries',()=>{
 const source={status:"pending",proposalType:"new-deal",sourceType:"Inbox opportunity discovery",sender:"sender@example.test",sourceDate:"2026-12-22T12:00:00Z",createdAt:"2026-12-22T12:10:00Z",entityConfirmed:false,proposedEntity:"Beaman Ventures"};
 const titles=[
  "Morning Executive Brief — Wednesday",
  "Evening Executive Brief — Wednesday",
  "Evening Chief of Staff Brief — Thursday",
  "Evening Chief of Staff Brief — Wednesday",
  "Family Office Insider — time to diversify",
  "What Should Investors Watch Next Year? Two Key Themes"
 ];
 const old=titles.map((subject,i)=>({...source,id:"c"+i,subject,opportunityName:subject}));
 const real={...source,id:"real",subject:"Example Ridge Fund IV investment opportunity",opportunityName:"Example Ridge Fund IV"};
 const ambiguousResearchOffering={...source,id:"explicit",subject:"Market outlook and Example Ridge investment offering",opportunityName:"Example Ridge"};
 const decision={...source,id:"decision",subject:"Shareholder Consent",opportunityName:"Decision"};
 const reviewed={...old[0],id:"reviewed",status:"rejected"};
 const unrelated={...old[0],id:"existing",sourceType:"other",proposalType:"investment-update"};
 const rows=[...old,real,ambiguousResearchOffering,decision,reviewed,unrelated,old[0]];
 const before=JSON.stringify(rows),review=safety.buildBvPipelineReview(rows,now);
 assert.equal(review.sourceTypeReview.count,6);
 assert.equal(review.inboxDiscovery.count,2);
 assert.equal(review.opportunities.count,0);
 assert.equal(review.decisionReview.count,1);
 assert.equal(review.identityReview.count,0);
 assert.ok(review.sourceTypeReview.items.every(row=>row.caution&&row.entity==="Entity unconfirmed"));
 assert.deepEqual(new Set(review.sourceTypeReview.items.map(row=>row.id)),new Set(old.map(row=>row.id)));
 assert.ok(!review.inboxDiscovery.items.some(row=>row.caution));
 assert.equal(safety.bvInboxDiscoveryProposalCaution(reviewed),null);
 assert.equal(safety.bvInboxDiscoveryProposalCaution(decision),null);
 assert.equal(safety.bvInboxDiscoveryProposalCaution(unrelated),null);
 const text=safety.formatBvConsolidatedBriefText(safety.buildBvConsolidatedBrief({proposals:rows},now));
 assert.match(text,/Source-type caution — verify original \(not dismissed\): 6/);
 assert.match(text,/Business Inbox discoveries — verify source: 2/);
 assert.match(text,/Market commentary or research title without an explicit offering title/);
 assert.equal(JSON.stringify(rows),before);
});
test('source-title caution is shared with live detector without overruling attachment evidence or the verb resume',()=>{
 const {candidateCue}=require('../services/inboxOpportunityDiscoveryService');
 const offer={sender:"example@example.test",body:"We're raising a new round.",bodyContentType:"text"};
 for(const subject of ["Morning Executive Brief","Family Office Insider","Jordan Example Resume"]){
  assert.ok(safety.bvInboxDiscoveryTitleCaution(subject,offer.sender));
  assert.equal(candidateCue({...offer,subject}),null);
 }
 const research="Family Office Insider";
 assert.ok(safety.bvInboxDiscoveryTitleCaution(research,offer.sender));
 assert.ok(candidateCue({...offer,subject:research,attachments:[{name:"Example investor deck.pdf"}]}));
 const explicit="Market outlook: Example Fund investment offering";
 assert.equal(safety.bvInboxDiscoveryTitleCaution(explicit,offer.sender),null);
 assert.ok(candidateCue({...offer,subject:explicit}));
 const resumed="Series B round will resume";
 assert.equal(safety.bvInboxDiscoveryTitleCaution(resumed,offer.sender),null);
 assert.ok(candidateCue({...offer,subject:resumed}));
 assert.equal(safety.bvInboxDiscoveryTitleCaution("Delivery status","postmaster@example.test").kind,"briefing");
 assert.equal(candidateCue({...offer,subject:"Investment opportunity",sender:"postmaster@example.test"}),null);
});

test('recent briefing activity never treats a pending opportunity default as the confirmed owner and preserves source cautions',()=>{
 const base={status:'pending',proposalType:'new-deal',sourceType:'Inbox opportunity discovery',proposedEntity:'Beaman Ventures',entityConfirmed:false,sourceDate:'2026-12-22T12:00:00Z',createdAt:'2026-12-22T12:10:00Z'};
 const rows=[
  {...base,id:'c',opportunityName:'Executive brief example',subject:'Morning Executive Brief'},
  {...base,id:'g',opportunityName:'Example offering',subject:'Example Fund investment opportunity'},
  {...base,id:'v',opportunityName:'Confirmed choice',subject:'Distinct offering',proposedEntity:'Lee Beaman',entityConfirmed:true},
  {...base,id:'u',sourceType:'other',opportunityName:'Unconfirmed scoped lead',subject:'An offering',matchResult:{status:'ambiguous'}},
  {...base,id:'m',sourceType:'other',opportunityName:'Matched lead',subject:'A related lead',investment:{company:'Matched lead',entity:'Lee Beaman'}},
  {...base,id:'e',proposalType:'investment-update',sourceType:'other',subject:'Existing update',investment:{company:'Existing investment',entity:'Lee Beaman'}}
 ];
 const before=JSON.stringify(rows),brief=safety.buildBvConsolidatedBrief({proposals:rows},now);
 const activity=Object.fromEntries(brief.proposalSummary.reportingWindow.newPending.items.map(row=>[row.company,row]));
 assert.equal(activity['Executive brief example'].entity,'Entity unconfirmed');
 assert.equal(activity['Executive brief example'].type,'Source-type caution — verify original');
 assert.match(activity['Executive brief example'].summary,/Briefing, digest or mail-system title/);
 assert.equal(activity['Example offering'].entity,'Entity unconfirmed');
 assert.equal(activity['Example offering'].type,'Business Inbox discovery — verify source');
 assert.equal(activity['Confirmed choice'].entity,'Lee Beaman');
 assert.equal(activity['Unconfirmed scoped lead'].entity,'Entity unconfirmed');
 assert.equal(activity['Matched lead'].entity,'Lee Beaman');
 assert.equal(activity['Existing investment'].entity,'Lee Beaman');
 assert.equal(activity['Existing investment'].type,'Existing investment update');
 assert.equal(brief.pipelineReview.sourceTypeReview.items[0].entity,activity['Executive brief example'].entity);
 const text=safety.formatBvConsolidatedBriefText(brief);
 assert.match(text,/Executive brief example \/ Entity unconfirmed \| Source-type caution/);
 assert.doesNotMatch(text,/Executive brief example \/ Beaman Ventures/);
 assert.equal(JSON.stringify(rows),before);
});
