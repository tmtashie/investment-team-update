"use strict";
const test=require("node:test"),assert=require("node:assert/strict");
const {candidateCue,createInboxOpportunityDiscovery,contactCredibilityAudit,SOURCE_TYPE,authorizedReviewer,sourceAlreadyReviewed}=require("../services/inboxOpportunityDiscoveryService");
const {createMicrosoftGraphMailService}=require("../services/microsoftGraphMailService");
const {buildBvPipelineReview}=require("../public/aiUpdateSafety");
const reviewer={email:"tyler@beamanventures.com",role:"master-editor"};
const msg=(id,subject,body,other={})=>({id,internetMessageId:"<"+id+"@example.com>",conversationId:id,sender:"newperson@example.com",receivedDateTime:"2026-12-22T12:00:00Z",subject,body,bodyContentType:"text",...other});
test("all-sender discovery identifies explicit offers, introductions and forwarded offers; ignores routine, quoted, charity, decision and suspicious sources",()=>{
 assert.ok(candidateCue(msg("1","An introduction","I'd like to introduce you to a private equity investment manager.")));
 assert.ok(candidateCue(msg("2","Raising capital","We're raising a new round.")));
 assert.ok(candidateCue(msg("3","Fwd: Acme investment opportunity","")));
 assert.equal(candidateCue(msg("4","Re: Investment opportunity","Thanks!\nFrom: X\nInvestment opportunity")),null);
 assert.equal(candidateCue(msg("5","Quarterly Investor Report","The fund finished the quarter.")),null);
 assert.equal(candidateCue(msg("6","Shareholder consent: investment opportunity","Investment opportunity")),null);
 assert.equal(candidateCue(msg("7","Charity fundraising opportunity","Investment opportunity")),null);
 assert.equal(candidateCue(msg("8","Investment opportunity","Potential impersonation")),null);
 assert.equal(candidateCue(msg("9","Coffee","See you next week")),null);
 assert.equal(candidateCue(msg("10","BV Intelligence daily briefing","Investment opportunity")),null);
 assert.ok(candidateCue(msg("11","Follow up","Please see attached.",{attachments:[{name:"Acme investor deck.pdf"}]})));
 assert.equal(candidateCue(msg("12","Follow up","Investment opportunity",{attachments:[{name:"Shareholder consent.pdf"}]})),null);
});
test("automated briefings, research newsletters and generic marketing cannot manufacture opportunity leads",()=>{
 const offer="We're raising a new fund. We'd like to introduce you to an investment manager.";
 for(const subject of ["Evening Chief of Staff Brief — Thursday","Morning Action Brief","Evening Tomorrow Brief","Weekly portfolio digest","Family Office Insider: time to diversify","What Should Investors Watch in 2027? Two Key Themes","Market commentary: asset allocation"]) {
  assert.equal(candidateCue(msg("noise",subject,offer)),null,subject);
 }
 assert.equal(candidateCue(msg("generic","A thought","Our investment opportunities and private placement resources can help you learn.")),null);
 assert.equal(candidateCue(msg("generic2","Checking in","Let's meet with an investment advisor.")),null);
 assert.ok(candidateCue(msg("offer","Acme Fund IV offering",offer)));
 assert.ok(candidateCue(msg("intro","A founder introduction","I'd like to introduce you to a venture capital founder.")));
 assert.ok(candidateCue(msg("document","Follow up","Please see attached.",{attachments:[{name:"Acme investor deck.pdf"}]})));
});
test("discovery stages only pending, no values/owner or verified sender; duplicate source across both workflows and same thread held",async()=>{
 const a=msg("a","Acme investment opportunity","We're raising capital"), b=msg("b","Introduction","Please introduce you to an investment fund",{sender:"saved@example.com"}),
 c=msg("c","Beta investment opportunity","We are raising capital"), d=msg("d","Acme investment opportunity","We are raising capital",{conversationId:"a"});
 const store=[{id:"existing",sourceMessageKey:c.internetMessageId,status:"approved"}];
 const scan=createInboxOpportunityDiscovery({fetchPage:async()=>({messages:[a,b,c,d],continuationCursor:"next"}),
  readInvestments:()=>[{id:"existingholding",company:"Existing",contactEmail:"saved@example.com"}],
  readProposals:()=>store.slice(),saveProposal:p=>{const row={...p,id:"p"+store.length};store.push(row);return row;},
  messageDedupeKey:m=>m.internetMessageId});
 const out=await scan({user:reviewer,since:"2026-12-20T00:00:00Z"});
 assert.deepEqual(out,{checked:4,processed:2,skipped:2,failed:0,proposalsCreated:2,continuationCursor:"next"});
 assert.equal(store[1].sourceType,SOURCE_TYPE);assert.equal(store[1].status,"pending");assert.equal(store[1].entityConfirmed,false);
 assert.equal(store[1].noExistingMatchConfirmed,false);assert.equal(store[1].dealData.companyName,undefined);assert.deepEqual(store[1].documents,[]);
 assert.equal(store[2].matchResult.candidates[0].investmentId,"existingholding");
 assert.equal(JSON.stringify(store[1]).includes("We're raising capital"),false);
 assert.equal(buildBvPipelineReview(store).inboxDiscovery.count,2);
 assert.equal((await scan({user:reviewer})).proposalsCreated,0);
 await assert.rejects(()=>scan({user:{email:"other@example.com",role:"master-editor"}}),/authorized/);
});
test("contact audit independently distinguishes missing, unverified, approved route and separate lanes",()=>{
 const base={entity:"Beaman Ventures",reportingReviewLane:"private-report-review",contactEmail:"contact@company.com",status:"approved-contact",contactPolicy:"standard",routingStatus:"configured-route"};
 const result=contactCredibilityAudit({rows:[{...base,company:"A"},{...base,company:"B",contactEmail:""},{...base,company:"C",consumerEmailContact:true},{...base,company:"D",status:"not-approved"},{...base,company:"E",reportingReviewLane:"public"}]});
 assert.deepEqual(result.counts,{missing:1,verify:2,configured:1});assert.equal(result.separateReviewCount,1);assert.match(result.rows[0].reason,/not independently established/);
});
test("Graph discovery only reads the well-known Inbox and rejects a foreign cursor",async()=>{
 const calls=[];const since="2026-12-20T00:00:00.000Z";
 const graph=createMicrosoftGraphMailService({tenantId:"t",clientId:"c",clientSecret:"secret",mailboxUser:"tyler@beamanventures.com",folderName:"AI Investment Updates",
 fetchImpl:async(url,opt)=>{const u=new URL(url);calls.push({path:u.pathname,method:opt.method,query:u.searchParams});
  if(u.hostname==="login.microsoftonline.com")return new Response(JSON.stringify({access_token:"token",expires_in:3600}),{status:200});
  if(u.pathname.endsWith("/mailFolders"))return new Response(JSON.stringify({value:[{id:"trusted",displayName:"AI Investment Updates"}]}),{status:200});
  if(u.pathname.endsWith("/mailFolders/inbox"))return new Response(JSON.stringify({id:"inboxId",displayName:"Inbox"}),{status:200});
  assert.ok(u.pathname.endsWith("/mailFolders/inboxId/messages"));assert.match(u.searchParams.get("$select"),/body/);assert.equal(u.searchParams.get("$filter"),"receivedDateTime ge "+since);
  return new Response(JSON.stringify({value:[{id:"a",internetMessageId:"<a>",parentFolderId:"inboxId",receivedDateTime:"2026-12-22T12:00:00Z",subject:"Investment opportunity",from:{emailAddress:{address:"unknown@example.com"}},body:{contentType:"text",content:"Offer"}}]}),{status:200});
 }});
 const result=await graph.fetchOpportunityInboxPage({since});
 assert.equal(result.messages[0].sender,"unknown@example.com");
 assert.equal(calls.filter(c=>c.method==="POST").length,1);
 assert.ok(calls.every(c=>!c.path.includes("attachments")));
 await assert.rejects(()=>graph.fetchOpportunityInboxPage({since,continuationCursor:"https://example.org/v1.0/users/tyler@beamanventures.com/mailFolders/inboxId/messages?$skip=1"}),/untrusted/);
});

test("credit deal discovery recognizes specific offers, not lending requests or servicing",()=>{
 assert.ok(candidateCue(msg("credit","Two Credit Opportunities to Share","We wanted to share two offerings that we are bringing to market.")));
 assert.ok(candidateCue(msg("bridge","Fwd: Healthcare Bridge Loan","Please see the investment deck for this offering.")));
 for(const subject of ["Bridge loan application","Bridge loan payment due","Mortgage bridge loan","Request for a bridge loan"]) {
  assert.equal(candidateCue(msg("routine",subject,"Please see the investment deck for this offering.")),null,subject);
 }
 assert.equal(candidateCue(msg("research","Credit market outlook","We wanted to share two credit opportunities.")),null);
 assert.equal(candidateCue(msg("reply","Re: Healthcare bridge loan","Thanks for the update.")),null);
 assert.equal(candidateCue(msg("ordinary","Bridge loan","Can you help us arrange financing?")),null);
});
test("executive brief subjects cannot be re-ingested even with genuine-offer phrases",()=>{
 for(const subject of ["Morning Executive Brief - Monday","Evening Executive Brief – Tuesday"]) {
  assert.equal(candidateCue(msg("brief",subject,"We are raising a new fund. Opportunity to invest in Acme.")),null,subject);
 }
});
test("specific financing and draft subscription invitations are review-only cues even without generic opportunity phrases",()=>{
 const syndicated="We're putting a syndicated bridge loan in place. It is a senior secured note with monthly interest, principal repayment and collateral. Is this something you'd consider?";
 const draft="You are receiving this because you have soft circled participation in the project. I am attaching the draft subscription docs for review. We are closing the week of January 11 and would love to have final documents signed and capital received by then.";
 const allocation="Our bridge round is wrapping up and allocation remains. It closes next week. Is that an amount y’all like to take?";
 assert.match(candidateCue(msg("debt","First Look: Project Bridge Loan",syndicated)),/Specific credit offering/);
 assert.match(candidateCue(msg("docs","Project Land Sub Docs",draft)),/Draft subscription package/);
 assert.match(candidateCue(msg("allocation","Company Update",allocation)),/Specific financing allocation/);
 assert.equal(candidateCue(msg("quote","Re: Project Bridge Loan","Thanks.\nBegin forwarded message:\n"+syndicated)),null);
 assert.equal(candidateCue(msg("request","Request for a bridge loan",syndicated)),null);
 assert.equal(candidateCue(msg("servicing","Project bridge loan payment due",syndicated)),null);
 assert.equal(candidateCue(msg("routine","Capital call subscription docs",draft)),null);
 assert.equal(candidateCue(msg("signed","Project subscription docs","Please review your signed subscription docs; closing soon.")),null);
 assert.equal(candidateCue(msg("quoted","Fwd: Project Sub Docs",draft)),null);
 assert.equal(candidateCue(msg("report","Quarterly investor report",allocation)),null);
 assert.equal(candidateCue(msg("research","Family Office Insider",allocation)),null);
 assert.equal(candidateCue(msg("noask","Company Update","Our bridge round has remaining allocation, closes next week.")),null);
 assert.equal(candidateCue(msg("generic","Opportunity to connect with an investment manager","The manager is available for a meeting to build relationships.")),null);
});
test("missing provider message IDs are never duplicate evidence",()=>{
 const unrelated=[{id:"old",sourceMessageKey:"other"}];
 assert.equal(sourceAlreadyReviewed({sender:"someone@example.com"},"fresh",unrelated),false);
 assert.equal(sourceAlreadyReviewed({id:"graph-current"},"fresh",unrelated),false);
 assert.equal(sourceAlreadyReviewed({internetMessageId:"<present>"},"fresh",unrelated),false);
 assert.equal(sourceAlreadyReviewed({id:"graph-current"},"fresh",[{extractedData:{source:{graphMessageId:"graph-current"}}}]),true);
 assert.equal(sourceAlreadyReviewed({internetMessageId:"<present>"},"fresh",[{extractedData:{source:{internetMessageId:"<present>"}}}]),true);
});

test("resume introductions and possible-forgery warnings cannot produce opportunity cues",()=>{
 const introduction="I'd like to introduce you to a private equity investment manager.";
 for(const subject of ["Jordan Miller Resume","Fwd: Jordan Miller Résumé","Attached resume for review","Career candidate introduction"]) {
  assert.equal(candidateCue(msg("recruit",subject,introduction)),null,subject);
 }
 assert.equal(candidateCue(msg("warning","[WARNING Possible Forgery] Fwd: Investment opportunity",introduction)),null);
 assert.equal(candidateCue(msg("preview","Investment opportunity",introduction,{bodyPreview:"Warning: possible spoofing"})),null);
 assert.ok(candidateCue(msg("round","Series B round will resume","We're raising a new round.")));
 assert.ok(candidateCue(msg("legitimate","Introduction to a fund manager",introduction)));
 assert.ok(candidateCue(msg("business","Investment opportunity: forgery prevention technology","We're raising a new round.")));
});
