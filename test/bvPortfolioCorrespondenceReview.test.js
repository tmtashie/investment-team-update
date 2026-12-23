"use strict";
const test=require("node:test");
const assert=require("node:assert/strict");
const fs=require("node:fs"), path=require("node:path");
const {buildWatchIndex,savedAddresses,classifyCorrespondence,createPortfolioCorrespondencePreview:makePreview}=require("../services/portfolioCorrespondenceReviewService");
const {createMicrosoftGraphMailService}=require("../services/microsoftGraphMailService");
const user={email:"tyler@beamanventures.com",role:"master-editor"};
const now=new Date("2026-12-22T18:00:00Z"), fromDate="2026-12-21", throughDate="2026-12-21";
const stamp="2026-12-21T18:00:00Z";
const holding=(company,entity="Beaman Ventures",contactEmail="",extra={})=>({id:company+entity,company,entity,contactEmail,assetType:"Private Investment",status:"Active",createdAt:"2026-12-01T12:00:00Z",...extra});
const message=(id,subject,sender="new@example.test",extra={})=>({id,internetMessageId:"<"+id+"@example.test>",receivedDateTime:stamp,subject,sender,body:"",bodyContentType:"text",...extra});
const createPortfolioCorrespondencePreview=options=>makePreview({readProposals:()=>[],messageDedupeKey:m=>m.internetMessageId,...options});
test("watch index retains all valid saved emails, current vs earlier, and separate owners/assets",()=>{
 assert.deepEqual(savedAddresses(" A@example.test; b@example.test,\nA@example.test; Name <c@example.test>; malformed"),["a@example.test","b@example.test"]);
 const index=buildWatchIndex([
  holding("Acme Fund","Beaman Ventures","new@example.test; second@example.test"),
  holding("Acme Fund","Beaman Ventures","old@example.test",{id:"prior",createdAt:"2026-10-01T00:00:00Z"}),
  holding("Acme Fund","Lee Beaman","shared@example.test"),
  holding("Acme Fund","Lee Beaman","public@example.test",{assetType:"Public Stock"}),
  holding("Hidden","Lee Beaman IRA","hidden@example.test"),
  holding("Watchlist","Lee Beaman","watch@example.test",{isWatchlistOnly:true})
 ]);
 assert.equal(index.length,3);
 assert.deepEqual([...index[0].current],["new@example.test","second@example.test"]);
 assert.deepEqual([...index[0].older],["old@example.test"]);
 assert.deepEqual(index[2].names,[]);
 assert.equal(index[1].entity,"Lee Beaman");
});
test("saved contact alone is a review cue, not a holding identity or owner resolution",()=>{
 const index=buildWatchIndex([holding("Acme Fund","Beaman Ventures","shared@example.test"),holding("Acme Fund","Lee Beaman","shared@example.test")]);
 const row=classifyCorrespondence(message("x","Checking in","SHARED@EXAMPLE.TEST"),index);
 assert.equal(row.candidateCount,2);
 assert.ok(row.candidates.every(r=>r.contact==="current-saved"&&!r.nameMatch));
 assert.deepEqual(row.candidates.map(r=>r.entity),["Beaman Ventures","Lee Beaman"]);
 assert.equal(row.investmentId,undefined);
});
test("new sender holding-name cues and earlier saved contact remain distinct; overlapping legal names are ambiguous",()=>{
 const index=buildWatchIndex([
   holding("Acme Ventures Fund II","Beaman Ventures","now@example.test"),
   holding("Acme Ventures Fund II","Beaman Ventures","prior@example.test",{createdAt:"2026-10-01T00:00:00Z",id:"old"}),
   holding("Acme Ventures Fund II-A","Lee Beaman","other@example.test"),
   holding("Elm Capital","Lee Beaman","",{investmentAliases:["Elm Growth Fund"]})
 ]);
 const shared=classifyCorrespondence(message("a","Acme Ventures Fund II-A quarterly report","new@example.test"),index);
 assert.equal(shared.candidateCount,2);
 assert.ok(shared.candidates.every(c=>c.contact==="not-saved-for-position"&&c.nameMatch));
 const earlier=classifyCorrespondence(message("b","Hello","prior@example.test"),index);
 assert.equal(earlier.candidates[0].contact,"historical-saved");
 const forwarded=classifyCorrespondence(message("c","Fwd: Documents","new@example.test",{body:"Forwarded message: Please see the quarterly report for Elm Growth Fund."}),index);
 assert.equal(forwarded.candidates[0].company,"Elm Capital");
 assert.equal(classifyCorrespondence(message("d","Coffee","new@example.test",{body:"Elm Growth Fund sounds like a place to grab coffee."}),index),null);
});
test("generic names, unrelated house correspondence and automated digests do not create review rows",()=>{
 const index=buildWatchIndex([holding("Vue","Lee Beaman","staff@office.test"),holding("Gold","Lee Beaman",""),holding("Acme Fund","Beaman Ventures","investor@example.test")]);
 assert.equal(classifyCorrespondence(message("a","Seeing Vue later","new@example.test"),index),null);
 assert.equal(classifyCorrespondence(message("b","Gold price investment outlook","new@example.test"),index),null);
 assert.equal(classifyCorrespondence(message("c","Lunch?","staff@office.test"),index,{houseDomains:["office.test"]}),null);
 assert.equal(classifyCorrespondence(message("d","Morning Executive Brief - Monday","investor@example.test",{body:"Acme Fund investment report"}),index),null);
 assert.equal(classifyCorrespondence(message("e","Vue quarterly report","new@example.test"),index).candidates[0].company,"Vue");
});
test("decision documents, attachment-name cues and impersonation warnings remain inspection-only",()=>{
 const index=buildWatchIndex([holding("Acme Fund","Lee Beaman","")]);
 const row=classifyCorrespondence(message("a","Documents","unknown@example.test",{attachments:[{name:"Acme Fund shareholder consent.pdf"}],body:"Potential impersonation",attachmentsTruncated:true}),index);
 assert.equal(row.candidates[0].nameMatch,true);
 assert.equal(row.decisionDocument,true);
 assert.equal(row.identityWarning,true);
 assert.equal(row.attachmentsTruncated,true);
 assert.equal(row.body,undefined);
 assert.equal(row.attachments,undefined);
});
test("bounded preview rejects wrong account and invalid date before any mailbox or snapshot read",async()=>{
 let reads=0;
 const preview=createPortfolioCorrespondencePreview({readInvestments:()=>{reads++;return [];},fetchPage:async()=>{reads++;return {messages:[],scannedMessages:0};}});
 for(const wrong of [{...user,email:"other@example.test"},{...user,role:"editor"}]){
  await assert.rejects(preview({user:wrong,fromDate,throughDate,now}),{statusCode:403});
 }
 await assert.rejects(preview({user,fromDate:"2026-11-01",throughDate,now}),{statusCode:400});
 assert.equal(reads,0);
});
test("preview counts a duplicate only once, exposes partial paging, and returns no body or provider IDs",async()=>{
 const calls=[];
 const preview=createPortfolioCorrespondencePreview({
  readInvestments:()=>[holding("Acme Fund","Beaman Ventures","known@example.test"),holding("No Contact","Lee Beaman","")],
  fetchPage:async options=>{
   calls.push(options);
   assert.equal(options.since,"2026-12-21T06:00:00.000Z");assert.equal(options.until,"2026-12-22T06:00:00.000Z");
   const messages=calls.length===1?[message("one","Acme Fund report","known@example.test",{body:"SECRET_PAYLOAD",webLink:"SECRET_URL"})]:
     calls.length===2?[message("one","Acme Fund report","known@example.test"),message("two","No Contact investor update","unknown@example.test")]:[];
   return {messages,continuationCursor:"cursor-"+calls.length,scannedMessages:messages.length};
  }
 });
 const result=await preview({user,fromDate,throughDate,now});
 assert.equal(calls.length,4);assert.equal(result.partial,true);assert.equal(result.scanned,3);assert.equal(result.distinctMessages,2);
 assert.equal(result.duplicateCount,1);assert.equal(result.matched,2);assert.equal(result.missingCurrentContact,1);
 assert.equal(result.uniqueSavedContacts,1);assert.equal(result.observedSavedContacts,1);
 assert.deepEqual(result.contacts[0].current,[{email:"known@example.test",observed:1}]);
 assert.equal(result.rows[1].candidates[0].contact,"not-saved-for-position");
 assert.doesNotMatch(JSON.stringify(result),/SECRET_PAYLOAD|SECRET_URL|internetMessageId|cursor-|<one@/);
});
test("preview fails closed for out-of-range sources or repeated provider cursor",async()=>{
 const input={user,fromDate,throughDate,now};
 const create=fetchPage=>createPortfolioCorrespondencePreview({readInvestments:()=>[],fetchPage});
 await assert.rejects(create(async()=>({messages:[message("outside","Hello","x@example.test",{receivedDateTime:"2026-12-22T06:00:00Z"})],scannedMessages:1}))(input),{statusCode:502});
 await assert.rejects(create(async()=>({messages:[],scannedMessages:0,continuationCursor:"repeat"}))(input),{statusCode:502});
});
test("historical opportunity preview shares one bounded mailbox scan, distinguishes prior and repeated sources, and never stages",async()=>{
 const prior=[{id:"PRIVATE_PROPOSAL_ID",sourceMessageKeys:["<prior@example.test>"],status:"dismissed"},
   {id:"old-approved",sourceType:"Inbox opportunity discovery",status:"approved",sender:"known@example.test",subject:"Prior Investment Opportunity",extractedData:{source:{conversationId:"prior-thread"}}}];
 const snapshot=JSON.stringify(prior);
 let pageReads=0,proposalReads=0;
 const docs="You have soft circled participation. Attached are draft subscription docs; we are closing the week of January 11.";
 const preview=createPortfolioCorrespondencePreview({
   readInvestments:()=>[holding("Acme Fund","Beaman Ventures","known@example.test")],
   readProposals:()=>{proposalReads++;return prior;},
   fetchPage:async()=>{
     pageReads++;
     const messages=pageReads===1?[
       message("prior","A private investment opportunity","outside@example.test",{body:"We are raising a new fund."}),
       message("offer","Project Land Sub Docs","outside@example.test",{body:docs,conversationId:"same-thread",webLink:"SECRET_LINK",attachments:[{name:"SECRET_ATTACHMENT"}]}),
       message("known","Acme Fund investment opportunity","known@example.test",{body:"We are raising a new fund."}),
       message("old-copy","Prior Investment Opportunity","known@example.test",{conversationId:"prior-thread"}),
       message("noise","Morning Executive Brief","outside@example.test",{body:"We are raising a new fund."}),
       message("consent","Acme Fund shareholder consent","known@example.test",{body:"We are raising a new fund."})
     ]:[message("offer-repeat","Project Land Sub Docs","outside@example.test",{body:docs,conversationId:"same-thread"}),message("offer","Project Land Sub Docs","outside@example.test",{body:docs,conversationId:"same-thread"})];
     return {messages,scannedMessages:messages.length,continuationCursor:pageReads===1?"PRIVATE_CURSOR":""};
   }
 });
 const result=await preview({user,fromDate,throughDate,now});
 assert.equal(pageReads,2);assert.equal(proposalReads,1);assert.equal(result.partial,false);assert.equal(result.duplicateCount,1);
 assert.deepEqual(result.opportunityCounts,{total:5,unreviewed:2,priorSource:2,repeated:1});
 assert.deepEqual(result.opportunityRows.map(r=>r.sourceReview),["prior-source","no-recorded-source-proposal","no-recorded-source-proposal","prior-source","repeated-in-preview"]);
 assert.equal(result.opportunityRows[2].possibleHoldingCount,1);
 assert.doesNotMatch(JSON.stringify(result),/PRIVATE_PROPOSAL_ID|PRIVATE_CURSOR|SECRET_LINK|SECRET_ATTACHMENT|soft circled|internetMessageId|sourceMessageKey|prior-thread|same-thread/);
 assert.equal(JSON.stringify(prior),snapshot);
});
test("historical opportunity scan cannot label sources unreviewed when proposal state or identity is unavailable",async()=>{
 let graphReads=0;
 const fetchPage=async()=>{graphReads++;const messages=[message("a","Investment opportunity")];return {messages,scannedMessages:1};};
 const bad=createPortfolioCorrespondencePreview({readInvestments:()=>[],readProposals:()=>null,fetchPage});
 await assert.rejects(bad({user,fromDate,throughDate,now}),{statusCode:502});assert.equal(graphReads,0);
 const missingKey=createPortfolioCorrespondencePreview({readInvestments:()=>[],messageDedupeKey:()=>"",fetchPage});
 await assert.rejects(missingKey({user,fromDate,throughDate,now}),{statusCode:502});assert.equal(graphReads,1);
});
const graphResponse=(payload,status=200)=>({ok:status>=200&&status<300,status,headers:{get:()=>""},text:async()=>JSON.stringify(payload)});
const since="2026-12-21T06:00:00.000Z",until="2026-12-22T06:00:00.000Z";
function graphFixture(makePage){
 const calls=[];
 const graph=createMicrosoftGraphMailService({tenantId:"tenant",clientId:"client",clientSecret:"synthetic",mailboxUser:"tyler@beamanventures.com",folderName:"Inbox",graphBaseUrl:"https://graph.test/v1.0",tokenBaseUrl:"https://login.test",fetchImpl:async(url,options={})=>{
  const u=new URL(url);calls.push({u,options});
  if(u.hostname==="login.test")return graphResponse({access_token:"token",expires_in:3600});
  if(u.pathname.endsWith("/mailFolders"))return graphResponse({value:[{id:"inbox",displayName:"Inbox"}]});
  if(u.pathname.endsWith("/mailFolders/inbox"))return graphResponse({id:"inbox",displayName:"Inbox"});
  assert.ok(u.pathname.endsWith("/mailFolders/inbox/messages"));
  return graphResponse(makePage(u));
 }});
 return {graph,calls};
}
test("Graph bounded discovery constrains both dates and validates continuation query",async()=>{
 const f=graphFixture(u=>{
  assert.equal(u.searchParams.get("$filter"),"receivedDateTime ge "+since+" and receivedDateTime lt "+until);
  const url=new URL(u);url.searchParams.set("$skip","25");
  return {value:[],...(u.searchParams.has("$skip")?{}:{"@odata.nextLink":url.toString()})};
 });
 const first=await f.graph.fetchOpportunityInboxPage({since,until});
 assert.ok(first.continuationCursor);
 const later=await f.graph.fetchOpportunityInboxPage({since,until,continuationCursor:first.continuationCursor});
 assert.equal(later.continuationCursor,"");
 const tampered=new URL(first.continuationCursor);tampered.searchParams.set("$filter","receivedDateTime ge "+since);
 await assert.rejects(f.graph.fetchOpportunityInboxPage({since,until,continuationCursor:tampered.toString()}),/untrusted/);
 assert.ok(f.calls.every(c=>!c.u.pathname.includes("attachments")));
});
test("Graph rejects bounded response at exclusive end without opening attachments",async()=>{
 const f=graphFixture(()=>({value:[{id:"outside",internetMessageId:"<outside>",parentFolderId:"inbox",receivedDateTime:until,hasAttachments:true,from:{emailAddress:{address:"x@example.test"}}}]}));
 await assert.rejects(f.graph.fetchOpportunityInboxPage({since,until}),{statusCode:502});
 assert.ok(f.calls.every(c=>!c.u.pathname.includes("attachments")));
});
test("only individual reviewer can call bounded preview and UI uses text rendering, not action controls",()=>{
 const server=fs.readFileSync(path.join(__dirname,"../server.js"),"utf8"), app=fs.readFileSync(path.join(__dirname,"../public/app.js"),"utf8");
 const start=server.indexOf('url.pathname==="/api/bv-intelligence/portfolio-correspondence-preview"'),end=server.indexOf('url.pathname === "/api/bv-intelligence/historical-preview"',start);
 assert.ok(start>=0&&end>start);
 const route=server.slice(start,end);
 assert.match(route,/authorizedReviewer\(user\)/);assert.match(route,/TEAM_USERS\[user.email\]/);
 assert.match(route,/private, no-store/);assert.match(route,/intakeCoordinator\.run/);assert.match(route,/discoveryEnabled/);
 assert.doesNotMatch(route,/saveAiUpdateProposal|applyApproved|writeJsonFile|sendEmail/);
 const ui=app.slice(app.indexOf("function mountBvPortfolioCorrespondencePreview"),app.indexOf("function renderBvPortfolioCoverage"));
 assert.match(ui,/currentUser\?\.email\?\.toLowerCase/);assert.match(ui,/\.textContent=value/);
 assert.match(ui,/scope===bvTaskScopeKey\(\)/);assert.match(ui,/Partial scan/);
 assert.match(ui,/data\.opportunityRows/);assert.match(ui,/No historical proposal was created, no checkpoint was advanced/);
 assert.doesNotMatch(ui,/innerHTML|approve-ai|stage-historical|match-new-deal/);
});

test("possible forgery and spoofing warnings remain visible for matched holdings but never create an opportunity cue",()=>{
 const index=buildWatchIndex([holding("Acme Fund","Lee Beaman","new@example.test")]);
 const warn=classifyCorrespondence(message("forgery","[WARNING Possible Forgery] Fwd: Acme Fund investment opportunity","new@example.test"),index);
 assert.equal(warn.identityWarning,true);
 assert.equal(warn.candidateCount,1);
 const preview=classifyCorrespondence(message("spoof","Acme Fund investor update","new@example.test",{bodyPreview:"Warning: possible spoofing"}),index);
 assert.equal(preview.identityWarning,true);
 const legitimate=classifyCorrespondence(message("legitimate","Acme Fund forgery prevention technology investment","new@example.test"),index);
 assert.equal(legitimate.identityWarning,false);
});

test("historical opportunity review shows saved positions and separate possible prior proposal titles without inferring duplicates",async()=>{
 const prior=[
  {id:"PRIVATE_PRIOR",proposalType:"new-deal",opportunityName:"Nova",sender:"known@example.test",status:"pending",dealData:{companyName:{value:"Nova"},amount:{value:999123}}},
  {id:"PRIVATE_PRIOR2",proposalType:"new-deal",opportunityName:"Cedar Fund",sender:"different@example.test",status:"rejected"},
  {id:"PRIVATE_PRIOR3",proposalType:"new-deal",sourceType:"Inbox opportunity discovery",opportunityName:"Fwd: Cedar Fund investment opportunity",sender:"different@example.test",status:"approved"},
  {id:"PRIVATE_PRIOR4",proposalType:"new-deal",opportunityName:"Fund",sender:"known@example.test",status:"pending"},
  {id:"PRIVATE_PRIOR5",proposalType:"new-deal",opportunityName:"Nova shareholder consent",sender:"known@example.test",status:"pending"},
  {id:"PRIVATE_PRIOR6",proposalType:"existing-update",opportunityName:"Cedar Fund",sender:"known@example.test",status:"pending"}
 ];
 const original=JSON.stringify(prior);
 const preview=createPortfolioCorrespondencePreview({
  readInvestments:()=>[holding("Cedar Fund","Lee Beaman","known@example.test"),holding("Cedar Fund","Beaman Ventures","previous@example.test")],
  readProposals:()=>prior,
  fetchPage:async()=>{
   const messages=[
    message("short","Nova investment opportunity","known@example.test"),
    message("shortother","Nova investment opportunity","outside@example.test"),
    message("cedar","Cedar Fund investment opportunity","known@example.test"),
    message("substring","Supernova investment opportunity","known@example.test"),
    message("partial","Cedar Fund new investment opportunity","known@example.test")
   ];return {messages,scannedMessages:messages.length};
  }
 });
 const result=await preview({user,fromDate,throughDate,now});
 assert.equal(result.opportunityCounts.unreviewed,5);
 assert.deepEqual(result.opportunityRows[0].relatedProposals,[{title:"Nova",status:"pending",sameSender:true}]);
 assert.equal(result.opportunityRows[1].relatedProposalCount,0);
 assert.equal(result.opportunityRows[2].possibleHoldingCount,2);
 assert.deepEqual(result.opportunityRows[2].possibleHoldings.map(p=>p.entity),["Lee Beaman","Beaman Ventures"]);
 assert.deepEqual(result.opportunityRows[2].relatedProposals,[{title:"Cedar Fund",status:"rejected",sameSender:false},{title:"Fwd: Cedar Fund investment opportunity",status:"approved",sameSender:false}]);
 assert.equal(result.opportunityRows[3].relatedProposalCount,0);
 assert.equal(result.opportunityRows[4].relatedProposalCount,1);
 assert.doesNotMatch(JSON.stringify(result),/PRIVATE_PRIOR|999123|sourceMessageKey|graphMessageId/);
 assert.equal(JSON.stringify(prior),original);
});

test("related proposal title cues are bounded and do not change source counts or expose identifiers",async()=>{
 const prior=Array.from({length:15},(_,i)=>({id:"PRIVATE_"+i,proposalType:"new-deal",opportunityName:"Nova",sender:"known@example.test",status:"pending"}));
 const create=()=>createPortfolioCorrespondencePreview({
  readInvestments:()=>[],readProposals:()=>prior,fetchPage:async()=>({messages:[message("fresh","Nova preview","known@example.test",{body:"We are raising a new fund."})],scannedMessages:1})
 });
 const result=await create()({user,fromDate,throughDate,now});
 assert.deepEqual(result.opportunityCounts,{total:1,unreviewed:1,priorSource:0,repeated:0});
 assert.equal(result.opportunityRows[0].relatedProposalCount,15);
 assert.equal(result.opportunityRows[0].relatedProposals.length,12);
 assert.doesNotMatch(JSON.stringify(result),/PRIVATE_/);
 const ui=fs.readFileSync(path.join(__dirname,"../public/app.js"),"utf8");
 assert.match(ui,/relatedProposalCount.*possible related recorded proposal/);
 assert.match(ui,/title evidence only; verify legal vehicle, owner and allocation/);
 assert.match(ui,/possibleHoldings/);
 assert.match(ui,/additional related proposal cue/);
});
