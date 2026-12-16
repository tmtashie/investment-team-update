const test=require("node:test");
const assert=require("node:assert/strict");
const {historicalPreviewWindow,createAiEmailIntakeService}=require("../services/aiEmailIntakeService");
const {createMicrosoftGraphMailService}=require("../services/microsoftGraphMailService");
const now=new Date("2026-12-16T05:00:00.000Z");
const fromDate="2026-12-01",throughDate="2026-12-03";
const window=historicalPreviewWindow(fromDate,throughDate,now);
test("Central date ranges respect DST, present time, and strict bounds",()=>{
  const spring=historicalPreviewWindow("2026-03-08","2026-03-08",now);
  assert.equal(spring.since,"2026-03-08T06:00:00.000Z");
  assert.equal(spring.until,"2026-03-09T05:00:00.000Z");
  const fall=historicalPreviewWindow("2026-11-01","2026-11-01",now);
  assert.equal(Date.parse(fall.until)-Date.parse(fall.since),25*3600000);
  assert.equal(historicalPreviewWindow("2026-12-15","2026-12-15",now).until,now.toISOString());
  for(const dates of [["2026-11-01","2026-12-01"],["2026-02-30","2026-03-01"],["2026-12-16","2026-12-16"],["2025-12-14","2025-12-15"],["2026-12-03","2026-12-02"]]){
    assert.throws(()=>historicalPreviewWindow(...dates,now),{statusCode:400});
  }
});
const sender="approved@example.test";
const source=(id,overrides={})=>({id,graphMessageId:id,internetMessageId:"<"+id+"@example.test>",sender,receivedDateTime:"2026-12-02T12:00:00Z",subject:"Investment update",hasAttachments:true,...overrides});
test("Only recoverable exact-approved sources are returned; read-only and deduplicated",async()=>{
  const messages=["new","skip","retry","stale","active","processed","prior-proposal","existing"].map(id=>source(id));
  messages.push(source("missing-id",{internetMessageId:""}),source("outside",{receivedDateTime:window.until}),source("other",{sender:"else@example.test"}),source("new"));
  const prior={};
  for(const [id,status,extra] of [["skip","skipped",{}],["retry","failed",{}],["stale","reserved",{reservedAt:"2026-12-01T00:00:00Z"}],["active","reserved",{reservedAt:"2026-12-16T04:59:00Z"}],["processed","processed",{}],["prior-proposal","skipped",{proposalIds:["rejected-proposal"]}]])prior[id]={...source(id),status,proposalIds:[],...extra};
  let reads=0;
  const forbidden=()=>{throw Error("Mutation or analysis must not run");};
  const graphMailService={isConfigured:()=>true,previewHistoricalIntakeMessages:async({since,until,selectMessage})=>{
    reads++; assert.equal(since,window.since); assert.equal(until,window.until);
    return {folderName:"Inbox",scannedMessages:messages.length,pagesScanned:1,scanLimitReached:false,maxPages:12,maxCandidates:20,messages:messages.filter(selectMessage).map(m=>({...m,body:"private",bodyPreview:"private"}))};
  }};
  const stateService={findByMessage:({id})=>prior[id],reserve:forbidden,markProcessed:forbidden,markSkipped:forbidden,markFailed:forbidden};
  const service=createAiEmailIntakeService({graphMailService,stateService,allowedSenders:sender,allowedDomains:"example.test",
    hasAnySourceProposal:identity=>identity.graphMessageId==="existing",analyzeInvestmentUpdate:forbidden,saveAiUpdateProposal:forbidden,saveUpload:forbidden});
  const input={fromDate,throughDate,now,user:{role:"master-editor"}};
  await assert.rejects(service.previewHistoricalEmails({...input,user:{role:"viewer"}}),{statusCode:403});
  const domainOnly=createAiEmailIntakeService({graphMailService,stateService,allowedDomains:"example.test"});
  await assert.rejects(domainOnly.previewHistoricalEmails(input),{statusCode:403});
  assert.equal(reads,0);
  const result=await service.previewHistoricalEmails(input);
  assert.deepEqual(result.messages.map(m=>[m.graphMessageId,m.eligibilityStatus]),[["new","not-yet-ingested"],["skip","previously-skipped"],["retry","retry-eligible"],["stale","retry-eligible"]]);
  assert.equal(result.configuredSenderCount,1);
  assert.ok(!JSON.stringify(result).includes("private"));
  assert.equal(reads,1);
});
const response=(payload,status=200)=>({ok:status>=200&&status<300,status,headers:{get:()=>""},text:async()=>JSON.stringify(payload)});
const raw=(id,address=sender,stamp="2026-12-02T12:00:00Z")=>({id,internetMessageId:"<"+id+"@example.test>",from:{emailAddress:{address}},receivedDateTime:stamp});
const setup=responses=>{
  const calls=[];
  const service=createMicrosoftGraphMailService({tenantId:"tenant",clientId:"client",clientSecret:"secret",mailboxUser:"updates@example.test",folderName:"Inbox",maxMessagesPerRun:10,
    graphBaseUrl:"https://graph.test/v1.0",tokenBaseUrl:"https://login.test",fetchImpl:async(url,options={})=>{
      calls.push({url:String(url),options});assert.ok(responses.length,"Unexpected Graph request");return responses.shift();
    }});
  return {service,calls};
};
const prefix=()=>[response({access_token:"token"}),response({value:[{id:"folder-1",displayName:"Inbox"}]})];
test("Graph scans narrow routing metadata and fetches only selected subject headers",async()=>{
  const {service,calls}=setup([...prefix(),response({value:[raw("approved"),raw("unapproved","else@example.test"),raw("outside",sender,window.until)]}),
    response({...raw("approved"),parentFolderId:"folder-1",subject:"Quarterly report",hasAttachments:true,body:{content:"private body"}})]);
  const result=await service.previewHistoricalIntakeMessages({since:window.since,until:window.until,selectMessage:m=>m.sender===sender});
  assert.equal(result.scannedMessages,3);assert.equal(result.messages.length,1);
  assert.equal(result.messages[0].subject,"Quarterly report");assert.equal(result.scanLimitReached,false);
  assert.ok(!JSON.stringify(result).includes("private body"));
  assert.equal(calls.length,4);
  const routing=new URL(calls[2].url).searchParams.get("$select").split(",");
  assert.deepEqual(routing,["id","internetMessageId","from","sender","receivedDateTime"]);
  const detail=new URL(calls[3].url).searchParams.get("$select").split(",");
  assert.ok(detail.includes("subject"));assert.ok(!detail.includes("body")&&!detail.includes("bodyPreview"));
  assert.ok(calls.slice(1).every(call=>!call.options.method||call.options.method==="GET"));
  assert.ok(calls.every(call=>!call.url.includes("unapproved")&&!call.url.includes("/attachments")));
});
test("Historical preview fails closed on an untrusted cursor or changed sender",async()=>{
  let run=setup([...prefix(),response({value:[raw("approved")],"@odata.nextLink":"https://evil.test/messages"})]);
  await assert.rejects(run.service.previewHistoricalIntakeMessages({since:window.since,until:window.until,selectMessage:()=>true}));
  assert.equal(run.calls.length,3);
  run=setup([...prefix(),response({value:[raw("approved")]}),response({...raw("approved","else@example.test"),parentFolderId:"folder-1"})]);
  await assert.rejects(run.service.previewHistoricalIntakeMessages({since:window.since,until:window.until,selectMessage:m=>m.sender===sender}),{statusCode:409});
});

test("Page cap warns about partial coverage without following the next page",async()=>{
  const responses=prefix();
  for(let i=1;i<=12;i++){
    const params=new URLSearchParams({"$top":"50","$orderby":"receivedDateTime asc","$filter":"receivedDateTime ge "+window.since,"$select":"id,internetMessageId,from,sender,receivedDateTime","$skip":String(i)});
    responses.push(response({value:Array.from({length:50},(_,j)=>raw("unapproved-"+i+"-"+j,"else@example.test")),"@odata.nextLink":"https://graph.test/v1.0/users/updates%40example.test/mailFolders/folder-1/messages?"+params}));
  }
  const {service,calls}=setup(responses);
  const result=await service.previewHistoricalIntakeMessages({since:window.since,until:window.until,selectMessage:m=>m.sender===sender});
  assert.equal(result.pagesScanned,12);
  assert.equal(result.scannedMessages,600);
  assert.equal(result.routingPageSize,50);
  assert.equal(new URL(calls[2].url).searchParams.get("$top"),"50");
  assert.equal(result.scanLimitReached,true);
  assert.equal(result.messages.length,0);
  assert.equal(calls.length,14);
});
