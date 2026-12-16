const test=require("node:test");
const assert=require("node:assert/strict");
const {createAiEmailIntakeService,historicalAttentionForSubject}=require("../services/aiEmailIntakeService");
const {createHistoricalSelectionStore}=require("../services/historicalSelectionStore");
const now=new Date("2026-12-16T06:00:00Z");
const master={email:"master@example.test",role:"master-editor"};
const sender="approved@example.test";
const entry=(id,subject,extra={})=>({graphMessageId:id,internetMessageId:"<"+id+"@example.test>",sender,subject,status:"skipped",proposalIds:[],receivedDateTime:"2026-12-12T12:00:00Z",processedAt:"2026-12-15T12:00:00Z",...extra});
test("Subject-only attention is conservative and does not infer amounts or obligations",()=>{
  assert.equal(historicalAttentionForSubject("Fwd: ACTION REQUIRED: Capital Call Due on 18-Dec-2026").kind,"funding-action");
  assert.equal(historicalAttentionForSubject("Distribution notice").kind,"fund-notice");
  assert.equal(historicalAttentionForSubject("Company December newsletter").kind,"portfolio-report");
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
