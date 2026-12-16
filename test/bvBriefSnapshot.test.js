const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("node:fs");
const os = require("node:os");
const path = require("node:path");
const crypto = require("node:crypto");
const { readSnapshotRows, formatAutomaticMonitorBrief, formatPreservedSourceBrief } = require("../services/bvBriefSnapshotService");

test("strict saved-record reading rejects missing, malformed, non-array and duplicate IDs",()=>{
  for(const raw of ["{","{}","[null]","[{}]",'[{"id":"x"},{"id":"x"}]']) {
    assert.throws(()=>readSnapshotRows("fixture",()=>raw));
  }
  assert.throws(()=>readSnapshotRows("fixture",()=>{throw new Error("missing")}));
  assert.deepEqual(readSnapshotRows("fixture",()=>"[]"),[]);
});

test("authenticated server brief uses saved records only, respects role and filters, and fails closed",async t=>{
  const dir=fs.mkdtempSync(path.join(os.tmpdir(),"bv-brief-"));
  process.env.DATA_DIR=dir;
  process.env.SESSION_SECRET="test-only-secret-not-production";
  process.env.TEAM_USERS="editor@example.test:test-pass:editor,master@example.test:test-pass:master-editor,viewer@example.test:test-pass:dashboard-viewer";
  process.env.AI_EMAIL_INTAKE_ENABLED="false";
  process.env.AI_EMAIL_AUTO_MONITOR_ENABLED="false";
  process.env.AI_EMAIL_ALLOWED_SENDERS="approved@example.test,unrelated@example.test";
  process.env.AI_EMAIL_ALLOWED_DOMAINS="";
  process.env.BV_BRIEF_DELIVERY_ENABLED="false";
  process.env.BV_BRIEF_SCHEDULE_ENABLED="false";
  process.env.BV_BRIEF_DELIVERY_RECIPIENT="master@example.test";
  const createdAt=new Date().toISOString();
  const inv=(id,company,entity,assetType="Private Investment",status="Approved")=>({id,company,entity,assetType,status,createdAt,reportUpdates:[]});
  const investments=[{...inv("visible","Visible Company","Beaman Ventures"),contactEmail:"Approved@Example.test"},inv("hidden","Restricted IRA","Lee Beaman IRA"),inv("public","Restricted public stock","Lee Beaman","Public Stock"),
    {...inv("lee","Lee Company","Lee Beaman","Fund","funded"),contactEmail:"candidate@example.test",reportUpdates:[{date:"2026-01-01",title:"Report"}]}];
  const tasks=[{id:"task",company:"Visible Company",entity:"Beaman Ventures",title:"Request quarterly report",status:"Open",dueDate:"2000-01-01",createdAt},
    {id:"hidden-task",company:"Visible Company",entity:"Beaman Ventures",sourceInvestmentId:"hidden",title:"Restricted task",status:"Open",dueDate:"2000-01-01",createdAt}];
  const proposals=[{id:"visible-p",investmentId:"visible",status:"pending",subject:"Visible proposal",summary:"Review proposed update",createdAt,sourceDate:"2026-01-01"},
    {id:"hidden-p",investmentId:"hidden",status:"pending",subject:"Restricted IRA proposal",summary:"Hidden details",createdAt},
    {id:"public-p",investmentId:"public",status:"pending",subject:"Restricted public proposal",createdAt},
    {id:"undated",investmentId:"visible",status:"pending",subject:"Undated legacy proposal"}];
  const files={"investments.json":investments,"tasks.json":tasks,"ai-update-proposals.json":proposals};
  for(const [name,value] of Object.entries(files)) fs.writeFileSync(path.join(dir,name),JSON.stringify(value));
  const {server}=require("../server");
  await new Promise((resolve,reject)=>{server.once("error",reject);server.listen(0,"127.0.0.1",resolve)});
  t.after(async()=>{await new Promise(resolve=>server.close(resolve));fs.rmSync(dir,{recursive:true,force:true})});
  const base="http://127.0.0.1:"+server.address().port;
  const endpoint=base+"/api/bv-intelligence/brief";
  async function login(email) {
    const response=await fetch(base+"/api/session",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({email,password:"test-pass"})});
    assert.equal(response.status,200);
    return response.headers.get("set-cookie").split(";")[0];
  }
  const original=Object.fromEntries(Object.keys(files).map(name=>[name,fs.readFileSync(path.join(dir,name),"utf8")]));
  const anonymous=await fetch(endpoint);
  assert.equal(anonymous.status,401);
  assert.match(anonymous.headers.get("cache-control"),/no-store/);
  const viewer=await login("viewer@example.test");
  assert.equal((await fetch(endpoint,{headers:{cookie:viewer}})).status,403);
  const editor=await login("editor@example.test");
  const response=await fetch(endpoint,{headers:{cookie:editor}});
  assert.equal(response.status,200);
  assert.match(response.headers.get("cache-control"),/private, no-store/);
  const body=await response.json();
  assert.equal(body.source,"saved-records");
  assert.equal(body.brief.ready,true);
  assert.equal(body.brief.coverageSummary.count,2);
  assert.equal(body.brief.taskSummary.open,1);
  assert.equal(body.brief.proposalSummary.newPending.count,1);
  assert.equal(body.brief.proposalSummary.backlog.count,1);
  assert.equal(body.brief.proposalSummary.reportingWindow.newPending.count,1);
  assert.equal(body.brief.proposalSummary.reportingWindow.otherPending.count,1);
  assert.match(body.text,/Reporting window: since .* at 7 AM Central/);
  assert.doesNotMatch(JSON.stringify(body),/Restricted IRA|Restricted public|Restricted task|Hidden details/);
  assert.match(body.text,/no reminder synchronization, email check, or delivery was triggered/);
  const master=await login("master@example.test");
  const senderAudit=base+"/api/bv-intelligence/sender-coverage";
  assert.equal((await fetch(senderAudit)).status,401);
  for(const cookie of [viewer,editor]) assert.equal((await fetch(senderAudit,{headers:{cookie}})).status,403);
  const senderResponse=await fetch(senderAudit,{headers:{cookie:master}});
  assert.equal(senderResponse.status,200);
  assert.match(senderResponse.headers.get("cache-control"),/private, no-store/);
  const senderCoverage=await senderResponse.json();
  assert.equal(senderCoverage.total,2);
  assert.equal(senderCoverage.counts["approved-contact"],1);
  assert.equal(senderCoverage.counts["not-approved"],1);
  assert.equal(senderCoverage.expansionReview.candidateCount,1);
  assert.equal(senderCoverage.expansionReview.candidates[0].email,"candidate@example.test");
  assert.doesNotMatch(JSON.stringify(senderCoverage),/Restricted IRA|Restricted public|unrelated@example.test/);
  const delivery=base+"/api/bv-intelligence/delivery";
  assert.equal((await fetch(delivery)).status,401);
  assert.equal((await fetch(delivery,{headers:{cookie:editor}})).status,403);
  assert.equal((await fetch(delivery,{headers:{cookie:viewer}})).status,403);
  const disabled=await fetch(delivery,{headers:{cookie:master}});
  assert.equal(disabled.status,200);
  assert.match(disabled.headers.get("cache-control"),/no-store/);
  const disabledBody=await disabled.json();
  assert.equal(disabledBody.available,false);
  assert.equal(disabledBody.schedule.enabled,false);
  assert.equal(disabledBody.schedule.configured,false);
  assert.equal(disabledBody.schedule.timezone,"America/Chicago");
  const post=(payload)=>fetch(delivery,{method:"POST",headers:{cookie:master,"Content-Type":"application/json"},body:JSON.stringify(payload)});
  assert.equal((await post({fingerprint:"a".repeat(64),recipient:"other@example.test"})).status,400);
  assert.equal((await post({fingerprint:"a".repeat(64)})).status,403);
  assert.equal(fs.existsSync(path.join(dir,"bv-brief-delivery")),false);
  const masterBody=await (await fetch(endpoint,{headers:{cookie:master}})).json();
  assert.equal(masterBody.brief.proposalSummary.newPending.count,3);
  assert.match(masterBody.text,/AUTOMATIC MAILBOX MONITOR[\s\S]*Automatic monitoring disabled/);
  assert.doesNotMatch(body.text,/AUTOMATIC MAILBOX MONITOR|PRESERVED CORRESPONDENCE/);
  assert.match(masterBody.text,/PRESERVED CORRESPONDENCE/);
  // Signed but stale elevated role: reject when configured role does not match.
  const encoded=Buffer.from(JSON.stringify({email:"editor@example.test",role:"master-editor",expiresAt:Date.now()+60000})).toString("base64url");
  const sig=crypto.createHmac("sha256",process.env.SESSION_SECRET).update(encoded).digest("base64url");
  assert.equal((await fetch(endpoint,{headers:{cookie:"investment_team_session="+encoded+"."+sig}})).status,403);
  for(const [name,raw] of Object.entries(original)) assert.equal(fs.readFileSync(path.join(dir,name),"utf8"),raw);
  fs.writeFileSync(path.join(dir,"tasks.json"),"{ invalid");
  const failed=await fetch(endpoint,{headers:{cookie:editor}});
  assert.equal(failed.status,503);
  assert.equal((await failed.json()).brief,undefined);
  assert.equal(fs.readFileSync(path.join(dir,"tasks.json"),"utf8"),"{ invalid");
  fs.writeFileSync(path.join(dir,"investments.json"),"{ invalid");
  const badAudit=await fetch(senderAudit,{headers:{cookie:master}});
  assert.equal(badAudit.status,503);
  assert.equal((await badAudit.json()).rows,undefined);
  assert.equal(fs.readFileSync(path.join(dir,"investments.json"),"utf8"),"{ invalid");
});

test("automatic briefing distinguishes current, stale, failed and incomplete mailbox checkpoints",()=>{
  const now=new Date("2026-12-16T02:00:00Z");
  const health={enabled:true,configured:true,status:"idle",checkpointAt:"2026-12-16T01:45:00Z",lastCompletedAt:"2026-12-16T01:46:00Z",counts:{checked:3,processed:1,skipped:2,failed:0,proposalsCreated:1},lastError:"PRIVATE"};
  const current=formatAutomaticMonitorBrief(health,now);
  assert.match(current,/Checkpoint current within 45 minutes/);
  assert.match(current,/checked 3; processed 1; skipped 2; failed 0; proposals staged 1/);
  assert.match(current,/does not establish full portfolio reporting coverage/);
  assert.doesNotMatch(current,/PRIVATE/);
  assert.match(formatAutomaticMonitorBrief({...health,checkpointAt:"2026-12-16T00:30:00Z"},now),/Checkpoint stale/);
  assert.match(formatAutomaticMonitorBrief({...health,status:"error"},now),/Failed — attention required/);
  assert.match(formatAutomaticMonitorBrief({...health,backlogRemaining:true},now),/Catching up/);
  assert.doesNotMatch(formatAutomaticMonitorBrief({...health,lockActive:true},now),/Last finished run/);
  assert.match(formatAutomaticMonitorBrief({...health,checkpointAt:"2026-12-16T02:30:00Z"},now),/No confirmed current checkpoint/);
  assert.match(formatAutomaticMonitorBrief(null,now),/unavailable/);
});

test("briefing distinguishes current sender count from a previous run's scope count",()=>{
  const now=new Date("2026-12-16T02:00:00Z");
  const health={enabled:true,configured:true,status:"idle",checkpointAt:"2026-12-16T01:45:00Z",lastCompletedAt:"2026-12-16T01:46:00Z",configuredSenderCount:12,lastFinishedSenderCount:4,counts:{}};
  let text=formatAutomaticMonitorBrief(health,now);
  assert.match(text,/Configured exact senders: 12/);
  assert.match(text,/Last finished run sender count: 4/);
  assert.match(text,/Sender count changed since the last finished run/);
  assert.match(formatAutomaticMonitorBrief({...health,lastFinishedSenderCount:null},now),/Last finished run sender count unavailable/);
  assert.doesNotMatch(formatAutomaticMonitorBrief({...health,lastFinishedSenderCount:12},now),/Sender count changed/);
});

test("Preserved source briefing includes only bounded metadata, acknowledges limits, does not infer obligations",()=>{
  const result={partial:true,messages:[
    {subject:"Capital call (example)",receivedDateTime:"2026-12-12T12:00:00Z",attention:{kind:"funding-action"},graphMessageId:"private-id",sender:"private-sender@example.test",body:"private body"},
    {subject:"Quarterly newsletter\nAction required",receivedDateTime:"2026-12-14T12:00:00Z",attention:{kind:"portfolio-report"}},
    {subject:"Unrelated",attention:{kind:"unexpected"}}
  ]};
  const output=formatPreservedSourceBrief(result);
  assert.match(output,/Possible funding notice .*Capital call \(example\)/);
  assert.match(output,/Quarterly newsletter Action required/);
  assert.match(output,/Subject cues only/);
  assert.match(output,/bounded/);
  assert.doesNotMatch(output,/private-id|private-sender|private body|Unrelated/);
  assert.match(formatPreservedSourceBrief(null),/availability unknown/);
  assert.match(formatPreservedSourceBrief({messages:[]}),/No matching preserved skipped notices/);
});
