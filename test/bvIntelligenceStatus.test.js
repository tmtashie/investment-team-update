const test = require("node:test");
const assert = require("node:assert/strict");
const {buildBvIntelligenceStatus} = require("../public/aiUpdateSafety");
const {createManualEmailIntakeRunService} = require("../services/manualEmailIntakeRunService");

const config = {enabled:true,configured:true,allowedSendersConfigured:true,automaticMonitoring:{enabled:false,configured:false}};
test("command center distinguishes unknown from no history and manual from enabled monitoring",()=>{
  assert.equal(buildBvIntelligenceStatus(config).status,"Status not loaded");
  assert.equal(buildBvIntelligenceStatus(config,null).status,"No recorded intake");
  assert.equal(buildBvIntelligenceStatus(config,null).mode,"Manual intake only");
  assert.equal(buildBvIntelligenceStatus({},null).mode,"Status unavailable");
  assert.equal(buildBvIntelligenceStatus({...config,automaticMonitoring:{enabled:true,configured:false}}).mode,"Automatic monitoring needs attention");
  assert.equal(buildBvIntelligenceStatus({...config,automaticMonitoring:{enabled:true,configured:true}}).mode,"Automatic monitoring configured");
  assert.equal(buildBvIntelligenceStatus(config,null).scope,"Restricted sender scope");
});
test("single-source recovery is never labeled an inbox check",()=>{
  const a=buildBvIntelligenceStatus(config,{kind:"recovery",status:"completed",finishedAt:"2026-12-15T20:00:00Z",progress:{checked:1,processed:0,skipped:1,failed:0,proposalsCreated:0}});
  assert.equal(a.kind,"Single-source recovery");
  assert.equal(a.counts.checked,1);
  assert.equal(a.timestamp,"2026-12-15T20:00:00Z");
  assert.equal(a.counts.scannedMessages,null);
  assert.equal(a.scanLimitReached,false);
  const b=buildBvIntelligenceStatus(config,{kind:"inbox-check",status:"completed",progress:{checked:9,scannedMessages:1000,scanLimitReached:true}});
  assert.equal(b.kind,"Inbox check");
  assert.equal(b.scanLimitReached,true);
  assert.equal(b.counts.failed,null);
  assert.equal(buildBvIntelligenceStatus(config,{status:"interrupted"}).kind,"Previous intake");
  assert.equal(buildBvIntelligenceStatus(config,{status:"interrupted"}).status,"Interrupted");
});
test("run kind persists without the selected source ID or other user's run",async()=>{
  let persisted=[];
  const user={email:"editor@example.test"};
  const service=createManualEmailIntakeRunService({read:()=>persisted,write:v=>{persisted=structuredClone(v);},runCheck:async()=>({checked:1,skipped:1})});
  assert.equal(service.start(user,{recoveryGraphMessageId:"private-source-id"}).kind,"recovery");
  await new Promise(resolve=>setImmediate(resolve));
  assert.equal(service.get(user).kind,"recovery");
  assert.equal(service.get({email:"other@example.test"}),null);
  assert.doesNotMatch(JSON.stringify(persisted),/private-source-id/);
  assert.equal(service.start(user).kind,"inbox-check");
});
