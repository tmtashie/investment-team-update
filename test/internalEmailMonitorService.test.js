const test = require("node:test");
const assert = require("node:assert/strict");
const { createIntakeCoordinator, createInternalEmailMonitor, INTERVAL_MS } = require("../services/internalEmailMonitorService");
const { createManualEmailIntakeRunService } = require("../services/manualEmailIntakeRunService");
const user = { email: "monitor@example.test", role: "master-editor" };
const settings = {enabled:true,autoEnabled:true,intakeEnabled:true,graphConfigured:true,allowedSendersConfigured:true,user};
const next = () => new Promise(resolve => setImmediate(resolve));
function harness(config = settings, poll = async () => ({status:"completed"})) {
  const coordinator = createIntakeCoordinator(), outcomes=[];
  const monitor = createInternalEmailMonitor({config:()=>config,coordinator,poll,onOutcome:o=>outcomes.push(o)});
  return {coordinator,monitor,outcomes};
}
test("internal monitoring requires both opt-ins, configured Graph, sender allowlist and individual master", async () => {
  for (const change of [{enabled:false},{autoEnabled:false},{intakeEnabled:false},{graphConfigured:false},{allowedSendersConfigured:false},{user:null},{user:{...user,role:"editor"}}]) {
    const {monitor}=harness({...settings,...change},()=>{throw new Error("must not poll")});
    assert.equal(await monitor.tick(),"disabled");
  }
});
test("monitor delegates only to existing polling service with configured user", async () => {
  let calls=0;
  const {monitor,outcomes}=harness(settings,async options=>{calls++;assert.deepEqual(options,{user});return {status:"completed"};});
  assert.deepEqual(monitor.status(),{enabled:true,configured:true,intervalMinutes:15});
  assert.equal(INTERVAL_MS,900000);
  assert.equal(await monitor.tick(),"completed");
  assert.equal(calls,1);assert.deepEqual(outcomes,["completed"]);
});
test("scheduled, manual and reanalysis operations reject concurrent runs and release after completion", async () => {
  let finish;
  const {monitor,coordinator}=harness(settings,()=>new Promise(resolve=>{finish=resolve;}));
  const manual=createManualEmailIntakeRunService({read:()=>[],write:()=>{},acquireIntake:coordinator.acquire,runCheck:async()=>({})});
  const scheduled=monitor.tick();
  assert.equal(await monitor.tick(),"busy");
  assert.throws(()=>manual.start(user),{statusCode:409});
  await assert.rejects(coordinator.run(async()=>{}),{statusCode:409});
  finish({status:"completed"});await scheduled;
  assert.equal(manual.start(user).status,"running");
  assert.equal(await monitor.tick(),"busy");
  await next();
  assert.equal(manual.get(user).status,"completed");
  assert.equal(coordinator.isBusy(),false);
});
test("manual reservation releases if persistent status write fails", () => {
  const {coordinator}=harness();
  const manual=createManualEmailIntakeRunService({read:()=>[],write:()=>{throw Error("disk unavailable")},acquireIntake:coordinator.acquire,runCheck:async()=>({})});
  assert.throws(()=>manual.start(user),/disk unavailable/);
  assert.equal(coordinator.isBusy(),false);
});
test("failure is reported without provider error content and coordinator is released", async () => {
  const {monitor,coordinator,outcomes}=harness(settings,async()=>{throw Error("private content");});
  assert.equal(await monitor.tick(),"error");
  assert.deepEqual(outcomes,["error"]);assert.equal(coordinator.isBusy(),false);
  await assert.rejects(coordinator.run(async()=>{throw Error("test")}),/test/);
  assert.equal(coordinator.isBusy(),false);
});
test("persisted poller locked, deferred, and catching-up states are not treated as completion", async()=>{
  for(const status of ["locked","deferred","catching-up"]){
    const {monitor,outcomes}=harness(settings,async()=>({status}));
    assert.equal(await monitor.tick(),status);assert.deepEqual(outcomes,[status]);
  }
});

test("monitor health uses persistent state, omits private data, and does not invent counts", () => {
  const {summarizeMonitorHealth}=require("../services/internalEmailMonitorService");
  const result=summarizeMonitorHealth({state:{status:"catching-up",lastCompletedAt:"2026-12-16T01:00:00Z",lastResult:{checked:4,processed:2,skipped:2,failed:0,proposalsCreated:2,source:"PRIVATE"},lastError:"PRIVATE",continuationCursor:"PRIVATE",backlogRemaining:true},lock:{active:false}}, {enabled:true,configured:true});
  assert.equal(result.status,"catching-up");
  assert.equal(result.counts.checked,4);
  assert.equal(result.backlogRemaining,true);
  assert.equal(JSON.stringify(result).includes("PRIVATE"),false);
  const fresh=summarizeMonitorHealth({state:{status:"idle",lastResult:{checked:0}}},{enabled:false,configured:false});
  assert.equal(fresh.counts.checked,null);
  assert.equal(fresh.lastCompletedAt,"");
});
test("automatic log reports bounded aggregate counts and excludes provider details", async()=>{
  const {createInternalEmailMonitor,createIntakeCoordinator}=require("../services/internalEmailMonitorService");
  const logs=[];
  const monitor=createInternalEmailMonitor({config:()=>settings,coordinator:createIntakeCoordinator(),poll:async()=>({status:"completed",pagesProcessed:1,senderScopeCount:12,counts:{checked:5,processed:2,skipped:3,failed:0,proposalsCreated:1},runId:"PRIVATE",error:"PRIVATE"}),onOutcome:(outcome,log)=>logs.push(log)});
  assert.equal(await monitor.tick(),"completed");
  assert.deepEqual(logs,[{outcome:"completed",pages:1,senderScopeCount:12,counts:{checked:5,processed:2,skipped:3,failed:0,proposalsCreated:1},backlogRemaining:false}]);
});

test("scope count never exposes sender identities and does not fill in historical scope",()=>{
  const {summarizeMonitorHealth,monitorRunLog}=require("../services/internalEmailMonitorService");
  const polling={config:{configuredSenderCount:12,privateSenders:"PRIVATE"},state:{status:"idle",lastCompletedAt:"2026-12-16T01:00:00Z",lastFinishedSenderCount:4,rawSenders:"PRIVATE"}};
  const health=summarizeMonitorHealth(polling,{enabled:true,configured:true});
  assert.equal(health.configuredSenderCount,12);assert.equal(health.lastFinishedSenderCount,4);
  assert.doesNotMatch(JSON.stringify(health),/PRIVATE/);
  assert.equal(summarizeMonitorHealth({...polling,state:{status:"idle",lastCompletedAt:"2026-12-16T01:00:00Z"}},{enabled:true,configured:true}).lastFinishedSenderCount,null);
  assert.equal(monitorRunLog("deferred",{senderScopeCount:12}).senderScopeCount,null);
  assert.equal(monitorRunLog("completed",{senderScopeCount:12}).senderScopeCount,12);
  assert.equal(monitorRunLog("completed",{senderScopeCount:"12"}).senderScopeCount,null);
});

test("error-only monitor logs safely identify the failure stage, retry, and completed pages", () => {
  const { monitorRunLog, summarizeMonitorHealth } = require("../services/internalEmailMonitorService");
  const failedAt = "2026-12-24T01:30:00.000Z";
  const nextRetryAt = "2026-12-24T01:31:00.000Z";
  const log = monitorRunLog("error", { failureStage: "read-page", failedAt, nextRetryAt, pagesProcessed: 1, error: "PRIVATE", continuationCursor: "PRIVATE" });
  assert.equal(log.failureStage, "read-page");
  assert.equal(log.failedAt, failedAt);
  assert.equal(log.nextRetryAt, nextRetryAt);
  assert.equal(log.pages, 1);
  assert.doesNotMatch(JSON.stringify(log), /PRIVATE/);
  const invalid = monitorRunLog("error", { failureStage: "PRIVATE", failedAt: "PRIVATE", nextRetryAt: "PRIVATE" });
  assert.equal(invalid.failureStage, "poller");
  assert.equal(invalid.failedAt, "");
  assert.equal(invalid.nextRetryAt, "");
  const recovered = summarizeMonitorHealth({ state: { status: "idle", lastFailureAt: failedAt, lastFailureStage: "read-page", lastError: "PRIVATE" } }, {});
  assert.equal(recovered.status, "idle");
  assert.equal(recovered.lastFailureAt, failedAt);
  assert.equal(recovered.lastFailureStage, "read-page");
  assert.doesNotMatch(JSON.stringify(recovered), /PRIVATE/);
});
