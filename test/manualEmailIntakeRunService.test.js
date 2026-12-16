const test = require("node:test");
const assert = require("node:assert/strict");
const { createManualEmailIntakeRunService } = require("../services/manualEmailIntakeRunService");
const user = { email: "one@example.test" };
const other = { email: "two@example.test" };
const tick = () => new Promise(resolve => setImmediate(resolve));

test("manual run returns immediately, rejects overlap, reports progress and retains result", async () => {
  let records = [], calls = 0, finish;
  const service = createManualEmailIntakeRunService({
    read: () => records, write: value => { records = structuredClone(value); },
    runCheck: async ({onProgress}) => {
      calls++;
      onProgress({phase:"processing",totalMessages:2,completedMessages:1,checked:1,processed:1,proposalsCreated:1});
      return new Promise(resolve => { finish = resolve; });
    }
  });
  const started = service.start(user);
  assert.equal(started.status,"running");
  assert.equal(service.start(user).id,started.id);
  assert.throws(() => service.start(other), {statusCode:409});
  assert.equal(service.get(other),null);
  await tick();
  assert.equal(calls,1);
  assert.equal(service.get(user).progress.completedMessages,1);
  finish({checked:2,processed:1,skipped:1,failed:0,proposalsCreated:1,results:[]});
  await tick();
  assert.equal(service.get(user).status,"completed");
  assert.equal(service.get(user).progress.proposalsCreated,1);
  assert.equal(records[0].result,undefined);
  const restarted = createManualEmailIntakeRunService({read:()=>records,write:v=>{records=structuredClone(v);},runCheck:()=>{throw Error("unexpected");}});
  assert.equal(restarted.get(user).status,"completed");
  assert.equal(restarted.get(user).progress.proposalsCreated,1);
});

test("restart marks a running job interrupted instead of re-running it", () => {
  let records = [{id:"old",owner:user.email,status:"running",progress:{checked:1}}];
  const service = createManualEmailIntakeRunService({read:()=>records,write:v=>{records=structuredClone(v);},runCheck:()=>{throw Error("unexpected");}});
  assert.equal(service.get(user).status,"interrupted");
  assert.equal(records[0].status,"interrupted");
  assert.equal(service.get(other),null);
});
test("failed run preserves progress and does not fabricate completion", async () => {
  const service = createManualEmailIntakeRunService({read:()=>[],write:()=>{},runCheck:async({onProgress})=>{
    onProgress({phase:"processing",checked:1,proposalsCreated:1});
    throw new Error("internal detail");
  }});
  service.start(user); await tick();
  const run = service.get(user);
  assert.equal(run.status,"failed");
  assert.equal(run.progress.proposalsCreated,1);
  assert.doesNotMatch(run.error,/internal detail/);
});

test("browser reconnect polls without POST and refreshes proposals after completion", async () => {
  const fs = require("node:fs");
  const path = require("node:path");
  const vm = require("node:vm");
  const app = fs.readFileSync(path.join(__dirname, "../public/app.js"), "utf8");
  const block = app.slice(app.indexOf("function showManualIntakeRun("), app.indexOf('addListener(checkAiEmailIntakeButton, "click"'));
  const calls = [];
  let refreshes = 0;
  const context = {
    currentUser: user, manualIntakePolling:false, manualIntakeRunning:false,
    aiEmailIntakeConfig:{enabled:true,configured:true}, canEditWorkspace:()=>true,
    aiUpdateInboxMessage:{textContent:""}, renderAiEmailIntakeResult:()=>{}, syncAiEmailIntakeControls:()=>{},
    loadAiUpdateProposals:async()=>{refreshes++;}, loadUpdates:async()=>{},
    fetchJson:async(url,options)=>{
      calls.push(options?.method || "GET");
      return {run:{status:calls.length===1?"running":"completed",phase:"processing",progress:{totalMessages:2,completedMessages:calls.length,proposalsCreated:1}}};
    },
    setTimeout: callback=>callback()
  };
  vm.createContext(context); vm.runInContext(block,context);
  await context.monitorManualIntake();
  assert.deepEqual(calls,["GET","GET"]);
  assert.equal(refreshes,1);
  assert.equal(context.manualIntakeRunning,false);
  assert.match(context.aiUpdateInboxMessage.textContent,/check complete/);
});

test("one recovery runs in background and overlapping distinct requests are rejected", async () => {
  let captured, finish;
  const service=createManualEmailIntakeRunService({read:()=>[],write:()=>{},runCheck:({recoveryGraphMessageId})=>{
    captured=recoveryGraphMessageId; return new Promise(resolve=>{finish=resolve;});
  }});
  const started=service.start(user,{recoveryGraphMessageId:"preserved-source"});
  assert.equal(started.status,"running");
  assert.equal(service.start(user,{recoveryGraphMessageId:"preserved-source"}).id,started.id);
  assert.throws(()=>service.start(user,{recoveryGraphMessageId:"other-source"}),{statusCode:409});
  assert.throws(()=>service.start(user),{statusCode:409});
  await tick(); assert.equal(captured,"preserved-source");
  finish({checked:1,processed:1,proposalsCreated:1}); await tick();
  assert.equal(service.get(user).status,"completed");
});
test("Historical selection uses single-source recovery job and persists counts only",async()=>{
 let records=[],actual,finish;
 const service=createManualEmailIntakeRunService({read:()=>records,write:v=>{records=structuredClone(v)},runCheck:async opts=>{actual=opts;return new Promise(r=>{finish=r})}});
 const candidate={graphMessageId:"private-id",internetMessageId:"private-internet-id"};
 const started=service.start(user,{historicalCandidate:candidate,historicalRequestKey:"token"});
 assert.equal(started.kind,"recovery");
 assert.throws(()=>service.start(user,{historicalCandidate:candidate,historicalRequestKey:"different"}),{statusCode:409});
 assert.throws(()=>service.start(user),{statusCode:409});
 await tick();
 assert.deepEqual(actual.historicalCandidate,candidate);
 finish({checked:1,processed:1,failed:0,proposalsCreated:1,results:[]});
 await tick();
 assert.equal(service.get(user).progress.proposalsCreated,1);
 assert.ok(!JSON.stringify(records).includes("private-id"));
 assert.ok(!JSON.stringify(records).includes("token"));
});
