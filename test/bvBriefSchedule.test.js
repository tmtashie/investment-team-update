const test=require("node:test");
const assert=require("node:assert/strict");
const fs=require("node:fs");
const os=require("node:os");
const path=require("node:path");
const {createBvBriefSchedule,parseTime,monitorReadiness}=require("../services/bvBriefScheduleService");
const {createBvBriefDelivery}=require("../services/bvBriefDeliveryService");
const {reportCalendarDate}=require("../public/aiUpdateSafety");
const user={email:"master@example.test",role:"master-editor"};
function fixture(t) {
  const root=fs.mkdtempSync(path.join(os.tmpdir(),"bv-schedule-"));
  t.after(()=>fs.rmSync(root,{recursive:true,force:true}));
  let clock=new Date("2026-12-16T13:00:00Z"); // 7 AM Central standard time
  const config={enabled:false,time:"07:00",recipient:user.email,approvedRecipient:user.email,user,pilotEnabled:true,mailConfigured:true};
  let calls=0;
  let provider=async()=>({sent:true,id:"fake"});
  const options={directory:path.join(root,"delivery"),config:()=>({enabled:config.pilotEnabled,individualMaster:true,recipient:config.recipient,mailConfigured:config.mailConfigured}),
    now:()=>clock,snapshot:()=>({brief:{day:reportCalendarDate(clock.toISOString()),ready:true},text:"Fictional INTERNAL brief"}),
    send:async()=>{calls++;return provider();}};
  const delivery=createBvBriefDelivery(options);
  let healthOverrides={};
  const getMonitorHealth=()=>({enabled:true,configured:true,status:"idle",counts:{failed:0},checkpointAt:clock.toISOString(),lastCompletedAt:clock.toISOString(),...healthOverrides});
  const auditFile=path.join(root,"schedule-outcome.json");
  const schedulerOptions={config:()=>config,delivery,now:()=>clock,getMonitorHealth,auditFile};
  return {config,delivery,options,schedulerOptions,auditFile,scheduler:createBvBriefSchedule(schedulerOptions),calls:()=>calls,
    advance:value=>clock=new Date(value),provider:value=>provider=value,health:value=>healthOverrides=value};
}
test("requires explicit schedule enablement, matching approved mailbox, master role and valid time",async t=>{
  const f=fixture(t);
  assert.equal(await f.scheduler.tick(),"disabled");
  f.config.enabled=true;
  f.config.approvedRecipient="wrong@example.test";
  assert.equal(await f.scheduler.tick(),"disabled");
  f.config.approvedRecipient=user.email;
  f.config.user={...user,role:"editor"};
  assert.equal(await f.scheduler.tick(),"disabled");
  f.config.user=user;
  f.config.pilotEnabled=false;
  assert.equal(await f.scheduler.tick(),"disabled");
  f.config.pilotEnabled=true;
  f.config.time="7:00";
  assert.equal(await f.scheduler.tick(),"disabled");
  assert.equal(parseTime("23:46"),null);
  assert.equal(f.calls(),0);
});
test("Central time window respects seasonal offset, no catch-up, once a day across restarts",async t=>{
  const f=fixture(t);
  f.config.enabled=true;
  f.advance("2026-12-16T12:59:00Z");
  assert.equal(await f.scheduler.tick(),"outside-window");
  f.advance("2026-12-16T13:15:00Z");
  assert.equal(await f.scheduler.tick(),"outside-window");
  f.advance("2026-12-17T13:00:00Z");
  assert.equal(await f.scheduler.tick(),"accepted");
  assert.equal(f.calls(),1);
  assert.equal(f.scheduler.status().lastOutcome.outcome,"accepted");
  const restarted=createBvBriefSchedule({...f.schedulerOptions,delivery:createBvBriefDelivery(f.options)});
  assert.equal(await restarted.tick(),"already-accepted");
  assert.equal(f.calls(),1);
  f.advance("2027-07-01T12:03:00Z"); // 7:03 AM Central daylight time
  assert.equal(await restarted.tick(),"accepted");
  assert.equal(f.calls(),2);
});
test("manual and scheduled attempts share reservation and uncertain result blocks retry",async t=>{
  const f=fixture(t);
  f.config.enabled=true;
  const p=f.delivery.preview(user);
  await f.delivery.deliver(user,p.fingerprint);
  assert.equal(await f.scheduler.tick(),"already-accepted");
  assert.equal(f.calls(),1);
  f.advance("2026-12-17T13:02:00Z");
  f.provider(async()=>{throw Error("timeout")});
  assert.equal(await f.scheduler.tick(),"check-status");
  assert.equal(await f.scheduler.tick(),"reserved-or-uncertain");
  assert.equal(f.calls(),2);
});
test("overlapping scheduler ticks do not initiate additional attempts",async t=>{
  const f=fixture(t);f.config.enabled=true;
  let finish;f.provider(()=>new Promise(resolve=>{finish=resolve}));
  const pending=f.scheduler.tick();
  assert.equal(await f.scheduler.tick(),"busy");
  finish({sent:true,id:"fake"});
  assert.equal(await pending,"accepted");
  assert.equal(f.calls(),1);
});

test("automatic delivery waits for a healthy checkpoint without reserving or sending",async t=>{
  const f=fixture(t); f.config.enabled=true;
  for(const [health,expected] of [
    [{enabled:false},"monitor-unavailable"],
    [{configured:false},"monitor-unavailable"],
    [{lockActive:true},"monitor-running"],
    [{status:"running"},"monitor-running"],
    [{status:"error"},"monitor-failed-or-unconfirmed"],
    [{counts:{failed:1}},"monitor-failed-or-unconfirmed"],
    [{counts:{failed:null}},"monitor-failed-or-unconfirmed"],
    [{backlogRemaining:true},"monitor-backlog"],
    [{status:"catching-up"},"monitor-backlog"],
    [{status:"unknown"},"monitor-unavailable"],
    [{checkpointAt:"2026-12-16T12:14:00Z"},"monitor-stale-or-unconfirmed"],
    [{checkpointAt:"2026-12-16T13:01:00Z"},"monitor-stale-or-unconfirmed"],
    [{lastCompletedAt:""},"monitor-stale-or-unconfirmed"]
  ]) {
    f.health(health);
    assert.equal(f.scheduler.status().monitorReadiness,expected);
    assert.equal(await f.scheduler.tick(),"monitor-not-ready");
    assert.equal(f.delivery.preview(user).deliveryStatus,"not-attempted");
    assert.equal(f.calls(),0);
  }
  f.health({});
  f.advance("2026-12-16T13:10:00Z");
  assert.equal(await f.scheduler.tick(),"accepted");
  assert.equal(f.calls(),1);
});
test("monitor readiness exceptions or absent health fail closed; manual delivery is unchanged",async t=>{
  const f=fixture(t); f.config.enabled=true;
  const missing=createBvBriefSchedule({...f.schedulerOptions,getMonitorHealth:undefined});
  const broken=createBvBriefSchedule({...f.schedulerOptions,getMonitorHealth:()=>{throw Error("private");}});
  assert.equal(await missing.tick(),"monitor-not-ready");
  assert.equal(await broken.tick(),"monitor-not-ready");
  assert.equal(f.calls(),0);
  await f.delivery.deliver(user,f.delivery.preview(user).fingerprint);
  assert.equal(f.calls(),1);
});
test("missed readiness window cannot lead to late automatic delivery",async t=>{
  const f=fixture(t); f.config.enabled=true; f.health({status:"error"});
  assert.equal(await f.scheduler.tick(),"monitor-not-ready");
  f.advance("2026-12-16T13:15:00Z"); f.health({});
  assert.equal(await f.scheduler.tick(),"outside-window");
  assert.equal(f.calls(),0);
  assert.equal(f.delivery.preview(user).deliveryStatus,"not-attempted");
});
test("45-minute readiness limit is inclusive and excludes invalid dates",()=>{
  const date=new Date("2026-12-16T13:00:00Z"), at="2026-12-16T12:15:00Z";
  const health={enabled:true,configured:true,status:"idle",checkpointAt:at,lastCompletedAt:at,counts:{failed:0}};
  assert.equal(monitorReadiness(health,date),"ready");
  assert.equal(monitorReadiness(health,new Date(date.getTime()+1)),"monitor-stale-or-unconfirmed");
  assert.equal(monitorReadiness({...health,lastCompletedAt:"not-a-date"},date),"monitor-stale-or-unconfirmed");
});

test("scheduled outcome and safe readiness reason survive a restart",async t=>{
  const f=fixture(t); f.config.enabled=true; f.health({status:"error"});
  assert.equal(await f.scheduler.tick(),"monitor-not-ready");
  const restarted=createBvBriefSchedule(f.schedulerOptions);
  assert.deepEqual(restarted.status().lastOutcome,{day:"2026-12-16",outcome:"monitor-not-ready",at:"2026-12-16T13:00:00.000Z",monitorReadiness:"monitor-failed-or-unconfirmed"});
  assert.equal(f.calls(),0);
  f.health({});
  f.advance("2026-12-16T13:05:00Z");
  assert.equal(await restarted.tick(),"accepted");
  const again=createBvBriefSchedule(f.schedulerOptions);
  assert.equal(again.status().lastOutcome.outcome,"accepted");
  assert.equal(await again.tick(),"already-accepted");
  assert.equal(f.calls(),1);
});
test("audit data is read-only on status and sanitizes invalid or extra fields",t=>{
  const f=fixture(t);
  assert.equal(f.scheduler.status().lastOutcome,null);
  assert.equal(fs.existsSync(f.auditFile),false);
  fs.writeFileSync(f.auditFile,"{ malformed");
  assert.equal(f.scheduler.status().lastOutcome,null);
  fs.writeFileSync(f.auditFile,JSON.stringify({day:"2026-12-16",at:"2026-12-16T13:00:00Z",outcome:"unknown",secret:"PRIVATE"}));
  assert.equal(f.scheduler.status().lastOutcome,null);
  fs.writeFileSync(f.auditFile,JSON.stringify({day:"2026-12-16",at:"2026-12-16T13:00:00Z",outcome:"monitor-not-ready",monitorReadiness:"PRIVATE",secret:"PRIVATE"}));
  assert.deepEqual(f.scheduler.status().lastOutcome,{day:"2026-12-16",at:"2026-12-16T13:00:00.000Z",outcome:"monitor-not-ready"});
});
test("audit write failure does not initiate another send or alter durable delivery protection",async t=>{
  const f=fixture(t); f.config.enabled=true; let failures=0;
  const broken=createBvBriefSchedule({...f.schedulerOptions,auditFile:path.join(f.auditFile,"missing","outcome.json"),onAuditError:()=>failures++});
  assert.equal(await broken.tick(),"accepted");
  assert.equal(failures,1);
  const restarted=createBvBriefSchedule(f.schedulerOptions);
  assert.equal(await restarted.tick(),"already-accepted");
  assert.equal(f.calls(),1);
});
