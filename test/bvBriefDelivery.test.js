const test=require("node:test");
const assert=require("node:assert/strict");
const fs=require("node:fs");
const os=require("node:os");
const path=require("node:path");
const {createBvBriefDelivery}=require("../services/bvBriefDeliveryService");
const {reportCalendarDate}=require("../public/aiUpdateSafety");
const user={email:"master@example.test",role:"master-editor"};
function fixture(t) {
  const root=fs.mkdtempSync(path.join(os.tmpdir(),"bv-delivery-"));
  t.after(()=>fs.rmSync(root,{recursive:true,force:true}));
  const settings={recipient:user.email,enabled:true,individualMaster:true,mailConfigured:true};
  let clock=new Date("2026-12-16T05:59:00Z");
  let text="Internal preview. No email has been sent. Confidential example.";
  let calls=[];
  let provider=async()=>({sent:true,id:"synthetic-acceptance"});
  const options={directory:path.join(root,"status"),config:()=>settings,
    now:()=>clock,snapshot:()=>({brief:{day:reportCalendarDate(clock.toISOString()),ready:true},text}),
    send:async(summary,recipients)=>{calls.push({summary,recipients});return provider();}};
  return {root,options,settings,calls,service:createBvBriefDelivery(options),
    changeText:value=>text=value,changeProvider:value=>provider=value,advance:value=>clock=new Date(value)};
}
test("disabled or wrong recipient/account cannot preview confidential content or send",async t=>{
  const f=fixture(t); f.settings.enabled=false;
  assert.deepEqual(f.service.preview(user),{day:"2026-12-15",enabled:false,configured:true,available:false,deliveryStatus:"not-attempted"});
  await assert.rejects(f.service.deliver(user,"x"),{statusCode:403});
  f.settings.enabled=true;
  for(const wrong of [{...user,email:"other@example.test"},{...user,role:"editor"}]){
    assert.equal(f.service.preview(wrong).text,undefined);
    await assert.rejects(f.service.deliver(wrong,"x"),{statusCode:403});
  }
  f.settings.individualMaster=false;
  await assert.rejects(f.service.deliver(user,"x"),{statusCode:403});
  assert.equal(f.calls.length,0);
  assert.equal(fs.existsSync(f.options.directory),false);
});
test("exact preview, stale rejection, once per day, concurrent requests and restart",async t=>{
  const f=fixture(t);
  const first=f.service.preview(user);
  assert.equal(first.day,"2026-12-15");
  assert.equal(first.recipient,user.email);
  assert.doesNotMatch(first.text,/No email has been sent/);
  f.changeText("Changed content");
  await assert.rejects(f.service.deliver(user,first.fingerprint),{statusCode:409});
  assert.equal(f.calls.length,0);
  const reviewed=f.service.preview(user);
  let finish;
  f.changeProvider(()=>new Promise(resolve=>{finish=resolve}));
  const pending=f.service.deliver(user,reviewed.fingerprint);
  assert.equal(f.calls.length,1);
  assert.deepEqual(f.calls[0],{summary:{subject:reviewed.subject,text:reviewed.text},recipients:[user.email]});
  await assert.rejects(f.service.deliver(user,reviewed.fingerprint),{statusCode:409});
  let restarted=createBvBriefDelivery(f.options);
  assert.equal(restarted.preview(user).deliveryStatus,"reserved-or-uncertain");
  await assert.rejects(restarted.deliver(user,reviewed.fingerprint),{statusCode:409});
  finish({sent:true,id:"synthetic-acceptance"});
  assert.deepEqual(await pending,{day:"2026-12-15",deliveryStatus:"accepted"});
  assert.equal(restarted.preview(user).deliveryStatus,"accepted");
  assert.equal(f.calls.length,1);
  f.advance("2026-12-16T06:01:00Z");
  assert.equal(restarted.preview(user).day,"2026-12-16");
  assert.equal(restarted.preview(user).available,true);
});
test("failed or ambiguous provider result cannot be retried on the same day",async t=>{
  const f=fixture(t); f.changeProvider(async()=>{throw Error("simulated timeout")});
  const preview=f.service.preview(user);
  await assert.rejects(f.service.deliver(user,preview.fingerprint),{statusCode:503});
  const restarted=createBvBriefDelivery(f.options);
  assert.equal(restarted.preview(user).deliveryStatus,"reserved-or-uncertain");
  await assert.rejects(restarted.deliver(user,preview.fingerprint),{statusCode:409});
  assert.equal(f.calls.length,1);
});
test("malformed saved reservation blocks delivery",async t=>{
  const f=fixture(t);
  fs.mkdirSync(f.options.directory);
  fs.writeFileSync(path.join(f.options.directory,"2026-12-15.json"),"null");
  const preview=f.service.preview(user);
  assert.equal(preview.available,false);
  await assert.rejects(f.service.deliver(user,preview.fingerprint),{statusCode:409});
  assert.equal(f.calls.length,0);
});
