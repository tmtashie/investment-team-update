"use strict";
const test=require("node:test"), assert=require("node:assert/strict"), fs=require("node:fs"), vm=require("node:vm");
const safety=require("../public/aiUpdateSafety");
const {businessInboxHistoryPlan:plan,businessInboxHistoryRow:row,businessInboxHistoryProgress:progress}=safety;
const response=(day,{partial=false,scanned=2,sourceReview="no-recorded-source-proposal"}={})=>({
  window:{fromDate:day,throughDate:day},partial,scanned,pages:partial?4:1,distinctMessages:scanned,duplicateCount:0,matched:1,
  rows:[{subject:"Private source",sender:"example@example.test",body:"not retained"}],
  opportunityRows:[{subject:"Private deal",sender:"example@example.test",sourceReview,id:"not retained"}],
  opportunityCounts:{total:1,unreviewed:sourceReview==="no-recorded-source-proposal"?1:0,priorSource:sourceReview==="prior-source"?1:0,repeated:sourceReview==="repeated-in-preview"?1:0}
});
test("90-day all-sender plan is contiguous, newest first, and excludes unfinished today",()=>{
  const p=plan("2026-12-23");
  assert.equal(p.fromDate,"2026-09-24");assert.equal(p.throughDate,"2026-12-22");
  assert.equal(new Set(p.days).size,90);
  assert.equal(p.days[0],"2026-12-22");assert.equal(p.days.at(-1),"2026-09-24");
  assert.ok(p.days.every((d,i)=>i===0||Date.parse(p.days[i-1])-Date.parse(d)===86400000));
  assert.equal(plan("2026-02-30"),null);assert.equal(plan("invalid"),null);
});
test("one day result validated; deliberately retain only counts, not source content",()=>{
  const date="2026-12-22", r=row(response(date),date);
  assert.deepEqual(r,{day:date,partial:false,scanned:2,matched:1,cues:1,unrecorded:1,prior:0,repeated:0});
  assert.doesNotMatch(JSON.stringify(r),/Private|example|body|sender|id/);
  for(const bad of [
    {...response(date),window:{fromDate:date,throughDate:"2026-12-23"}},
    {...response(date),scanned:101},
    {...response(date),matched:3},
    {...response(date),duplicateCount:1},
    {...response(date),opportunityCounts:{total:1,unreviewed:0,priorSource:1,repeated:0}},
    {...response(date),opportunityRows:[{sourceReview:"unknown"}]},
    {...response(date),partial:"false"}
  ])assert.equal(row(bad,date),null);
  assert.equal(row(response("2026-12-21"),date),null);
});
test("partial dates remain unresolved; exact repeat never inflates totals or replaces finished day with partial",()=>{
  const p=plan("2026-12-23"),a=row(response(p.days[0]),p.days[0]);
  const b=row(response(p.days[1],{partial:true,scanned:100,sourceReview:"prior-source"}),p.days[1]);
  const c=row(response(p.days[0],{partial:true,scanned:100}),p.days[0]);
  const s=progress(p,[a,b,a,c]);
  assert.equal(s.finished,1);assert.equal(s.partial,1);assert.equal(s.unscanned,88);
  assert.equal(s.scanned,102);assert.equal(s.cues,2);assert.equal(s.unrecorded,1);
  assert.deepEqual(s.nextDays,p.days.slice(2,9));
  const done=progress(p,[...p.days.map(d=>row(response(d),d)),b]);
  assert.equal(done.finished,90);assert.equal(done.partial,0);assert.equal(done.nextDays.length,0);
  assert.equal(progress(p,[{...a,day:"2026-12-23"}]),null);
});
function fixture(fetcher) {
  const create=()=>({children:[],isConnected:true,disabled:false,append(...v){this.children.push(...v)},replaceChildren(){this.children=[]},setAttribute(){}});
  const parent=create(),from=create(),through=create(),previewButton=create(),panelOutput=create();
  let authorized=true;
  const calls=[];
  const ctx={document:{createElement:create},URLSearchParams,getAiUpdateSafety:()=>safety,fetchJson:async url=>{
    const p=new URL(url,"https://app.example.test");assert.equal(p.pathname,"/api/bv-intelligence/portfolio-correspondence-preview");
    const date=p.searchParams.get("from");assert.equal(date,p.searchParams.get("through"));calls.push(date);return fetcher(date,calls.length);
  },parent,from,through,previewButton,panelOutput,current:()=>authorized};
  const app=fs.readFileSync(require.resolve("../public/app.js"),"utf8");
  const source=app.slice(app.indexOf("function mountBvInboxHistoryReview"),app.indexOf("function mountBvPortfolioCorrespondencePreview"));
  vm.runInNewContext(source+';var history=mountBvInboxHistoryReview(parent,"2026-12-23",{current,from,through,previewButton,panelOutput});',ctx);
  const section=parent.children[0],controls=section.children[2],status=section.children[3];
  return {get run(){return controls.children[0]},get stop(){return controls.children[1]},status,calls,history:ctx.history,previewButton,from,through,logout(){authorized=false}};
}
test("one click scans seven days sequentially, resumes from next day and prevents concurrent manual requests",async()=>{
  let active=0,max=0;const f=fixture(async date=>{active++;max=Math.max(max,active);await Promise.resolve();active--;return response(date)});
  const first=f.run.onclick();assert.equal(f.previewButton.disabled,true);assert.equal(f.run.disabled,true);
  await f.run.onclick();await first;
  assert.equal(max,1);assert.equal(f.calls.length,7);assert.equal(f.previewButton.disabled,false);
  assert.match(f.status.textContent,/7 of 90 dates finished/);
  await f.run.onclick();assert.equal(f.calls.length,14);assert.equal(new Set(f.calls).size,14);
  assert.match(f.status.textContent,/14 of 90 dates finished/);
  f.previewButton.disabled=true;f.history.setManualBusy();assert.equal(f.run.disabled,true);await f.run.onclick();assert.equal(f.calls.length,14);
});
test("network or coordination failure pauses same date without marking complete; resume retries it",async()=>{
  const f=fixture(async(date,i)=>{if(i===2)throw Error("busy");return response(date)});
  await f.run.onclick();assert.equal(f.calls.length,2);assert.match(f.status.textContent,/1 of 90 dates finished/);assert.match(f.status.textContent,/Paused on 2026-12-21/);
  await f.run.onclick();assert.equal(f.calls[2],f.calls[1]);assert.match(f.status.textContent,/8 of 90 dates finished/);
});
test("stop waits for the in-flight date; stale account prevents additional requests and result rendering",async()=>{
  let release;const f=fixture(date=>new Promise(resolve=>{release=()=>resolve(response(date))}));
  const p=f.run.onclick();f.stop.onclick();release();await p;assert.equal(f.calls.length,1);assert.match(f.status.textContent,/Stopped after/);
  let complete;const g=fixture(date=>new Promise(resolve=>{complete=()=>resolve(response(date))}));
  const q=g.run.onclick();g.logout();complete();await q;assert.equal(g.calls.length,1);assert.doesNotMatch(g.status.textContent,/1 of 90 dates finished/);
});
test("manual preview records only prior single-day windows; no writes or persistence APIs in new UI",()=>{
  const f=fixture(()=>assert.fail("Manual recording does not fetch"));
  assert.equal(f.history.record(response("2026-12-23")),false);assert.equal(f.history.record(response("2026-12-01")),true);
  assert.match(f.status.textContent,/1 of 90 dates finished/);assert.equal(f.calls.length,0);
  const app=fs.readFileSync(require.resolve("../public/app.js"),"utf8");
  const source=app.slice(app.indexOf("function mountBvInboxHistoryReview"),app.indexOf("function mountBvPortfolioCorrespondencePreview"));
  assert.doesNotMatch(source,/localStorage|sessionStorage|innerHTML|POST|saveProposal|applyApproved|sendEmail/);
});
