"use strict";
const test=require("node:test"),assert=require("node:assert/strict");
const safety=require("../public/aiUpdateSafety");
const {historicalWindowRow:row,historicalWindowSummary:summary,formatHistoricalWindowSummary:format,historicalRecoveryWindowPlan:plan}=safety;
const make=(fromDate,throughDate,partial=false,n=1)=>({source:"historical-metadata-only",
  window:{fromDate,throughDate},configuredSenderCount:33,scannedMessages:50,pagesScanned:1,
  scanLimitReached:partial,messages:Array.from({length:n},()=>({subject:"Private original",sender:"a@example.test",recoveryToken:"secret-token",body:"private figures"}))});
test("only bounded successful scan metadata enters the window inventory",()=>{
  const input=make("2026-10-01","2026-10-30");
  assert.deepEqual(Object.keys(row(input)).sort(),["candidates","from","fromDate","pages","partial","scanned","senderCount","through","throughDate"].sort());
  for(const invalid of [{...input,source:"other"},{...input,scanLimitReached:undefined},{...input,scannedMessages:0},
    {...input,pagesScanned:-1},{...input,configuredSenderCount:"33"},make("2026-02-30","2026-03-01"),make("2026-10-01","2026-10-31"),make("2026-10-02","2026-10-01")])
    assert.equal(row(invalid),null);
  assert.ok(row(make("2026-12-31","2026-12-31",false,0)));
});
test("exact ranges replace prior scans; overlap is counted only once and partial-only days remain distinct",()=>{
  const a=row(make("2026-10-01","2026-10-07")),b=row(make("2026-10-04","2026-10-10",true,3)),
    c=row(make("2026-10-01","2026-10-07",false,0)),d=row(make("2026-10-11","2026-10-15",false,0));
  const x=summary([a,b,c,d]);
  assert.equal(x.windows.length,3);assert.equal(x.finished,2);assert.equal(x.partial,1);
  assert.equal(x.finishedDays,12);assert.equal(x.partialOnlyDays,3);assert.equal(x.zeroCandidates,2);
  assert.equal(x.windows.find(x=>x.fromDate==="2026-10-01").candidates,0);
  const text=format([a,b,c,d]);
  assert.match(text,/3 distinct date ranges; 2 bounded scans finished; 1 partial scans/);
  assert.match(text,/12 distinct calendar days.*3 partial-only calendar days/);
  assert.match(text,/PARTIAL — narrow and rescan/);assert.match(text,/do not establish complete email or portfolio coverage/);
  for(const privateValue of ["Private original","a@example.test","secret-token","private figures"])assert.ok(!text.includes(privateValue));
});
test("latest partial rescan does not retain earlier finished status or mislabel zero candidates",()=>{
  const a=row(make("2026-10-01","2026-10-07",false,0)),b=row(make("2026-10-01","2026-10-07",true,0));
  const x=summary([a,b]);assert.equal(x.finishedDays,0);assert.equal(x.partialOnlyDays,7);assert.equal(x.zeroCandidates,0);
});
test("session review panel accepts only the current master editor and provides visible safe summary without clipboard",()=>{
  const app=require("node:fs").readFileSync(require.resolve("../public/app.js"),"utf8");
  const node=()=>({isConnected:true,children:[],style:{},append(...x){this.children.push(...x);},replaceChildren(){this.children=[];},setAttribute(){}});
  let view,master=true;const user={email:"editor"};
  require("node:vm").runInNewContext(app.slice(app.indexOf("function mountHistoricalWindowReview("),app.indexOf("function resetBvHistoricalPreview("))+";mountHistoricalWindowReview(host)",{
    document:{createElement:node},host:{append(el){view=el}},currentUser:user,isMasterEditor:()=>master,getAiUpdateSafety:()=>safety,navigator:{},bvHistoricalThrough:{max:"",min:""}});
  assert.equal(view.hidden,true);
  view.recordWindow(make("2026-10-01","2026-10-07",false,0));
  const render=()=>view.children.map(x=>x.textContent).join("\n");
  assert.match(render(),/1 ranges • 1 finished • 0 partial/);
  assert.match(render(),/zero eligible candidates/);
  assert.ok(view.children.find(x=>x.textContent==="Copy date-window summary").disabled);
  master=false;view.recordWindow(make("2026-11-01","2026-11-02"));
  master=true;user.email="other";view.recordWindow(make("2026-11-03","2026-11-04"));
  assert.ok(!render().includes("2026-11"));
  user.email="editor";view.isConnected=false;view.recordWindow(make("2026-11-05","2026-11-06"));
  assert.ok(!render().includes("2026-11"));
});

test("planner partitions the target and recommends narrow unresolved partials first",()=>{
 const records=[row(make("2026-12-01","2026-12-07")),row(make("2026-12-04","2026-12-12",true)),row(make("2026-12-10","2026-12-10",true)),row(make("2026-12-14","2026-12-17"))];
 const p=plan(records,"2026-12-01","2026-12-20","2026-12-20",33);
 assert.equal(p.targetDays,20);assert.deepEqual(p.days,{finished:11,partial:4,unscanned:4,limited:1});
 assert.deepEqual(p.limitedDates,["2026-12-10"]);
 assert.deepEqual(p.suggestions,[{fromDate:"2026-12-11",throughDate:"2026-12-12",kind:"partial"},{fromDate:"2026-12-08",throughDate:"2026-12-09",kind:"partial"},{fromDate:"2026-12-18",throughDate:"2026-12-20",kind:"unscanned"},{fromDate:"2026-12-13",throughDate:"2026-12-13",kind:"unscanned"}]);
 assert.doesNotMatch(JSON.stringify(p),/Private original|a@example.test|secret-token|private figures/);
});
test("latest repeat supersedes previous status and outdated observed sender counts do not mark a date finished",()=>{
 const a=row(make("2026-12-01","2026-12-07")),b=row(make("2026-12-01","2026-12-07",true)),c=row({...make("2026-12-08","2026-12-14"),configuredSenderCount:32});
 const p=plan([a,b,c],"2026-12-01","2026-12-14","2026-12-20",33);
 assert.deepEqual(p.days,{finished:0,partial:7,unscanned:7,limited:0});assert.equal(p.differentCount,1);
 assert.deepEqual(p.suggestions[0],{fromDate:"2026-12-05",throughDate:"2026-12-07",kind:"partial"});
 const tiny=plan([row(make("2026-12-10","2026-12-12",true))],"2026-12-10","2026-12-12","2026-12-20",33);
 assert.ok(tiny.suggestions.every(s=>s.fromDate===s.throughDate));
 const done=plan([a],"2026-12-01","2026-12-07","2026-12-20",33);
 assert.equal(done.suggestions.length,0);
});
test("planner fails closed on invalid dates, malformed scan rows, and unknown sender count",()=>{
 for(const args of [
  [[],"2026-12-21","2026-12-21","2026-12-20",33],
  [[],"2025-12-19","2026-12-20","2026-12-20",33],
  [[],"2026-02-30","2026-12-20","2026-12-20",33],
  [[],"2026-12-20","2026-12-19","2026-12-20",33],
  [[],"2026-12-01","2026-12-20","2026-12-20",0],
  [[{...row(make("2026-12-01","2026-12-07")),from:123}],"2026-12-01","2026-12-20","2026-12-20",33]
 ])assert.equal(plan(...args),null);
 assert.equal(plan([],"2026-12-20","2026-12-20","2026-12-20",33).days.unscanned,1);
});
test("preparing suggested dates only fills fields; stale or busy sessions cannot prepare",()=>{
 const app=require("node:fs").readFileSync(require.resolve("../public/app.js"),"utf8");
 const node=()=>({isConnected:true,children:[],style:{},append(...x){this.children.push(...x);},replaceChildren(){this.children=[];},setAttribute(){}});
 let view,master=true;const user={email:"editor"},from={value:"2026-12-20"},through={value:"2026-12-20",max:"2026-12-20",min:"2025-12-20"};
 const ctx={document:{createElement:node},host:{append(el){view=el}},currentUser:user,isMasterEditor:()=>master,getAiUpdateSafety:()=>safety,navigator:{},
 bvHistoricalFrom:from,bvHistoricalThrough:through,bvHistoricalPreviewOutput:{textContent:"old candidates"},bvHistoricalPreviewGeneration:0,bvHistoricalPreviewPending:true,manualIntakeRunning:false,manualIntakePolling:false,fetchJson:()=>assert.fail("No search permitted")};
 require("node:vm").runInNewContext(app.slice(app.indexOf("function mountHistoricalWindowReview("),app.indexOf("function resetBvHistoricalPreview("))+";mountHistoricalWindowReview(host)",ctx);
 view.recordWindow(make("2026-12-14","2026-12-20",true,2));
 const planner=view.children.find(x=>x.children?.some(y=>y.textContent==="Plan the next historical date range"));
 const prepare=planner.children.find(x=>x.textContent==="Prepare next date range (no search)");
 assert.equal(prepare.disabled,false);ctx.bvHistoricalPreviewPending=true;prepare.onclick();assert.equal(from.value,"2026-12-20");
 ctx.bvHistoricalPreviewPending=false;master=false;prepare.onclick();assert.equal(from.value,"2026-12-20");
 master=true;prepare.onclick();assert.equal(from.value,"2026-12-18");assert.equal(through.value,"2026-12-20");assert.equal(ctx.bvHistoricalPreviewGeneration,1);assert.match(ctx.bvHistoricalPreviewOutput.textContent,/Dates prepared/);
 user.email="other";from.value="2026-12-01";prepare.onclick();assert.equal(from.value,"2026-12-01");
});
