"use strict";
const test=require("node:test"),assert=require("node:assert/strict");
const safety=require("../public/aiUpdateSafety");
const {historicalWindowRow:row,historicalWindowSummary:summary,formatHistoricalWindowSummary:format}=safety;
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
    document:{createElement:node},host:{append(el){view=el}},currentUser:user,isMasterEditor:()=>master,getAiUpdateSafety:()=>safety,navigator:{}});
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
