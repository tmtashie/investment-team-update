const test=require("node:test"),assert=require("node:assert/strict");
const js=require("node:fs").readFileSync(require.resolve("../public/app.js"),"utf8");
function setup(n,change=false){
  const calls=[],saved=[],rows=[];
  const element=()=>({isConnected:true,setAttribute(){},append(...children){this.children=children;}});
  const parent=element(),panel={isConnected:true,recordInspection:t=>saved.push(t)};
  const ctx={document:{createElement:element,getElementById:()=>panel},bvHistoricalPreviewGeneration:1,
    bvTaskScopeKey:()=>"editor",isMasterEditor:()=>true,manualIntakeRunning:false,manualIntakePolling:false,
    bvHistoricalPreviewPending:false,fetchJson:async(url,opts)=>{
      calls.push(url);
      if(change)ctx.bvHistoricalPreviewGeneration++;
      return {...source,subject:"Report"};
    }};
  const add=require("node:vm").runInNewContext(js.slice(js.indexOf("function reportBatchControls"),js.indexOf("function renderBvHistoricalPreview"))+";reportBatchControls",ctx)(parent);
  const source={subject:"Report",receivedDateTime:"2026-11-01T00:00:00Z",attention:{kind:"portfolio-report"},eligibilityStatus:"not-yet-ingested"};
  for(let i=0;i<n;i++){
    const row=element(),message={...source,recoveryToken:String(i).padStart(64,"0")};
    add(row,message);
    row.children[0].children[0].checked=true;
    rows.push(row);
  }
  for(const kind of ["funding-action","portal-notice","inspection-hold"]){
    const row=element();
    add(row,{...source,recoveryToken:"f".repeat(64),attention:{kind}});
    assert.equal(row.children,undefined);
  }
  return {run:parent.children[0],calls,saved,rows};
}
test("only visible selected reports use inspection, never staging",async()=>{
  const b=setup(3);
  b.rows[1].hidden=true;
  await b.run.onclick();
  assert.deepEqual(b.calls,Array(2).fill("/api/bv-intelligence/historical-inspect"));
  assert.equal(b.saved.length,2);
});
test("oversize selections and stale responses cannot populate review",async()=>{
  const b=setup(11);await b.run.onclick();assert.equal(b.calls.length,0);
  const c=setup(3,true);await c.run.onclick();assert.equal(c.saved.length,0);assert.equal(c.calls.length,1);
});
