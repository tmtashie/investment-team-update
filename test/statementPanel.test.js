const test=require("node:test"),assert=require("node:assert/strict");
const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
function panel(options={}){
  const nodes=[],calls=[],signals=[],timers=new Map();let timerId=0;
  function createElement(tag){
    const node={tag,style:{},children:[],isConnected:true,open:true,files:[],
      addEventListener(event,fn){this[event]=fn},append(child){this.children.push(child)},replaceChildren(){this.children=[]},setAttribute(){}};
    nodes.push(node);return node;
  }
  const context={AbortController,setTimeout(fn,ms){assert.equal(ms,60000);timers.set(++timerId,fn);return timerId},clearTimeout(id){timers.delete(id)},crypto:require("node:crypto").webcrypto,currentUser:{email:"reviewer"},isMasterEditor:()=>true,document:{createElement},
    readFileAsBase64:async file=>file.name,fetchJson:async(url,request)=>{
      assert.equal(url,"/api/bv-intelligence/statement-review");
      const key=JSON.parse(request.body).fileData;calls.push(key);signals.push(request.signal);
      if(options.beforeFetch)await options.beforeFetch(key,request);
      const digest=require("node:crypto").createHash("sha256").update(key).digest("hex");
      return {digest:options.stale && calls.length===2?"0".repeat(64):digest,sections:[{label:"Balances",items:[{page:1,text:options.repeat?"Example":"Example "+key}]}]};
    }};
  require("node:vm").runInNewContext(app.slice(app.indexOf("function createDocumentReviewDeadline("),app.indexOf("function portalEvidenceGuide("))+";statementReviewPanel",context)(createElement("section"));
  const inputs=nodes.filter(n=>n.tag==="input");
  inputs.forEach((node,i)=>node.files=[{name:i?"prior.pdf":"current.pdf",size:50,arrayBuffer(){return Buffer.from(this.name)}}]);
  return {nodes,calls,signals,timers,expire(){for(const fn of [...timers.values()])fn()},context,inputs,run:nodes.find(n=>n.tag==="button"),box:nodes.find(n=>n.tag==="details")};
}
test("compare in order, then close to clear both files and evidence",async()=>{
  const {run,calls,nodes,box,inputs}=panel();
  await run.click();
  assert.deepEqual(calls,["current.pdf","prior.pdf"]);
  assert.equal(nodes.filter(n=>n.textContent?.startsWith("Page 1 · Example")).length,2);
  box.open=false;box.toggle();
  assert.ok(inputs.every(i=>i.value===""));
  assert.equal(nodes.find(n=>n.tag==="div").children.length,0);
});
test("duplicate documents, oversized files and account switches fail closed",async()=>{
  const a=panel();a.inputs[1].files=a.inputs[0].files;await a.run.click();
  assert.ok(a.nodes.some(n=>/identical/.test(n.textContent)));
  const b=panel();b.inputs[1].files[0].size=5242881;await b.run.click();assert.equal(b.calls.length,0);
  const c=panel();const pending=c.run.click();c.context.currentUser.email="other";await pending;assert.equal(c.calls.length,0);
});
test("different uploads with repeated excerpts or wrong response hashes display no report",async()=>{
  for(const options of [{repeat:true},{stale:true}]){
    const p=panel(options);
    await p.run.click();
    assert.equal(p.calls.length,2);
    assert.ok(p.nodes.some(n=>/Comparison blocked|fingerprint did not match/.test(n.textContent)));
    assert.equal(p.nodes.find(n=>n.tag==="div").children.length,0);
  }
});

function deferred(){
  let resolve;const promise=new Promise(r=>resolve=r);return {resolve,promise};
}
test("PDF deadline releases the button when a local file read stalls and ignores a late read",async()=>{
  const p=panel(),held=deferred();
  p.inputs[0].files[0].arrayBuffer=()=>held.promise;
  const pending=p.run.click();
  assert.equal(p.run.disabled,true);assert.equal(p.timers.size,1);
  p.expire();await pending;
  assert.equal(p.run.disabled,false);assert.equal(p.timers.size,0);
  assert.ok(p.nodes.some(n=>/PDF review timed out/.test(n.textContent)));
  held.resolve(Buffer.from("current.pdf"));await new Promise(r=>setImmediate(r));
  assert.equal(p.calls.length,0);
});
test("PDF deadline applies to both documents, aborts the request and allows a fresh review",async()=>{
  const held=deferred(),arrived=deferred();
  let hold=true;
  const p=panel({beforeFetch:async key=>{if(hold&&key==="prior.pdf"){arrived.resolve();await held.promise;}}});
  const pending=p.run.click();await arrived.promise;
  assert.equal(p.timers.size,1);assert.deepEqual(p.calls,["current.pdf","prior.pdf"]);
  assert.equal(p.signals[0],p.signals[1]);
  p.expire();await pending;
  assert.equal(p.signals[1].aborted,true);assert.equal(p.run.disabled,false);
  assert.ok(p.nodes.some(n=>/PDF review timed out/.test(n.textContent)));
  assert.equal(p.nodes.find(n=>n.tag==="div").children.length,0);
  hold=false;await p.run.click();assert.equal(p.timers.size,0);
  assert.equal(p.nodes.filter(n=>n.textContent?.startsWith("Page 1 · Example")).length,2);
  held.resolve();await new Promise(r=>setImmediate(r));
  assert.equal(p.nodes.filter(n=>n.textContent?.startsWith("Page 1 · Example")).length,2);
});
test("changing a PDF or closing the panel cancels an in-flight request and clears old evidence",async()=>{
  for(const action of ["change","close"]){
    const held=deferred(),arrived=deferred();
    const p=panel({beforeFetch:async()=>{arrived.resolve();await held.promise;}});
    const pending=p.run.click();await arrived.promise;
    if(action==="change")p.inputs[0].change();else{p.box.open=false;p.box.toggle();}
    await pending;
    assert.equal(p.signals[0].aborted,true);assert.equal(p.timers.size,0);
    assert.equal(p.run.disabled,false);assert.equal(p.nodes.find(n=>n.tag==="div").children.length,0);
    held.resolve();await new Promise(r=>setImmediate(r));
    assert.equal(p.calls.length,1);assert.equal(p.nodes.find(n=>n.tag==="div").children.length,0);
  }
});
function workbookPanel(){
  const nodes=[],signals=[],timers=new Map();let timerId=0;
  const held=deferred(),arrived=deferred();
  function createElement(tag){
    const node={tag,style:{},children:[],isConnected:true,open:true,files:[],
      addEventListener(event,fn){this[event]=fn},append(child){this.children.push(child)},replaceChildren(){this.children=[]},setAttribute(){}};
    nodes.push(node);return node;
  }
  const context={AbortController,setTimeout(fn,ms){assert.equal(ms,60000);timers.set(++timerId,fn);return timerId},
    clearTimeout(id){timers.delete(id)},crypto:require("node:crypto").webcrypto,currentUser:{email:"reviewer"},isMasterEditor:()=>true,document:{createElement},
    readFileAsBase64:async()=> "test-workbook",fetchJson:async(url,req)=>{
      assert.equal(url,"/api/bv-intelligence/workbook-scope-review");signals.push(req.signal);
      arrived.resolve();await held.promise;
      return {status:"selection-required",visibleSheets:["Example"],hiddenSheetCount:0,digest:require("node:crypto").createHash("sha256").update("test-workbook").digest("hex")};
    }};
  require("node:vm").runInNewContext(app.slice(app.indexOf("function createDocumentReviewDeadline("),app.indexOf("function statementReviewPanel("))+";workbookScopeReviewPanel",context)(createElement("section"));
  const inputs=nodes.filter(n=>n.tag==="input");
  inputs[0].files=[{name:"test.xlsx",size:50,arrayBuffer:()=>Buffer.from("test-workbook")}];
  return {nodes,signals,timers,held,arrived,inputs,buttons:nodes.filter(n=>n.tag==="button"),expire(){for(const fn of [...timers.values()])fn()}};
}
test("workbook timeout and file changes release both controls without displaying a late response",async()=>{
  for(const action of ["timeout","change"]){
    const p=workbookPanel(),pending=p.buttons[0].click();await p.arrived.promise;
    assert.ok(p.buttons.every(b=>b.disabled));
    if(action==="timeout")p.expire();else p.inputs[0].change();
    await pending;
    assert.equal(p.signals[0].aborted,true);assert.equal(p.timers.size,0);
    assert.ok(p.buttons.every(b=>!b.disabled));
    assert.equal(p.nodes.some(n=>/Workbook review timed out/.test(n.textContent)),action==="timeout");
    p.held.resolve();await new Promise(r=>setImmediate(r));
    assert.ok(!p.nodes.some(n=>/visible worksheets;/.test(n.textContent)));
  }
});
