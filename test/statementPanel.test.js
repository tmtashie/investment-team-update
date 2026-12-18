const test=require("node:test"),assert=require("node:assert/strict");
const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
function panel(options={}){
  const nodes=[],calls=[];
  function createElement(tag){
    const node={tag,style:{},children:[],isConnected:true,open:true,files:[],
      addEventListener(event,fn){this[event]=fn},append(child){this.children.push(child)},replaceChildren(){this.children=[]},setAttribute(){}};
    nodes.push(node);return node;
  }
  const context={crypto:require("node:crypto").webcrypto,currentUser:{email:"reviewer"},isMasterEditor:()=>true,document:{createElement},
    readFileAsBase64:async file=>file.name,fetchJson:async(url,request)=>{
      assert.equal(url,"/api/bv-intelligence/statement-review");
      const key=JSON.parse(request.body).fileData;calls.push(key);
      const digest=require("node:crypto").createHash("sha256").update(key).digest("hex");
      return {digest:options.stale && calls.length===2?"0".repeat(64):digest,sections:[{label:"Balances",items:[{page:1,text:options.repeat?"Example":"Example "+key}]}]};
    }};
  require("node:vm").runInNewContext(app.slice(app.indexOf("function statementReviewPanel("),app.indexOf("function portalEvidenceGuide("))+";statementReviewPanel",context)(createElement("section"));
  const inputs=nodes.filter(n=>n.tag==="input");
  inputs.forEach((node,i)=>node.files=[{name:i?"prior.pdf":"current.pdf",size:50,arrayBuffer(){return Buffer.from(this.name)}}]);
  return {nodes,calls,context,inputs,run:nodes.find(n=>n.tag==="button"),box:nodes.find(n=>n.tag==="details")};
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
