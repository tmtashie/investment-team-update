const test=require("node:test"),assert=require("node:assert/strict");
const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
const move=require("node:vm").runInNewContext(app.match(/function reviewMove\(updates,day,threshold=10\) \{[\s\S]*?\n\}/)[0]+";reviewMove");
const a={valuationDate:"2026-01-01",currency:"USD",officialValue:100};
const b={...a,valuationDate:"2026-02-01",officialValue:90};
test("threshold, chronology, duplicates and zero",()=>{
  assert.equal(move([b,a,a],"2026-03-01").pct,-10);
  assert.equal(move([a,{...b,officialValue:0}],"2026-03-01").pct,-100);
  assert.equal(move([a,{...b,officialValue:109}],"2026-03-01"),null);
});
test("exclude future, conflicting and incomparable marks",()=>{
  for(const change of [{currency:"EUR"},{valuationDate:a.valuationDate},{valuationDate:"2026-02-30"},{officialValue:"bad"},{valuationDate:"2027-01-01"}])
    assert.equal(move([a,{...b,...change}],"2026-03-01"),null);
});
test("dashboard shows only eligible moves; filtering preserves original source controls",()=>{
  const element=tag=>({tag,children:[],append(...children){this.children.push(...children)},setAttribute(){},addEventListener(event,fn){this[event]=fn}});
  const {executiveReview,sourceSearch}=require("node:vm").runInNewContext(app.slice(app.indexOf("function reviewMove("),app.indexOf("function entityOverview("))+";({executiveReview,sourceSearch})",{document:{createElement:element},normalizeEntityName:x=>x,normalizeStatusName:x=>x,getAiUpdateSafety:()=>require("../public/aiUpdateSafety")});
  const parent=element("section"),r={company:"Example",entity:"Beaman Ventures",status:"Active",assetType:"Fund",coverage:"missing"};
  executiveReview(parent,{day:"2026-12-17",rows:[r]},[r,{...r,status:"Approved"},{...r,isWatchlistOnly:true}].map(latest=>({latest,updates:[a,b]})));
  assert.match(parent.children[0].textContent,/2 official/);
  assert.match(parent.children[2].children[1].textContent,/-10.0%/);
  const panel=element("section"),messages=[{subject:"notice"},{subject:"quarterly"}],track=sourceSearch(panel,messages);
  const nodes=messages.map(m=>{const node=element("article");track(node,m);return node});
  const input=panel.children[0];input.value="QUARTER";input.input();
  assert.deepEqual(nodes.map(n=>n.hidden),[true,false]);
  input.value="";input.input();assert.deepEqual(nodes.map(n=>n.hidden),[false,false]);
});
test("distinguish unavailable comparisons from zero alerts",()=>{
  const element=()=>({children:[],append(...children){this.children.push(...children)}});
  const review=require("node:vm").runInNewContext(app.slice(app.indexOf("function reviewMove("),app.indexOf("function entityOverview("))+";executiveReview",{document:{createElement:element},normalizeEntityName:x=>x,normalizeStatusName:x=>x,getAiUpdateSafety:()=>require("../public/aiUpdateSafety")});
  const latest={company:"Example",entity:"Lee Beaman",assetType:"Public Stock"};
  for(const status of ["Under Review","Approved","Funded"]){
    const node=element();
    review(node,{day:"2026-12-17",rows:[]},[{latest:{...latest,status},updates:[a,{...b,officialValue:101}]}]);
    assert.match(node.children[0].textContent,status==="Under Review"?/changes unavailable/:/0 official valuations.*1 comparable/);
  }
});

test("dashboard preserves separate classification hints even for recent dated reports",()=>{
  const element=tag=>({tag,children:[],append(...children){this.children.push(...children)}});
  const review=require("node:vm").runInNewContext(app.slice(app.indexOf("function reviewMove("),app.indexOf("function entityOverview("))+";executiveReview",{document:{createElement:element},normalizeEntityName:x=>x,normalizeStatusName:x=>x,getAiUpdateSafety:()=>require("../public/aiUpdateSafety")});
  const parent=element("section");review(parent,{day:"2026-12-19",rows:[{company:"Example",entity:"Beaman Ventures",coverage:"missing"},{company:"Gold",entity:"Lee Beaman",coverage:"recent",date:"2026-12-01"}]},[]);
  assert.match(parent.children[0].textContent,/1 ordinary private-report gaps; 1 positions need separate classification/);
  assert.match(parent.children[1].children[1].textContent,/Example/);
  assert.match(parent.children[2].children[0].textContent,/Custody and asset classification review/);
  assert.match(parent.children[2].children[1].textContent,/Gold · Lee Beaman/);
});
