const test=require("node:test"),assert=require("node:assert/strict");
test("dashboard counts by owner without counting approvals as funded or merging overlaps",()=>{
  const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
  const overview=require("node:vm").runInNewContext(app.match(/function entityOverview\(privateRows,publicRows\) \{[\s\S]*?\n\}/)[0]+";entityOverview",{getAiUpdateSafety:()=>require("../public/aiUpdateSafety")});
  const entity="Beaman Ventures";
  const result=overview([{entity,company:"Example",coverage:"older"},{entity:"Other",coverage:"missing"},{entity,company:"Gold",coverage:"recent"},{entity:"Lee Beaman",company:"Public Square",coverage:"missing"}],
    [{entity,status:"Approved",similarPrivateRecord:true},{entity:"Lee Beaman",status:"Active"}]);
  assert.deepEqual(JSON.parse(JSON.stringify(result)),[
    {entity,privateCount:2,publicCount:1,approved:1,review:1,separateReview:1,overlap:1},
    {entity:"Lee Beaman",privateCount:1,publicCount:1,approved:0,review:0,separateReview:1,overlap:0}
  ]);
});
const source=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
const figures=require("node:vm").runInNewContext(source.match(/function portfolioFigures\(rows\) \{[\s\S]*?\n\}/)[0]+";portfolioFigures");
const row={investedCapital:100,recordedCalls:50,distributions:20,public:true,value:120,dated:true};
test("calls are not counted again in performance",()=>{
  const f=figures([row,{...row,public:false,value:80}]);
  assert.equal(f.total,200);assert.equal(f.calls,100);assert.equal(f.multiple,1.2);assert.equal(f.publicShare,.6);
});
test("do not infer performance from missing marks or capital",()=>{
  for(const change of [{dated:false},{value:0},{value:null}]){
    const f=figures([row,{...row,...change}]);
    assert.equal(f.total,null);assert.equal(f.publicShare,null);assert.equal(f.multiple,null);
  }
  assert.equal(figures([{...row,investedCapital:0}]).multiple,null);
  assert.equal(figures([]).total,null);
});
