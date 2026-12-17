const test=require("node:test"),assert=require("node:assert/strict");
test("dashboard counts by owner without counting approvals as funded or merging overlaps",()=>{
  const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
  const overview=require("node:vm").runInNewContext(app.match(/function entityOverview\(privateRows,publicRows\) \{[\s\S]*?\n\}/)[0]+";entityOverview");
  const entity="Beaman Ventures";
  const result=overview([{entity,coverage:"older"},{entity:"Other",coverage:"missing"}],
    [{entity,status:"Approved",similarPrivateRecord:true},{entity:"Lee Beaman",status:"Active"}]);
  assert.deepEqual(JSON.parse(JSON.stringify(result)),[
    {entity,privateCount:1,publicCount:1,approved:1,review:1,overlap:1},
    {entity:"Lee Beaman",privateCount:0,publicCount:1,approved:0,review:0,overlap:0}
  ]);
});
