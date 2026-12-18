const test=require("node:test"),assert=require("node:assert/strict");
const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
const compare=require("node:vm").runInNewContext(app.slice(app.indexOf("function operatingComparisons("),app.indexOf("function recoveryLane("))+";operatingComparisons");
const metric=(period,value)=>({field:"Net Income",period,value,unit:"USD",sourceEvidence:"actual",role:"reported",sourcePage:3});
const report={aiProposalId:"test",aiApprovedAt:"2026-12-12",aiSourceFilename:"Investor.pdf",entity:"A"};
const run=(aiMetrics,overrides={})=>{
 const history={rows:[],holds:[],declines:[]};
 const row={entity:"A",reportUpdates:[{...report,aiMetrics,...overrides}]};
 compare([row,row],"2026-12-18",history);return history;
};
test("deduplicate saved snapshots, preserve sources and flag a loss",()=>{
 const h=run([metric("Q3 2026","-50"),metric("Q2 2026","10")]);
 assert.equal(h.rows.length,2);assert.match(h.rows[0],/Q2 2026.*Investor.pdf p. 3/);
 assert.match(h.declines[0],/-\$60.00.*turned negative/);
});
test("never fill gaps or compare across conflicting quarters",()=>{
 const h=run([metric("Q4 2025","20"),metric("Q2 2026","2"),metric("Q2 2026","3"),metric("Q3 2026","1")]);
 assert.equal(h.holds.length,2);assert.equal(h.declines.length,0);assert.equal(h.rows.length,2);
 assert.ok(h.rows.every(line=>!line.includes("quarter change")));
});
test("exclude mismatched owner, invalid approval, estimates and future periods",()=>{
 for(const override of [{entity:"B"},{aiApprovedAt:"invalid"},{aiProposalId:""}])assert.equal(run([metric("Q2 2026","80")],override).rows.length,0);
 assert.equal(run([metric("Q4 2026","80"),{...metric("Q2 2026","12"),role:"estimate"}]).rows.length,0);
});
