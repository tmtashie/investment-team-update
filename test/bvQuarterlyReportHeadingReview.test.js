"use strict";
const test=require("node:test"),assert=require("node:assert/strict");
const fs=require("node:fs"),path=require("node:path"),vm=require("node:vm");
const {quarterlyReportHeading}=require("../services/reportHeadingReview");
const {statementReview}=require("../services/statementReview");
const vehicle="Example Ridge Real Estate Fund IV HNW, L.P.";
const pdf=(name=vehicle,q=2,date="6/30/2026",year=2026)=>({pageCount:3,pages:[
  {pageNumber:1,text:name+"\nQuarterly Report\nQ"+q+" "+year},
  {pageNumber:2,text:name+" Quarterly Report For the Period Ended "+date+" Contents Financial Statements"},
  {pageNumber:3,text:name+" Status of the Portfolio For the Period Ended "+date+" Total Net Asset Value $100,000"}
]});
test("strict cover and corroborating period caption; no financial or account values",()=>{
  assert.deepEqual(quarterlyReportHeading(pdf()),{vehicle,quarter:2,year:2026,periodEnd:"2026-06-30",coverPage:1,periodPages:[2,3]});
  const p=pdf();
  p.pages[1].text=p.pages[1].text.replace("Real Estate","Real Est ate");
  assert.deepEqual(quarterlyReportHeading(p).periodPages,[3]);
  for(const [q,date] of [[1,"3/31/2026"],[3,"9/30/2026"],[4,"12/31/2026"]])assert.equal(quarterlyReportHeading(pdf(vehicle,q,date)).quarter,q);
});
test("requires exact title, full legal suffix and page-one cover, not filename or body mention",()=>{
  for(const name of ["Example Ridge Fund IV","Example Ridge Fund IV HNWLP","Arbitrary LLC"]){
    assert.equal(quarterlyReportHeading(pdf(name)),null);
  }
  for(const mutate of [
    p=>p.pages[0].text="Capital account statement "+p.pages[0].text,
    p=>p.pages[0].text=p.pages[0].text+" Additional vehicle Fund V",
    p=>p.pages[0].pageNumber=4,
    p=>p.filename=vehicle+" Quarterly Report Q2 2026.pdf",
    p=>{p.pages[1].text="Other Fund V, L.P. Quarterly Report For the Period Ended 6/30/2026";p.pages[2].text=p.pages[1].text;},
    p=>{p.pages[1].text=vehicle+" (another vehicle) Quarterly Report For the Period Ended 6/30/2026";p.pages[2].text=p.pages[1].text;}
  ]){
    const p=pdf();mutate(p);
    if(p.filename)p.pages[0].text="Quarterly Report Q2 2026";
    assert.equal(quarterlyReportHeading(p),null);
  }
});
test("disagreeing date, false quarter end, missing period, duplicate page, or unsupported cover fails closed",()=>{
  for(const [q,date] of [[2,"6/29/2026"],[2,"9/30/2026"],[2,"6/30/2025"],[1,"3/30/2026"]])assert.equal(quarterlyReportHeading(pdf(vehicle,q,date)),null);
  for(const mutate of [
    p=>p.pages[1].text=p.pages[1].text.replace("6/30/2026","9/30/2026"),
    p=>p.pages.slice(1).forEach(x=>x.text=x.text.replace("For the Period Ended","As of")),
    p=>p.pages[2].pageNumber=2,
    p=>p.pageCount=1
  ]){const p=pdf();mutate(p);assert.equal(quarterlyReportHeading(p),null);}
});
test("upload-only endpoint adds a heading cue while preserving digest, mixed-scope warning data and original excerpts",async()=>{
  const data=Buffer.from("%PDF-SYNTHETIC").toString("base64");
  const preview=await statementReview({fileData:data},async input=>{
    assert.equal(input.filename,"statement.pdf");return pdf();
  });
  assert.equal(preview.reportHeading.vehicle,vehicle);
  assert.match(preview.digest,/^[\da-f]{64}$/);
  assert.ok(preview.scope.types.includes("Financial statements"));
  assert.ok(preview.scope.types.includes("Issuer report"));
  assert.ok(preview.sections.some(s=>s.items.length));
  assert.ok(!("owner" in preview.reportHeading));
  assert.ok(!("balance" in preview.reportHeading));
});
const app=fs.readFileSync(path.join(__dirname,"../public/app.js"),"utf8");
const source=app.slice(app.indexOf("function reportHeadingRelationship("),app.indexOf("function portalEvidenceGuide("));
const {reportHeadingRelationship:relationship,pdfReviewWarnings:warnings,showReportHeadingReview:show}=vm.runInNewContext(source+";({reportHeadingRelationship,pdfReviewWarnings,showReportHeadingReview})");
const doc=(name=vehicle,q=2,date="6/30/2026",digest="a",year=2026)=>({digest,reportHeading:quarterlyReportHeading(pdf(name,q,date,year)),scope:{types:["Issuer report"],owners:[]}});
test("exact legal vehicle and consecutive periods only; no fuzzy fund or account mapping",()=>{
  const a=doc(),b=doc(vehicle,3,"9/30/2026","b");
  assert.equal(relationship([a,b]),"consecutive");
  assert.equal(relationship([b,a]),"consecutive");
  assert.equal(relationship([a,doc(vehicle.replace("HNW","Institutional"),3,"9/30/2026","b")]),"different-vehicle");
  assert.equal(relationship([a,doc(vehicle,2,"6/30/2026","b")]),"same-period");
  assert.equal(relationship([a,doc(vehicle,4,"12/31/2026","b")]),"nonconsecutive");
  assert.equal(relationship([a,doc(vehicle,3,"9/30/2026","a")]),"duplicate");
  assert.equal(relationship([a,{digest:"b"}]),"unconfirmed");
  assert.equal(relationship([doc(vehicle,4,"12/31/2026"),doc(vehicle,1,"3/31/2027","b",2027)]),"consecutive");
});
test("even matching headings keep numeric comparisons blocked; unsupported legacy documents are unchanged",()=>{
  const a=doc(),b=doc(vehicle,3,"9/30/2026","b");
  assert.match(warnings([a,b]).join(" "),/no automatic numeric comparison/);
  assert.equal(warnings([{scope:{types:["Issuer report"],owners:[]}}]).length,0);
  const rows=[];show({},[a,b],[{name:"a.pdf"},{name:"b.pdf"}],(target,tag,text)=>rows.push({tag,text}));
  assert.ok(rows.some(r=>r.text.includes("consecutive reporting quarters")));
  assert.ok(rows.some(r=>r.text.includes("personal account balance are not established")));
  assert.ok(rows.every(r=>r.tag!=="button"));
});
