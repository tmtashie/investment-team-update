const test=require("node:test");
const assert=require("node:assert/strict");
const {historicalRecoveryPreview}=require("../services/aiEmailIntakeService");
const safety=require("../public/aiUpdateSafety");
const text="Page 1:\nRevenue increased during the period. Customers renewed their agreements for an additional twelve months.";
function preview(reportUpdates=[],prior=[]){
  return historicalRecoveryPreview({message:{subject:"Q3 2026",receivedDateTime:"2026-11-10T12:00:00Z"},
    match:{row:{id:"a",company:"Example",entity:"BV",reportUpdates},document:{name:"Q3 2026.pdf",text}},
    readReportProposals:()=>prior}).status;
}
test("renamed documents, nested periods and alternate quarter labels block recovery",()=>{
  assert.equal(preview(),"preview-only");
  for(const report of [{title:"Third Quarter 2026"},{aiSourceFilename:"company_Q3_2026.pdf"},
    {aiSourceText:text.replace("Revenue","  Revenue")}]) assert.equal(preview([report]),"blocked");
  for(const extractedData of [{historicalReport:{period:"Q3 2026"}},{source:{originalText:text}}]){
    assert.equal(preview([],[{investmentId:"a",extractedData}]),"blocked");
    assert.equal(preview([],[{investmentId:"b",extractedData}]),"preview-only");
  }
  assert.equal(preview([{title:"Third Quarter 2025"}]),"preview-only");
});
function panel(){
  const js=require("node:fs").readFileSync(require.resolve("../public/app.js"),"utf8");
  const document={createElement:()=>({isConnected:true,append(){},replaceChildren(){},setAttribute(){}})};
  let view;
  require("node:vm").runInNewContext(js.slice(js.indexOf("function mountReportReview("),js.indexOf("function mountRecoveryBatch("))+";mountReportReview(host)",
    {host:{append(node){view=node;}},document,navigator:{clipboard:{writeText:async()=>{}}},isMasterEditor:()=>true,currentUser:{email:"editor"},getAiUpdateSafety:()=>safety});
  return view;
}
const source=(id,entity="BV",fingerprint=id)=>({sourceReviewKey:id.repeat(64),subject:"Report",attention:{kind:"portfolio-report"},
  investmentIdentity:{status:"candidate",company:"Issuer",entity},
  recoveryPreview:{company:"Issuer",entity,period:"Q3 2026",status:"preview-only",previewFingerprint:fingerprint.repeat(64)}});
test("repeated inspections coalesce and attempted submissions stay locked",()=>{
  const view=panel();
  view.recordInspection("1",source("a"));
  view.recordInspection("2",source("a","BV","d"));
  assert.match(view.reserveReport("1",source("a")),/Reinspect/);
  assert.match(view.reserveReport("2",source("a")),/Reinspect/);
  assert.equal(view.reserveReport("2",source("a","BV","d")),"");
  view.recordInspection("3",source("a","BV","e"));
  assert.match(view.reserveReport("3",source("a","BV","e")),/Staging attempted/);
});
test("competing sources block either submission without blocking another entity",()=>{
  const view=panel();
  view.recordInspection("1",source("a"));
  view.recordInspection("2",source("b"));
  view.recordInspection("3",source("c","Other"));
  assert.match(view.reserveReport("1",source("a")),/Multiple sources/);
  assert.match(view.reserveReport("2",source("b")),/Multiple sources/);
  assert.equal(view.reserveReport("3",source("c","Other")),"");
});

test("missing exact-source identity cannot reserve a staging action",()=>{
  const view=panel(),result=source("a");delete result.sourceReviewKey;
  view.recordInspection("1",result);
  assert.match(view.reserveReport("1",result),/Reinspect/);
});
