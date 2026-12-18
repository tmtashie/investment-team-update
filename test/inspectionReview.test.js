const test = require("node:test");
const assert = require("node:assert/strict");
const {inspectedReport,reviewInspections} = require("../public/aiUpdateSafety");
function sample(entity="A",period="Q2 2026") {
  return {attention:{kind:"portfolio-report"},subject:"Quarterly letter",receivedDateTime:"2026-08-05T01:00:00Z",
    investmentIdentity:{status:"candidate",company:"Issuer",entity},
    recoveryPreview:{company:"Issuer",entity,period,status:"preview-only",previewFingerprint:"a".repeat(64)},
    body:{text:"not for retention"}};
}
test("isolate entities and periods, flag competing sources without mutating input",()=>{
  const row=inspectedReport(sample());
  assert.equal(row.date,"2026-08-04");
  assert.equal(JSON.stringify(row).includes("not for retention"),false);
  const output=reviewInspections([row,inspectedReport(sample("B")),inspectedReport(sample("A","Q1 2026")),inspectedReport(sample("A","q2  2026"))]);
  assert.deepEqual(output.map(x=>!!x.hold),[false,false,true,true]);
  assert.equal(row.hold,"");
});
test("fail closed on mismatched holding, missing fingerprint or unresolved identity",()=>{
  const result=sample();
  result.recoveryPreview.entity="B";
  assert.ok(inspectedReport(result).hold);
  result.recoveryPreview.entity="A";
  delete result.recoveryPreview.previewFingerprint;
  assert.ok(inspectedReport(result).hold);
  delete result.investmentIdentity;
  assert.equal(inspectedReport(result).company,"");
  for(const kind of ["funding-action","portal-notice","inspection-hold"]) {
    result.attention.kind=kind;
    assert.equal(inspectedReport(result),null);
  }
});
