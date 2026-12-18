const test=require("node:test");
const assert=require("node:assert/strict");
const {inspectedReport:inspect,reviewInspections:review,historicalReviewGuide:guide}=require("../public/aiUpdateSafety");
const email={subject:"Healing Innovations | Q2 2026 Update",attention:{kind:"inspection-hold"},body:{text:"operating results ".repeat(8)}};
const cv={subject:"Re: CV Fund II Updates",attention:{kind:"portfolio-report"},attachments:[{name:"CV Fund II - 2Q26 Investor Update.pdf",status:"Extracted",text:"Quarterly highlights"}]};
test("email updates are held without inferring an owner or inventing a recovery key",()=>{
 const row=inspect(email);
 assert.ok(row.hold);assert.equal(row.entity,"");assert.match(guide(email).guidance,/patients treated/);
 const first=inspect({...email,subject:email.subject.replace("Q2","Q1")});
 assert.match(first.hold,/Q1/);
 assert.equal(review([row,first]).some(r=>r.hold.includes("duplicate")),false);
 assert.ok(review([row,row]).every(r=>r.hold.includes("duplicate")));
});
test("parallel funds are hints only; conflicting series, funding and ambiguous periods fail closed",()=>{
 assert.match(inspect(cv).hold,/family.*Q2 2026/);
 assert.match(guide(cv).guidance,/Gross fund/);
 for(const text of ["Fund III","Capital call","Wire instructions"])assert.ok(!inspect({...cv,attachments:[{...cv.attachments[0],text}]}).reviewKey);
 assert.equal(inspect({...cv,attachments:[{...cv.attachments[0],text:"Q1 2026"}]}).reviewKey,"");
 assert.equal(inspect({...email,attention:{kind:"funding-action"}}),null);
});
test("existing preview decisions and duplicate warnings survive",()=>{
 const match={company:"Healing Innovations",entity:"Example"};
 const result={...email,attention:{kind:"portfolio-report"},investmentIdentity:{...match,status:"candidate"},recoveryPreview:{...match,status:"preview-only",period:"Q2 2026",previewFingerprint:"a".repeat(64)}};
 assert.equal(inspect(result).hold,"");
 assert.match(inspect({...result,recoveryPreview:{status:"blocked",reason:"Earlier proposal"}}).hold,/Earlier proposal/);
});
