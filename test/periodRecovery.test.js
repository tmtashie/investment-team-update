const test = require("node:test");
const assert = require("node:assert/strict");
const {recoveryQuarter, recoveryNotes, periodSummary} = require("../public/aiUpdateSafety");
const {buildInvestorReportMetrics} = require("../services/investorReportMetrics");
const sample = (q,n,total,sender="a") => recoveryQuarter(sender+"@healinginnovations.com",
  "Healing Innovations | Q"+q+" 2026 Update", n+" patients treated in Q"+q+". Total Patients: "+total);
test("compare adjacent quarters only, independent of selection order",()=>{
  const a=sample(1,11,30),b=sample(2,15,39),c=sample(3,13,52);
  const notes=recoveryNotes([c,a,b]);
  assert.match(notes[0],/Counts reconcile/);
  assert.match(notes[2],/9.*Check definitions/);
  assert.match(recoveryNotes([a,c])[1],/No preceding/);
  assert.match(recoveryNotes([a,sample(2,15,39,"b")])[1],/No preceding/);
  assert.match(recoveryNotes([a,a,b])[2],/Conflicting/);
  assert.equal(sample(2,15,"39 Total Patients: 40"),null);
});
test("relabel pending display only for a verified, matching quantity and period",()=>{
  const fact={field:"total patients treated",value:"1,200 patients",period:"Q3 2026",
    sourceEvidence:"300 patients treated in Q3. 1,200 patients treated on Rise&Walk to date.",evidenceStatus:"verified"};
  const p={status:"pending",summary:"• total patients treated (Q3 2026): 1,200 patients.",extractedData:{facts:[fact]}};
  assert.match(periodSummary(p),/cumulative through Q3/);
  assert.equal(periodSummary({...p,status:"approved"}),p.summary);
  assert.equal(buildInvestorReportMetrics(p,{} )[0].basis,"cumulative");
  fact.value="300 patients";
  assert.equal(periodSummary(p),p.summary);
  assert.notEqual(buildInvestorReportMetrics(p,{})[0].basis,"cumulative");
  fact.value="1,200 patients";
  fact.evidenceStatus="unverified";
  assert.equal(periodSummary(p),p.summary);
});
