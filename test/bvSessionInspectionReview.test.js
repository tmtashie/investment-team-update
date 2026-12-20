"use strict";
const test=require("node:test"),assert=require("node:assert/strict");
const {sessionInspectionRow,sessionInspectionSummary,formatSessionInspectionSummary,recoveryPlan,reviewInspections}=require("../public/aiUpdateSafety");
const base={sourceReviewKey:"a".repeat(64),subject:"CONFIDENTIAL subject $123,456",receivedDateTime:"2026-12-01T12:00:00Z",
  body:{text:"private source body"},sender:"sender@example.test"};
const valuation={...base,attention:{kind:"inspection-hold"},recoveryPreview:{status:"blocked",reason:"Review valuation separately"},
  attachments:[{name:"Private filename.pdf",status:"Extracted",text:"confidential figures",evidence:{scope:{types:["Investment summary or valuation"],owners:["Lee Beaman"],pages:[1]}}}]};
const controlled={...base,attention:{kind:"portfolio-report"},
  investmentIdentity:{status:"candidate",company:"Example Fund",entity:"Beaman Ventures"},
  recoveryPreview:{status:"preview-only",company:"Example Fund",entity:"Beaman Ventures",period:"Q3 2026",previewFingerprint:"b".repeat(64)}};
const shared={...base,attention:{kind:"portfolio-report"},investmentIdentity:{status:"shared-report",reason:"Owner figures not established",
  positions:[{company:"Example Fund",entity:"Beaman Ventures",id:"raw-id-bv"},{company:"Example Fund",entity:"Lee Beaman",id:"raw-id-lee"}]}};
const portal={...base,attention:{kind:"portal-notice"},subject:"Statement available"};
const funding={...base,attention:{kind:"funding-action"},subject:"Capital call"};
const generic={...base,historicalAnalysisAllowed:true,subject:"Project update"};

test("the session inventory retains held, shared, portal, funding and generic inspections without manufacturing report coverage",()=>{
  const rows=[valuation,controlled,shared,portal,funding,generic].map(x=>sessionInspectionRow(x,null));
  assert.deepEqual(rows.map(r=>r.category),["separate-document","controlled-report","shared-issuer","portal","funding","other"]);
  assert.deepEqual(rows.map(r=>!!r.hold),[true,false,true,true,true,true]);
  assert.deepEqual(rows[0].documentCues,{types:["Investment summary or valuation"],owners:["Lee Beaman"]});
  assert.equal(rows[0].entity,"");
  assert.deepEqual(rows[2].shared,[{company:"Example Fund",entity:"Beaman Ventures"},{company:"Example Fund",entity:"Lee Beaman"}]);
  const s=sessionInspectionSummary(rows);assert.equal(s.total,6);assert.equal(s.ready,1);
  const coverage={rows:[{company:"Example Fund",entity:"Beaman Ventures",coverage:"missing",date:""},
    {company:"Example Fund",entity:"Lee Beaman",coverage:"missing",date:""}]};
  const plan=recoveryPlan(rows,coverage);
  assert.equal(plan.reviewed.find(r=>r.entity==="Beaman Ventures").periods[0],"Q3 2026");
  assert.deepEqual(plan.reviewed.find(r=>r.entity==="Lee Beaman").periods,[]);
  assert.deepEqual(plan.outstanding.map(r=>r.entity),["Lee Beaman"]);
  assert.equal(sessionInspectionRow({...base,sourceReviewKey:undefined},null),null);
  assert.equal(sessionInspectionRow({...base,attachmentExcerpt:{}},null),null);
});
test("session summary omits source text, subject, sender, names of attachments, tokens and opaque identifiers",()=>{
  const rows=[valuation,controlled,shared,portal,funding,generic].map(x=>({
    ...sessionInspectionRow(x,null),selectionToken:"secret-token",previewFingerprint:"private-fingerprint",sourceReviewKey:"private-key"
  }));
  const text=formatSessionInspectionSummary(rows);
  for(const bad of ["CONFIDENTIAL subject","$123,456","private source body","sender@example.test","Private filename.pdf",
    "confidential figures","secret-token","private-fingerprint","private-key","raw-id-bv","raw-id-lee"])assert.ok(!text.includes(bad),bad);
  assert.match(text,/6 inspected sources; 1 unheld controlled report previews/);
  assert.match(text,/Separate document review/);assert.match(text,/Unverified owner-name cues: Lee Beaman/);
  assert.match(text,/Shared issuer report \| Example Fund \/ Beaman Ventures; Example Fund \/ Lee Beaman/);
});
test("distinct source previews for the same holding period still trigger duplicate comparison",()=>{
  const row=sessionInspectionRow(controlled,null);
  const both=[row,{...row,subject:"Different original with the same period"}];
  assert.equal(sessionInspectionSummary(both).ready,0);
  assert.ok(reviewInspections(both).every(x=>/Multiple sources for the same holding and period/.test(x.hold)));
});
test("client keys the same exact inspected source by opaque source key, while stage reservation still requires exact selection and fingerprint",()=>{
  const app=require("node:fs").readFileSync(require("node:path").join(__dirname,"../public/app.js"),"utf8");
  assert.match(app,/const keyFor = result => .*sourceReviewKey/);
  assert.match(app,/records\.set\(key,\{\.\.\.row,selectionToken:token,previewFingerprint:result\.recoveryPreview\?\.previewFingerprint\}\)/);
  assert.match(app,/row\.selectionToken!==token \|\| row\.previewFingerprint!==result\.recoveryPreview\?\.previewFingerprint/);
  assert.match(app,/row\.category!=="controlled-report"/);
  assert.match(app,/formatSessionInspectionSummary\(\[\.\.\.records\.values\(\)\]\)/);
});
